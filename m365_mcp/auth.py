"""OAuth 2.0 device code flow: request bodies and response handling (pure), and the calls (edge)."""

from __future__ import annotations

import json
import time
from collections.abc import Callable
from dataclasses import dataclass
from urllib.parse import urlencode

from m365_mcp.common import Failure, Json, get_num, get_str
from m365_mcp.graph import http_send

DEVICE_GRANT = "urn:ietf:params:oauth:grant-type:device_code"
REFRESH_MARGIN_S = 300.0
EXPIRED_TEXT = "sign-in failed: the code expired before it was entered; run login again"


@dataclass(frozen=True)
class Tokens:
    access_token: str
    refresh_token: str
    expires_at: float  # epoch seconds
    scope: str


@dataclass(frozen=True)
class DeviceCode:
    device_code: str
    user_code: str
    verification_uri: str
    interval: float
    expires_in: float


@dataclass(frozen=True)
class Pending:
    interval: float  # seconds to wait before the next poll


@dataclass(frozen=True)
class Granted:
    tokens: Tokens


PollResult = Pending | Granted | Failure


def endpoint(login_url: str, tenant: str, name: str) -> str:
    return f"{login_url}/{tenant}/oauth2/v2.0/{name}"


# ---- pure: bodies ----------------------------------------------------------------------------


def devicecode_body(client_id: str, scopes: list[str]) -> str:
    return urlencode({"client_id": client_id, "scope": " ".join(scopes)})


def poll_body(client_id: str, device_code: str) -> str:
    return urlencode({"grant_type": DEVICE_GRANT, "client_id": client_id, "device_code": device_code})


def refresh_body(client_id: str, refresh_token: str, scopes: list[str]) -> str:
    return urlencode(
        {
            "grant_type": "refresh_token",
            "client_id": client_id,
            "refresh_token": refresh_token,
            "scope": " ".join(scopes),
        }
    )


# ---- pure: responses -------------------------------------------------------------------------


def error_text(data: Json) -> str:
    """Only the error code and its description's first line; never a token."""
    code = get_str(data, "error") or "unknown_error"
    return f"sign-in failed: {code}"


def refusal_kind(status: int) -> str:
    """A 4xx other than 429 from the login server is a refusal; anything else leaves the state unknown."""
    return "refused" if 400 <= status < 500 and status != 429 else "error"


def parse_device_code(status: int, data: Json) -> DeviceCode | Failure:
    if status != 200:
        return Failure(error_text(data))
    device_code = get_str(data, "device_code")
    user_code = get_str(data, "user_code")
    uri = get_str(data, "verification_uri")
    if not device_code or not user_code or not uri:
        return Failure("sign-in failed: incomplete device code response")
    interval, expires_in = get_num(data, "interval"), get_num(data, "expires_in")
    return DeviceCode(device_code, user_code, uri, 5.0 if interval is None else interval, expires_in or 900.0)


def parse_tokens(data: Json, now: float, previous_refresh: str | None = None) -> Tokens | Failure:
    access = get_str(data, "access_token")
    refresh = get_str(data, "refresh_token") or previous_refresh
    if not access or not refresh:
        return Failure("sign-in failed: incomplete token response")
    return Tokens(
        access, refresh, now + (get_num(data, "expires_in") or 3600.0), get_str(data, "scope") or ""
    )


def interpret_poll(status: int, data: Json, interval: float, now: float) -> PollResult:
    """The device flow's state handling for one poll response."""
    if status == 200:
        tokens = parse_tokens(data, now)
        return Granted(tokens) if isinstance(tokens, Tokens) else tokens
    code = get_str(data, "error")
    if code == "authorization_pending":
        return Pending(interval)
    if code == "slow_down":
        return Pending(interval + 5.0)
    if code == "expired_token":
        return Failure(EXPIRED_TEXT, "unfinished")
    if code in ("authorization_declined", "access_denied"):
        return Failure("sign-in failed: the request was declined", "unfinished")
    return Failure(error_text(data))


def needs_refresh(tokens: Tokens, now: float) -> bool:
    return now >= tokens.expires_at - REFRESH_MARGIN_S


def missing_scopes(tokens: Tokens, required: list[str]) -> list[str]:
    return missing_from(tokens.scope, required)


def missing_from(scope: str, required: list[str]) -> list[str]:
    granted = {s.rsplit("/", 1)[-1].lower() for s in scope.split()}
    return [s for s in required if s != "offline_access" and s.lower() not in granted]


def tokens_to_json(tokens: Tokens) -> str:
    return json.dumps(
        {
            "access_token": tokens.access_token,
            "refresh_token": tokens.refresh_token,
            "expires_at": tokens.expires_at,
            "scope": tokens.scope,
        }
    )


def tokens_from_json(raw: str) -> Tokens | None:
    try:
        data: Json = json.loads(raw)
    except ValueError:
        return None
    access, refresh = get_str(data, "access_token"), get_str(data, "refresh_token")
    expires = get_num(data, "expires_at")
    if not access or not refresh or expires is None:
        return None
    return Tokens(access, refresh, expires, get_str(data, "scope") or "")


# ---- edge ------------------------------------------------------------------------------------


def _post_form(url: str, body: str) -> tuple[int, Json] | Failure:
    # Edge: HTTP
    response = http_send(
        "POST",
        url,
        {"Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json"},
        body.encode(),
        retries=0,
    )
    if isinstance(response, Failure):
        return response
    try:
        data: Json = json.loads(response.body)
    except ValueError:
        data = None
    return response.status, data


def start_device_flow(login_url: str, tenant: str, client_id: str, scopes: list[str]) -> DeviceCode | Failure:
    # Edge: HTTP
    posted = _post_form(endpoint(login_url, tenant, "devicecode"), devicecode_body(client_id, scopes))
    if isinstance(posted, Failure):
        return posted
    return parse_device_code(*posted)


def wait_for_tokens(
    login_url: str,
    tenant: str,
    client_id: str,
    code: DeviceCode,
    sleep: Callable[[float], None] = time.sleep,
    clock: Callable[[], float] = time.time,
) -> Tokens | Failure:
    # Edge: HTTP and sleeping
    deadline = clock() + code.expires_in
    interval = code.interval
    while clock() < deadline:
        sleep(interval)
        posted = _post_form(endpoint(login_url, tenant, "token"), poll_body(client_id, code.device_code))
        if isinstance(posted, Failure):
            return posted
        result = interpret_poll(posted[0], posted[1], interval, clock())
        if isinstance(result, Granted):
            return result.tokens
        if isinstance(result, Failure):
            return result
        interval = result.interval
    return Failure(EXPIRED_TEXT, "unfinished")


def refresh_tokens(
    login_url: str, tenant: str, client_id: str, tokens: Tokens, scopes: list[str], now: float
) -> Tokens | Failure:
    # Edge: HTTP
    posted = _post_form(
        endpoint(login_url, tenant, "token"), refresh_body(client_id, tokens.refresh_token, scopes)
    )
    if isinstance(posted, Failure):
        return posted
    status, data = posted
    if status != 200:
        return Failure(error_text(data), refusal_kind(status))
    return parse_tokens(data, now, previous_refresh=tokens.refresh_token)
