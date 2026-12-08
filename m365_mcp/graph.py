"""The HTTP client for Graph and the login endpoint."""

from __future__ import annotations

import json
import time
import urllib.error
import urllib.request
from collections.abc import Callable
from dataclasses import dataclass
from urllib.parse import quote

from m365_mcp.common import Failure, Json, get_obj, get_str
from m365_mcp.tools import GraphRequest

MAX_RETRIES = 3
MAX_WAIT_S = 60.0
TIMEOUT_S = 30.0


@dataclass(frozen=True)
class HttpResponse:
    status: int
    body: bytes
    retry_after: str | None


def retry_delay(retry_after: str | None, attempt: int) -> float:
    """Seconds to wait before a retry: Retry-After when it is a number, else a short backoff."""
    try:
        if retry_after is not None:
            return min(max(float(retry_after), 0.0), MAX_WAIT_S)
    except ValueError:
        pass
    return float(min(2**attempt, MAX_WAIT_S))


def should_retry(status: int, attempt: int, retries: int) -> bool:
    return status in (429, 503) and attempt < retries


def build_url(base: str, req: GraphRequest) -> str:
    url = base + req.path
    if req.query:
        url += "?" + "&".join(f"{quote(k, safe='$')}={quote(v, safe='/,')}" for k, v in req.query)
    return url


def graph_error_text(status: int, data: Json) -> str:
    code = get_str(get_obj(data, "error"), "code") or "unknown"
    return f"Graph error: HTTP {status}, {code}"


def _once(method: str, url: str, headers: dict[str, str], body: bytes | None) -> HttpResponse | Failure:
    # Edge: HTTP
    request = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(request, timeout=TIMEOUT_S) as resp:
            return HttpResponse(resp.status, resp.read(), resp.headers.get("Retry-After"))
    except urllib.error.HTTPError as err:
        return HttpResponse(err.code, err.read(), err.headers.get("Retry-After"))
    except (urllib.error.URLError, TimeoutError, OSError) as err:
        return Failure(f"network error: {type(err).__name__}")


def http_send(
    method: str,
    url: str,
    headers: dict[str, str],
    body: bytes | None,
    retries: int = MAX_RETRIES,
    sleep: Callable[[float], None] = time.sleep,
) -> HttpResponse | Failure:
    # Edge: HTTP, retrying 429 and 503 after Retry-After
    attempt = 0
    while True:
        result = _once(method, url, headers, body)
        if isinstance(result, Failure) or not should_retry(result.status, attempt, retries):
            return result
        sleep(retry_delay(result.retry_after, attempt))
        attempt += 1


def call_graph(base: str, access_token: str, req: GraphRequest) -> Json | Failure:
    # Edge: HTTP
    headers = {"Authorization": f"Bearer {access_token}", "Accept": "application/json"}
    payload: bytes | None = None
    if req.body is not None:
        headers["Content-Type"] = "application/json"
        payload = json.dumps(req.body).encode()
    response = http_send(req.method, build_url(base, req), headers, payload)
    if isinstance(response, Failure):
        return response
    try:
        data: Json = json.loads(response.body) if response.body else None
    except ValueError:
        data = None
    if not 200 <= response.status < 300:
        return Failure(graph_error_text(response.status, data))
    return data
