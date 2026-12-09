"""The account commands' contract: exit codes and the --json objects (pure)."""

from __future__ import annotations

import json
from datetime import datetime, timezone

from m365_mcp.common import Json

EXIT_OK = 0
EXIT_UNKNOWN = 1  # anything else: the state is unknown, or the store could not be changed
EXIT_CONFIG = 2
EXIT_NOT_SIGNED_IN = 3

SIGNED_IN = "signed_in"
NOT_SIGNED_IN = "not_signed_in"
UNKNOWN = "unknown"


def status_exit_code(state: str) -> int:
    return {SIGNED_IN: EXIT_OK, NOT_SIGNED_IN: EXIT_NOT_SIGNED_IN}.get(state, EXIT_UNKNOWN)


def login_exit_code(failure_kind: str | None) -> int:
    """None means signed in; "unfinished" is the person not finishing; anything else is a failure."""
    if failure_kind is None:
        return EXIT_OK
    return EXIT_NOT_SIGNED_IN if failure_kind == "unfinished" else EXIT_UNKNOWN


def iso_time(epoch: float | None) -> str | None:
    if epoch is None:
        return None
    return datetime.fromtimestamp(epoch, tz=timezone.utc).isoformat().replace("+00:00", "Z")


def strings(items: list[str]) -> Json:
    return [*items]


def account_object(display_name: str | None, principal_name: str | None) -> Json:
    return {"displayName": display_name, "userPrincipalName": principal_name}


def status_object(
    state: str,
    account: Json,
    tenant: str,
    client_id: str,
    scope: str,
    missing: list[str],
    expires_at: float | None,
    login: str,
    detail: str,
) -> Json:
    return {
        "signed_in": state == SIGNED_IN,
        "state": state,
        "account": account if state == SIGNED_IN else None,
        "tenant": tenant,
        "client_id": client_id,
        "scopes": strings(scope.split()),
        "missing_scopes": strings(missing),
        "expires_at": iso_time(expires_at),
        "login": login,
        "detail": detail,
    }


def login_object(signed_in: bool, account: Json, scope: str) -> Json:
    return {"signed_in": signed_in, "account": account, "scopes": strings(scope.split())}


def logout_object(had_sign_in: bool) -> Json:
    return {"signed_out": True, "had_sign_in": had_sign_in}


def render(data: Json) -> str:
    return json.dumps(data, ensure_ascii=False)
