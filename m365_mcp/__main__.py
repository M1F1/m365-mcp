"""The command line (login, logout, status) and the stdio server loop."""

from __future__ import annotations

import dataclasses
import json
import os
import sys
import time
from collections.abc import Callable, Mapping
from pathlib import Path

from m365_mcp import account, auth
from m365_mcp.auth import Tokens
from m365_mcp.common import Failure, Json, get_str
from m365_mcp.config import (
    Settings,
    default_launcher,
    login_command,
    not_signed_in_text,
    scopes_for,
    settings_from_env,
)
from m365_mcp.graph import call_graph
from m365_mcp.protocol import ServerState, ToolOutcome, handle_line
from m365_mcp.store import Store, make_store
from m365_mcp.tools import GraphRequest, find_tool

Clock = Callable[[], float]


def log(message: str) -> None:
    # Edge: stderr. Never message texts or tokens.
    print(f"m365-mcp: {message}", file=sys.stderr, flush=True)


@dataclasses.dataclass(frozen=True)
class Resolved:
    """The stored sign-in made usable. `failure.kind` is "unsigned" (sign in again) or "error" (unknown)."""

    tokens: Tokens | None
    failure: Failure | None


def resolve(settings: Settings, store: Store, clock: Clock) -> Resolved:
    # Edge: store and HTTP
    unsigned = not_signed_in_text(settings.launcher)
    try:
        raw = store.load()
    except OSError:
        return Resolved(None, Failure("could not read the stored sign-in", "error"))
    tokens = None if raw is None else auth.tokens_from_json(raw)
    if tokens is None:
        return Resolved(None, Failure(unsigned, "unsigned"))
    scopes = scopes_for(settings.groups)
    if auth.missing_scopes(tokens, scopes):
        text = f"{unsigned} (the stored sign-in lacks scopes this tool set needs)"
        return Resolved(tokens, Failure(text, "unsigned"))
    if auth.needs_refresh(tokens, clock()):
        refreshed = auth.refresh_tokens(
            settings.login_url, settings.tenant, settings.client_id, tokens, scopes, clock()
        )
        if isinstance(refreshed, Failure):
            if refreshed.kind == "refused":
                return Resolved(tokens, Failure(unsigned, "unsigned"))
            return Resolved(tokens, Failure(refreshed.text, "error"))
        try:
            store.save(auth.tokens_to_json(refreshed))
        except OSError:
            log("could not store refreshed tokens")
        tokens = refreshed
    return Resolved(tokens, None)


def access_token(settings: Settings, store: Store, clock: Clock) -> str | Failure:
    # Edge: store and HTTP
    resolved = resolve(settings, store, clock)
    if resolved.tokens is not None and resolved.failure is None:
        return resolved.tokens.access_token
    if resolved.failure is not None and resolved.failure.kind == "unsigned":
        return Failure(resolved.failure.text)
    return Failure(not_signed_in_text(settings.launcher))


def run_tool(
    settings: Settings, store: Store, name: str, args: dict[str, Json], clock: Clock = time.time
) -> ToolOutcome:
    # Edge: runs one tool against Graph
    spec = find_tool(settings.groups, name)
    if spec is None:
        return ToolOutcome(f"unknown or disabled tool: {name}", True)
    plan = spec.plan(settings, args)
    if isinstance(plan, Failure):
        return ToolOutcome(plan.text, True)
    token = access_token(settings, store, clock)
    if isinstance(token, Failure):
        return ToolOutcome(token.text, True)
    data = call_graph(settings.graph_url, token, plan)
    if isinstance(data, Failure):
        return ToolOutcome(data.text, True)
    return ToolOutcome(json.dumps(spec.shape(data), ensure_ascii=False))


def serve(settings: Settings, store: Store) -> int:
    # Edge: stdio loop
    state = ServerState(settings, lambda name, args: run_tool(settings, store, name, args))
    log("started")
    for line in sys.stdin:
        if not line.strip():
            continue
        response = handle_line(line, state)
        if response is not None:
            sys.stdout.write(response + "\n")
            sys.stdout.flush()
    return 0


def whoami(settings: Settings, token: str) -> Json | Failure:
    # Edge: HTTP
    data = call_graph(
        settings.graph_url,
        token,
        GraphRequest("GET", "/me", (("$select", "id,displayName,userPrincipalName"),)),
    )
    if isinstance(data, Failure):
        return data
    return account.account_object(get_str(data, "displayName"), get_str(data, "userPrincipalName"))


def account_text(who: Json) -> str:
    return f"{get_str(who, 'displayName')} <{get_str(who, 'userPrincipalName')}>"


def whoami_text(settings: Settings, token: str) -> str | Failure:
    # Edge: HTTP
    who = whoami(settings, token)
    return who if isinstance(who, Failure) else account_text(who)


def emit(data: Json) -> None:
    # Edge: stdout. One JSON object and nothing else.
    print(account.render(data), flush=True)


def login_failed(failure: Failure, as_json: bool) -> int:
    # Edge: terminal
    print(failure.text, file=sys.stderr)
    if as_json:
        emit(account.login_object(False, None, ""))
    return account.login_exit_code(failure.kind)


def login(settings: Settings, store: Store, as_json: bool = False) -> int:
    # Edge: terminal, HTTP and store
    scopes = scopes_for(settings.groups)
    prompts = sys.stderr if as_json else sys.stdout
    code = auth.start_device_flow(settings.login_url, settings.tenant, settings.client_id, scopes)
    if isinstance(code, Failure):
        return login_failed(code, as_json)
    print(
        f"To sign in, open {code.verification_uri} and enter the code {code.user_code}",
        file=prompts,
        flush=True,
    )
    tokens = auth.wait_for_tokens(settings.login_url, settings.tenant, settings.client_id, code)
    if isinstance(tokens, Failure):
        return login_failed(tokens, as_json)
    try:
        store.save(auth.tokens_to_json(tokens))
    except OSError:
        print("sign-in worked but the tokens could not be stored", file=sys.stderr)
        return account.EXIT_UNKNOWN
    who = whoami(settings, tokens.access_token)
    if as_json:
        emit(account.login_object(True, None if isinstance(who, Failure) else who, tokens.scope))
    else:
        print(f"Signed in as {who.text if isinstance(who, Failure) else account_text(who)}")
    return account.EXIT_OK


def status(settings: Settings, store: Store, as_json: bool = False, clock: Clock = time.time) -> int:
    # Edge: terminal, HTTP and store
    resolved = resolve(settings, store, clock)
    tokens, failure = resolved.tokens, resolved.failure
    who: Json = None
    state, detail = account.SIGNED_IN, "signed in"
    if failure is not None:
        state = account.NOT_SIGNED_IN if failure.kind == "unsigned" else account.UNKNOWN
        detail = failure.text
    elif tokens is not None:
        fetched = whoami(settings, tokens.access_token)
        if isinstance(fetched, Failure):
            state, detail = account.UNKNOWN, fetched.text
        else:
            who = fetched
    scope = tokens.scope if tokens else ""
    if as_json:
        emit(
            account.status_object(
                state,
                who,
                settings.tenant,
                settings.client_id,
                scope,
                auth.missing_from(scope, scopes_for(settings.groups)),
                tokens.expires_at if tokens else None,
                login_command(settings.launcher),
                detail,
            )
        )
    elif state == account.SIGNED_IN:
        print(f"Signed in as {account_text(who)}")
        print(f"Granted scopes: {scope}")
    else:
        print(detail)
    return account.status_exit_code(state)


def logout(store: Store, as_json: bool = False) -> int:
    # Edge: terminal and store
    try:
        had = store.load() is not None
        store.delete()
    except OSError as err:
        print(f"could not delete the stored sign-in: {err}", file=sys.stderr)
        return account.EXIT_UNKNOWN
    if as_json:
        emit(account.logout_object(had))
    else:
        print("Signed out: stored tokens deleted")
    return account.EXIT_OK


def entry_script() -> str | None:
    # Edge: files. server.py beside the package, in a checkout and in an installer's payload alike.
    script = Path(__file__).resolve().parent.parent / "server.py"
    return str(script) if script.is_file() else None


def main(argv: list[str], env: Mapping[str, str] | None = None) -> int:
    # Edge: process entry
    environ = os.environ if env is None else env
    command = argv[0] if argv else "serve"
    flags = argv[1:]
    as_json = flags == ["--json"] and command != "serve"
    if command not in ("serve", "login", "logout", "status") or (flags and not as_json):
        print("usage: python -m m365_mcp [serve | login|logout|status [--json]]", file=sys.stderr)
        return account.EXIT_CONFIG
    try:
        settings = settings_from_env(environ)
    except ValueError as err:
        print(f"configuration error: {err}", file=sys.stderr)
        return account.EXIT_CONFIG
    if settings.launcher is None:
        settings = dataclasses.replace(
            settings, launcher=default_launcher(sys.executable, entry_script(), environ)
        )
    store = make_store(environ, settings.tenant, settings.client_id)
    if command == "login":
        return login(settings, store, as_json)
    if command == "status":
        return status(settings, store, as_json)
    if command == "logout":
        return logout(store, as_json)
    return serve(settings, store)


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
