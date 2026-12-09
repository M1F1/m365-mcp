"""The command line (login, logout, status) and the stdio server loop."""

from __future__ import annotations

import dataclasses
import json
import os
import sys
import time
from collections.abc import Callable, Mapping
from pathlib import Path

from m365_mcp import auth
from m365_mcp.auth import Tokens
from m365_mcp.common import Failure, Json, get_str
from m365_mcp.config import Settings, default_launcher, not_signed_in_text, scopes_for, settings_from_env
from m365_mcp.graph import call_graph
from m365_mcp.protocol import ServerState, ToolOutcome, handle_line
from m365_mcp.store import Store, make_store
from m365_mcp.tools import GraphRequest, find_tool

Clock = Callable[[], float]


def log(message: str) -> None:
    # Edge: stderr. Never message texts or tokens.
    print(f"m365-mcp: {message}", file=sys.stderr, flush=True)


def load_tokens(store: Store) -> Tokens | None:
    # Edge: store
    try:
        raw = store.load()
    except OSError:
        return None
    return None if raw is None else auth.tokens_from_json(raw)


def access_token(settings: Settings, store: Store, clock: Clock) -> str | Failure:
    # Edge: store and HTTP
    unsigned = Failure(not_signed_in_text(settings.launcher))
    tokens = load_tokens(store)
    if tokens is None:
        return unsigned
    scopes = scopes_for(settings.groups)
    if auth.missing_scopes(tokens, scopes):
        return Failure(f"{unsigned.text} (the stored sign-in lacks scopes this tool set needs)")
    if auth.needs_refresh(tokens, clock()):
        refreshed = auth.refresh_tokens(
            settings.login_url, settings.tenant, settings.client_id, tokens, scopes, clock()
        )
        if isinstance(refreshed, Failure):
            return unsigned
        try:
            store.save(auth.tokens_to_json(refreshed))
        except OSError:
            log("could not store refreshed tokens")
        tokens = refreshed
    return tokens.access_token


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


def whoami_text(settings: Settings, token: str) -> str | Failure:
    # Edge: HTTP
    data = call_graph(
        settings.graph_url,
        token,
        GraphRequest("GET", "/me", (("$select", "id,displayName,userPrincipalName"),)),
    )
    if isinstance(data, Failure):
        return data
    return f"{get_str(data, 'displayName')} <{get_str(data, 'userPrincipalName')}>"


def login(settings: Settings, store: Store) -> int:
    # Edge: terminal, HTTP and store
    scopes = scopes_for(settings.groups)
    code = auth.start_device_flow(settings.login_url, settings.tenant, settings.client_id, scopes)
    if isinstance(code, Failure):
        print(code.text, file=sys.stderr)
        return 1
    print(f"To sign in, open {code.verification_uri} and enter the code {code.user_code}", flush=True)
    tokens = auth.wait_for_tokens(settings.login_url, settings.tenant, settings.client_id, code)
    if isinstance(tokens, Failure):
        print(tokens.text, file=sys.stderr)
        return 1
    store.save(auth.tokens_to_json(tokens))
    who = whoami_text(settings, tokens.access_token)
    print(f"Signed in as {who.text if isinstance(who, Failure) else who}")
    return 0


def status(settings: Settings, store: Store) -> int:
    # Edge: terminal, HTTP and store
    token = access_token(settings, store, time.time)
    if isinstance(token, Failure):
        print(token.text)
        return 1
    who = whoami_text(settings, token)
    if isinstance(who, Failure):
        print(who.text)
        return 1
    tokens = load_tokens(store)
    print(f"Signed in as {who}")
    print(f"Granted scopes: {tokens.scope if tokens else ''}")
    return 0


def entry_script() -> str | None:
    # Edge: files. server.py beside the package, in a checkout and in aart-cli's payload alike.
    script = Path(__file__).resolve().parent.parent / "server.py"
    return str(script) if script.is_file() else None


def main(argv: list[str], env: Mapping[str, str] | None = None) -> int:
    # Edge: process entry
    environ = os.environ if env is None else env
    command = argv[0] if argv else "serve"
    if command not in ("serve", "login", "logout", "status"):
        print("usage: python -m m365_mcp [serve|login|logout|status]", file=sys.stderr)
        return 2
    try:
        settings = settings_from_env(environ)
    except ValueError as err:
        print(f"configuration error: {err}", file=sys.stderr)
        return 2
    if settings.launcher is None:
        settings = dataclasses.replace(
            settings, launcher=default_launcher(sys.executable, entry_script(), environ)
        )
    store = make_store(environ, settings.tenant, settings.client_id)
    if command == "login":
        return login(settings, store)
    if command == "status":
        return status(settings, store)
    if command == "logout":
        store.delete()
        print("Signed out: stored tokens deleted")
        return 0
    return serve(settings, store)


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
