"""A fake Graph and login server on 127.0.0.1, from the standard library's http.server."""

from __future__ import annotations

import json
import threading
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass, field
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlsplit

from m365_mcp.common import Json
from tests.samples import (
    ACCESS,
    CHANNEL_MESSAGES,
    CHANNELS,
    CHATS,
    ME,
    MESSAGES,
    REFRESH,
    REPLIES,
    SENT,
    TEAMS,
)

ALL_SCOPES = (
    "Chat.Read ChatMessage.Send Team.ReadBasic.All Channel.ReadBasic.All ChannelMessage.Read.All "
    "User.Read profile openid email"
)


@dataclass(frozen=True)
class Seen:
    method: str
    path: str
    query: dict[str, list[str]]
    auth: str | None
    body: str


@dataclass(frozen=True)
class Fake:
    seen: list[Seen] = field(default_factory=list)
    options: dict[str, int | str] = field(default_factory=dict)
    counters: dict[str, int] = field(default_factory=dict)


Reply = tuple[int, dict[str, str], Json]


def _tokens(scope: str) -> Json:
    return {
        "token_type": "Bearer",
        "scope": scope,
        "expires_in": 3599,
        "access_token": ACCESS,
        "refresh_token": REFRESH,
    }


def respond(fake: Fake, seen: Seen) -> Reply:
    """Pure-ish routing for the fake: the reply to one request."""
    path = seen.path
    count = fake.counters.get(path, 0) + 1
    fake.counters[path] = count
    if path.endswith("/oauth2/v2.0/devicecode"):
        return (
            200,
            {},
            {
                "device_code": "DEVICE-CODE",
                "user_code": "ABCD-1234",
                "verification_uri": "https://microsoft.com/devicelogin",
                "expires_in": 900,
                "interval": 0,
            },
        )
    if path.endswith("/oauth2/v2.0/token"):
        form = parse_qs(seen.body)
        if form.get("grant_type") == ["refresh_token"]:
            if fake.options.get("refresh_fail"):
                return 400, {}, {"error": "invalid_grant", "error_description": "gone"}
            return 200, {}, _tokens(str(fake.options.get("scope", ALL_SCOPES)))
        if fake.options.get("login_error"):
            return 400, {}, {"error": str(fake.options["login_error"])}
        if count == 1:
            return 400, {}, {"error": "authorization_pending"}
        return 200, {}, _tokens(str(fake.options.get("scope", ALL_SCOPES)))
    if seen.auth is None or not seen.auth.startswith("Bearer " + ACCESS[:12]):
        return 401, {}, {"error": {"code": "InvalidAuthenticationToken", "message": "bad"}}
    if fake.options.get("graph_error"):
        message = f"leaky message with {seen.auth}"
        return 500, {}, {"error": {"code": "boom", "message": message}}
    if path == "/me":
        return 200, {}, ME
    if path == "/me/chats":
        return 200, {}, CHATS
    if path == "/me/joinedTeams":
        return 200, {}, TEAMS
    if path.startswith("/teams/"):
        parts = path.split("/")  # "", "teams", team, "channels", [channel, "messages", [message, "replies"]]
        if len(parts) == 4 and parts[3] == "channels":
            return 200, {}, CHANNELS
        if len(parts) == 6 and parts[5] == "messages":
            return 200, {}, CHANNEL_MESSAGES
        if len(parts) == 8 and parts[5] == "messages" and parts[7] == "replies":
            return 200, {}, REPLIES
    if path.startswith("/chats/") and path.endswith("/messages"):
        if seen.method == "POST":
            return 201, {}, SENT
        throttles = int(fake.options.get("throttle", 0))
        if count <= throttles:
            return 429, {"Retry-After": "0"}, {"error": {"code": "TooManyRequests"}}
        return 200, {}, MESSAGES
    return 404, {}, {"error": {"code": "NotFound"}}


def _handler(fake: Fake) -> type[BaseHTTPRequestHandler]:
    class Handler(BaseHTTPRequestHandler):
        def _serve(self) -> None:
            length = int(self.headers.get("Content-Length") or 0)
            body = self.rfile.read(length).decode() if length else ""
            parts = urlsplit(self.path)
            query = parse_qs(parts.query)
            seen = Seen(self.command, parts.path, query, self.headers.get("Authorization"), body)
            fake.seen.append(seen)
            status, headers, data = respond(fake, seen)
            payload = json.dumps(data).encode()
            self.send_response(status)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(payload)))
            for key, value in headers.items():
                self.send_header(key, value)
            self.end_headers()
            self.wfile.write(payload)

        do_GET = _serve
        do_POST = _serve

        def log_message(self, format: str, *args: object) -> None:
            return None

    return Handler


@dataclass(frozen=True)
class Running:
    url: str
    fake: Fake


@contextmanager
def running_fake(options: dict[str, int | str] | None = None) -> Iterator[Running]:
    # Edge: a local server thread
    fake = Fake(options=dict(options or {}))
    server = ThreadingHTTPServer(("127.0.0.1", 0), _handler(fake))
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        yield Running(f"http://127.0.0.1:{server.server_address[1]}", fake)
    finally:
        server.shutdown()
        server.server_close()
        thread.join()
