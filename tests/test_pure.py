"""Unit tests: protocol, tools, text, config and the device flow's state handling."""

from __future__ import annotations

import json

from m365_mcp import account, auth
from m365_mcp.common import Failure, Json
from m365_mcp.config import (
    GRAPH_CLI_CLIENT_ID,
    Settings,
    default_launcher,
    not_signed_in_text,
    scopes_for,
    settings_from_env,
)
from m365_mcp.graph import build_url, graph_error_text, retry_delay, should_retry
from m365_mcp.protocol import ServerState, ToolOutcome, handle_line, handle_message
from m365_mcp.text import html_to_text
from m365_mcp.tools import GraphRequest, find_tool, tool_listing
from tests.samples import CHAT_ID, CHATS, ME, MESSAGES, SENT

ENV = {"M365_MCP_CLIENT_ID": "client-1"}


def settings(**extra: str) -> Settings:
    return settings_from_env({**ENV, **extra})


def state(s: Settings | None = None) -> ServerState:
    return ServerState(s or settings(), lambda name, args: ToolOutcome(f"ran {name} {json.dumps(args)}"))


def rpc(method: str, params: Json = None, msg_id: int | None = 1) -> Json:
    message: dict[str, Json] = {"jsonrpc": "2.0", "method": method}
    if msg_id is not None:
        message["id"] = msg_id
    if params is not None:
        message["params"] = params
    return handle_message(message, state())


# ---- config ----------------------------------------------------------------------------------


def test_settings_defaults() -> None:
    s = settings()
    assert (s.tenant, s.groups, s.send_chats, s.send_prefix) == (
        "organizations",
        frozenset({"teams-read"}),
        frozenset(),
        "[agent] ",
    )


def test_settings_default_to_graph_cli_tools_and_need_known_groups() -> None:
    assert settings_from_env({}).client_id == GRAPH_CLI_CLIENT_ID
    assert settings_from_env({"M365_MCP_CLIENT_ID": " "}).client_id == GRAPH_CLI_CLIENT_ID
    assert settings_from_env(ENV).client_id == "client-1"
    try:
        settings_from_env({**ENV, "M365_MCP_TOOLS": "teams-read,nope"})
    except ValueError as err:
        assert str(err)
    else:
        raise AssertionError("expected ValueError")


def test_settings_lists_and_prefix() -> None:
    s = settings(
        M365_MCP_TOOLS="teams-read, teams-send", M365_MCP_SEND_CHATS="a, b,,", M365_MCP_SEND_PREFIX=""
    )
    assert s.groups == {"teams-read", "teams-send"}
    assert s.send_chats == {"a", "b"}
    assert s.send_prefix == ""
    assert settings(M365_MCP_SEND_PREFIX="[agent]").send_prefix == "[agent] "
    assert settings(M365_MCP_SEND_PREFIX="[a]\n").send_prefix == "[a]\n"


def test_scopes_per_group() -> None:
    assert scopes_for(frozenset({"teams-read"})) == ["offline_access", "User.Read", "Chat.Read"]
    both = scopes_for(frozenset({"teams-read", "teams-send"}))
    assert both == ["offline_access", "User.Read", "Chat.Read", "ChatMessage.Send"]
    assert not any("Mail" in s for s in both)


def test_default_launcher_names_this_copy_and_its_settings() -> None:
    assert default_launcher("/v/bin/python", "/p/server.py", {}) == "/v/bin/python /p/server.py"
    assert default_launcher("/v/bin/python", None, {}) == "/v/bin/python -m m365_mcp"
    env = {
        "M365_MCP_TENANT": "contoso.com",
        "M365_MCP_TOOLS": "teams-read,teams-send",
        "M365_MCP_SEND_CHATS": "c1",
    }
    assert default_launcher("/a b/python", "/p/server.py", env) == (
        "M365_MCP_TENANT=contoso.com M365_MCP_TOOLS=teams-read,teams-send '/a b/python' /p/server.py"
    )
    assert default_launcher("/py", "/s.py", {"M365_MCP_CLIENT_ID": " "}) == "/py /s.py"


def test_not_signed_in_text() -> None:
    assert not_signed_in_text(None) == "not signed in: run python -m m365_mcp login"
    assert "/opt/launch.sh login" in not_signed_in_text("/opt/launch.sh")


# ---- protocol --------------------------------------------------------------------------------


def test_initialize() -> None:
    out = rpc("initialize", {"protocolVersion": "2025-03-26"})
    assert isinstance(out, dict)
    assert out["result"] == {
        "protocolVersion": "2025-06-18",
        "capabilities": {"tools": {}},
        "serverInfo": {"name": "m365-mcp", "version": "0.1.0"},
    }


def test_notification_gets_no_response_and_ping_works() -> None:
    assert rpc("notifications/initialized", msg_id=None) is None
    assert rpc("ping") == {"jsonrpc": "2.0", "id": 1, "result": {}}


def test_unknown_method() -> None:
    out = rpc("resources/list")
    assert isinstance(out, dict)
    assert out["error"] == {"code": -32601, "message": "method not found: resources/list"}


def test_tools_call_wraps_outcome_and_error_flag() -> None:
    out = rpc("tools/call", {"name": "whoami", "arguments": {"x": 1}})
    assert out == {
        "jsonrpc": "2.0",
        "id": 1,
        "result": {"content": [{"type": "text", "text": 'ran whoami {"x": 1}'}], "isError": False},
    }
    failing = ServerState(settings(), lambda n, a: ToolOutcome("nope", True))
    res = handle_message({"id": 2, "method": "tools/call", "params": {"name": "x"}}, failing)
    assert isinstance(res, dict) and res["result"] == {
        "content": [{"type": "text", "text": "nope"}],
        "isError": True,
    }


def test_tools_call_without_name_is_invalid_params() -> None:
    out = rpc("tools/call", {})
    assert isinstance(out, dict) and out["error"] == {
        "code": -32602,
        "message": "tools/call needs a tool name",
    }


def test_parse_error_and_non_object() -> None:
    assert handle_line("{not json", state()) is not None
    assert '"code": -32700' in (handle_line("{not json", state()) or "")
    assert '"code": -32600' in (handle_line("[1]", state()) or "")
    assert handle_line('{"jsonrpc":"2.0","method":"notifications/initialized"}', state()) is None


def names(groups: frozenset[str]) -> list[str]:
    listing = tool_listing(groups)
    return [t["name"] for t in listing if isinstance(t, dict) and isinstance(t["name"], str)]


def test_tools_list_per_group() -> None:
    assert names(frozenset({"teams-read"})) == ["whoami", "teams_list_chats", "teams_read_messages"]
    assert names(frozenset({"teams-send"})) == ["teams_send_message"]
    assert len(names(frozenset({"teams-read", "teams-send"}))) == 4
    assert find_tool(frozenset({"teams-read"}), "teams_send_message") is None


# ---- tools: plans ----------------------------------------------------------------------------


def plan(name: str, args: dict[str, Json], s: Settings | None = None) -> GraphRequest | Failure:
    s = s or settings(M365_MCP_TOOLS="teams-read,teams-send", M365_MCP_SEND_CHATS=CHAT_ID)
    spec = find_tool(s.groups, name)
    assert spec is not None
    return spec.plan(s, args)


def test_list_chats_plan_and_bounds() -> None:
    p = plan("teams_list_chats", {})
    assert isinstance(p, GraphRequest) and p.path == "/me/chats"
    assert dict(p.query) == {
        "$expand": "members",
        "$orderby": "lastMessagePreview/createdDateTime desc",
        "$top": "20",
    }
    for bad in (0, 51, "5", True, 2.5):
        assert isinstance(plan("teams_list_chats", {"top": bad}), Failure)
    ok = plan("teams_list_chats", {"top": 50})
    assert isinstance(ok, GraphRequest) and dict(ok.query)["$top"] == "50"


def test_read_messages_plan() -> None:
    p = plan("teams_read_messages", {"chat_id": CHAT_ID, "since": "2026-02-01T09:00:00Z", "top": 5})
    assert isinstance(p, GraphRequest)
    assert p.path == "/chats/19%3A2da4c29f6d7041eca70b638b43d45437%40thread.v2/messages"
    assert dict(p.query) == {
        "$top": "5",
        "$orderby": "lastModifiedDateTime desc",
        "$filter": "lastModifiedDateTime gt 2026-02-01T09:00:00Z",
    }


def test_read_messages_rejects_bad_arguments() -> None:
    bad: list[dict[str, Json]] = [
        {},
        {"chat_id": ""},
        {"chat_id": 5},
        {"chat_id": "x", "since": "yesterday"},
        {"chat_id": "x", "since": 3},
    ]
    for args in bad:
        assert isinstance(plan("teams_read_messages", args), Failure), args
    for good in ("2026-02-01T09:00:00Z", "2026-02-01T09:00:00+01:00", "2026-02-01"):
        assert isinstance(plan("teams_read_messages", {"chat_id": "x", "since": good}), GraphRequest)


def test_send_allowlist_and_prefix() -> None:
    p = plan("teams_send_message", {"chat_id": CHAT_ID, "text": "hello"})
    assert isinstance(p, GraphRequest) and p.method == "POST"
    assert p.body == {"body": {"contentType": "text", "content": "[agent] hello"}}
    refused = plan("teams_send_message", {"chat_id": "19:other", "text": "hello"})
    assert isinstance(refused, Failure) and "M365_MCP_SEND_CHATS" in refused.text
    empty = settings(M365_MCP_TOOLS="teams-send")
    assert isinstance(plan("teams_send_message", {"chat_id": CHAT_ID, "text": "x"}, empty), Failure)
    custom = settings(M365_MCP_TOOLS="teams-send", M365_MCP_SEND_CHATS="c", M365_MCP_SEND_PREFIX="[bot] ")
    q = plan("teams_send_message", {"chat_id": "c", "text": "hi"}, custom)
    assert isinstance(q, GraphRequest) and q.body == {"body": {"contentType": "text", "content": "[bot] hi"}}


def test_send_rejects_empty_text() -> None:
    assert isinstance(plan("teams_send_message", {"chat_id": CHAT_ID, "text": "  "}), Failure)
    assert isinstance(plan("teams_send_message", {"chat_id": CHAT_ID}), Failure)


# ---- tools: shaping --------------------------------------------------------------------------


def shape(name: str, data: Json) -> Json:
    spec = find_tool(frozenset({"teams-read", "teams-send"}), name)
    assert spec is not None
    return spec.shape(data)


def test_shape_whoami() -> None:
    assert shape("whoami", ME) == {
        "id": "48d31887-5fad-4d73-a9f5-3c356e68a038",
        "displayName": "Adele Vance",
        "userPrincipalName": "AdeleV@contoso.com",
    }


def test_shape_chats() -> None:
    out = shape("teams_list_chats", CHATS)
    assert isinstance(out, dict)
    chats = out["chats"]
    assert isinstance(chats, list) and len(chats) == 2
    assert chats[0] == {
        "id": CHAT_ID,
        "topic": "Project Falcon",
        "chatType": "group",
        "lastUpdated": "2026-02-01T10:30:00Z",
        "members": ["Adele Vance", "Megan Bowen"],
    }
    assert isinstance(chats[1], dict) and chats[1]["topic"] is None


def test_shape_messages() -> None:
    out = shape("teams_read_messages", MESSAGES)
    assert out == {
        "messages": [
            {
                "id": "1616990032035",
                "from": {"id": "u2", "displayName": "Megan Bowen"},
                "created": "2026-02-01T10:30:00Z",
                "text": "@Adele Vance, please review & reply.\nThanks!",
            },
            {
                "id": "1616989000000",
                "from": {"id": "u1", "displayName": "Adele Vance"},
                "created": "2026-02-01T09:00:00Z",
                "text": "plain <b>text</b>",
                "reply_to": "1616988000000",
            },
        ],
        "next": "https://graph.microsoft.com/v1.0/chats/x/messages?$skiptoken=abc",
    }


def test_shape_sent_and_empty() -> None:
    assert shape("teams_send_message", SENT) == {"id": "1616991000000", "created": "2026-02-01T11:00:00Z"}
    assert shape("teams_read_messages", {}) == {"messages": []}
    assert shape("teams_list_chats", None) == {"chats": []}


# ---- text ------------------------------------------------------------------------------------


def test_html_to_text() -> None:
    assert (
        html_to_text('<p>Hi <at id="0">Ann Lee</at>!</p><p>Next&nbsp;line</p>') == "Hi @Ann Lee!\n\nNext line"
    )
    assert html_to_text("a<br/>b<br>c") == "a\nb\nc"
    assert html_to_text('x<attachment id="1">hidden</attachment>y<script>z()</script>') == "xy"
    assert html_to_text("") == ""
    assert html_to_text("1 &lt; 2 &amp;&amp; 3") == "1 < 2 && 3"


# ---- graph helpers ---------------------------------------------------------------------------


def test_build_url_encodes_query() -> None:
    req = GraphRequest("GET", "/me/chats", (("$filter", "a gt 2026-01-01T00:00:00Z"), ("$top", "5")))
    assert (
        build_url("http://h/v1.0", req)
        == "http://h/v1.0/me/chats?$filter=a%20gt%202026-01-01T00%3A00%3A00Z&$top=5"
    )


def test_retry_rules() -> None:
    assert should_retry(429, 0, 3) and should_retry(503, 2, 3)
    assert not should_retry(429, 3, 3) and not should_retry(500, 0, 3) and not should_retry(200, 0, 3)
    assert retry_delay("7", 0) == 7.0
    assert retry_delay("0", 1) == 0.0
    assert retry_delay("9999", 0) == 60.0
    assert retry_delay(None, 2) == 4.0
    assert retry_delay("Wed, 21 Oct 2026 07:28:00 GMT", 1) == 2.0


def test_graph_error_text_has_status_and_code_only() -> None:
    body: Json = {"error": {"code": "Forbidden", "message": "Bearer SECRET"}}
    text = graph_error_text(403, body)
    assert "403" in text and "Forbidden" in text and "SECRET" not in text
    assert "unknown" in graph_error_text(500, None)


# ---- device flow state -----------------------------------------------------------------------

TOKEN_OK: Json = {"access_token": "a", "refresh_token": "r", "expires_in": 3600, "scope": "User.Read"}


def test_bodies() -> None:
    assert auth.devicecode_body("c", ["a", "b"]) == "client_id=c&scope=a+b"
    assert "grant_type=urn%3Aietf%3Aparams%3Aoauth%3Agrant-type%3Adevice_code" in auth.poll_body("c", "d")
    body = auth.refresh_body("c", "r", ["a"])
    assert "grant_type=refresh_token" in body and "refresh_token=r" in body


def test_poll_states() -> None:
    assert auth.interpret_poll(400, {"error": "authorization_pending"}, 5.0, 0) == auth.Pending(5.0)
    assert auth.interpret_poll(400, {"error": "slow_down"}, 5.0, 0) == auth.Pending(10.0)
    expired = auth.interpret_poll(400, {"error": "expired_token"}, 5.0, 0)
    assert isinstance(expired, Failure) and "expired" in expired.text
    declined = auth.interpret_poll(400, {"error": "authorization_declined"}, 5.0, 0)
    assert isinstance(declined, Failure) and "declined" in declined.text
    other = auth.interpret_poll(400, {"error": "invalid_client", "error_description": "SECRET"}, 5.0, 0)
    assert isinstance(other, Failure) and other.text == "sign-in failed: invalid_client"
    granted = auth.interpret_poll(200, TOKEN_OK, 5.0, 1000.0)
    assert granted == auth.Granted(auth.Tokens("a", "r", 4600.0, "User.Read"))
    assert isinstance(auth.interpret_poll(200, {"access_token": "a"}, 5.0, 0), Failure)


def test_parse_device_code() -> None:
    data: Json = {"device_code": "d", "user_code": "u", "verification_uri": "https://x", "interval": 0}
    assert auth.parse_device_code(200, data) == auth.DeviceCode("d", "u", "https://x", 0.0, 900.0)
    assert isinstance(auth.parse_device_code(400, {"error": "invalid_client"}), Failure)
    assert isinstance(auth.parse_device_code(200, {}), Failure)


def test_refresh_timing() -> None:
    t = auth.Tokens("a", "r", 10_000.0, "")
    assert not auth.needs_refresh(t, 10_000.0 - auth.REFRESH_MARGIN_S - 1)
    assert auth.needs_refresh(t, 10_000.0 - auth.REFRESH_MARGIN_S)
    assert auth.needs_refresh(t, 20_000.0)


def test_refresh_keeps_old_refresh_token_when_none_returned() -> None:
    parsed = auth.parse_tokens({"access_token": "a2", "expires_in": 60}, 0.0, previous_refresh="old")
    assert parsed == auth.Tokens("a2", "old", 60.0, "")


def test_missing_scopes() -> None:
    t = auth.Tokens("a", "r", 0, "Chat.Read User.Read https://graph.microsoft.com/ChatMessage.Send openid")
    assert auth.missing_scopes(t, ["offline_access", "User.Read", "Chat.Read", "ChatMessage.Send"]) == []
    assert auth.missing_scopes(t, ["Mail.ReadWrite"]) == ["Mail.ReadWrite"]


def test_tokens_roundtrip() -> None:
    t = auth.Tokens("a", "r", 12.5, "s")
    assert auth.tokens_from_json(auth.tokens_to_json(t)) == t
    assert auth.tokens_from_json("not json") is None
    assert auth.tokens_from_json("{}") is None


# ---- the account commands' contract ----------------------------------------------------------


def test_exit_codes() -> None:
    assert [account.status_exit_code(s) for s in ("signed_in", "not_signed_in", "unknown")] == [0, 3, 1]
    assert [account.login_exit_code(k) for k in (None, "unfinished", "error", "refused")] == [0, 3, 1, 1]


def test_unfinished_sign_in_is_marked() -> None:
    for code in ("expired_token", "authorization_declined", "access_denied"):
        failed = auth.interpret_poll(400, {"error": code}, 5.0, 0)
        assert isinstance(failed, Failure) and failed.kind == "unfinished"
    other = auth.interpret_poll(400, {"error": "invalid_client"}, 5.0, 0)
    assert isinstance(other, Failure) and other.kind == "error"


def test_refusal_kind() -> None:
    assert [auth.refusal_kind(s) for s in (400, 401, 429, 500, 503)] == [
        "refused",
        "refused",
        "error",
        "error",
        "error",
    ]


def test_status_object() -> None:
    who = account.account_object("Adele", "a@x")
    data = account.status_object("signed_in", who, "t", "c", "A B", [], 0.0, "cmd login", "signed in")
    assert data == {
        "signed_in": True,
        "state": "signed_in",
        "account": who,
        "tenant": "t",
        "client_id": "c",
        "scopes": ["A", "B"],
        "missing_scopes": [],
        "expires_at": "1970-01-01T00:00:00Z",
        "login": "cmd login",
        "detail": "signed in",
    }
    off = account.status_object("unknown", who, "t", "c", "", ["X"], None, "l", "d")
    assert isinstance(off, dict) and off["account"] is None and off["signed_in"] is False
    assert off["expires_at"] is None and off["scopes"] == []


def test_login_and_logout_objects() -> None:
    assert account.login_object(False, None, "") == {"signed_in": False, "account": None, "scopes": []}
    assert account.logout_object(True) == {"signed_out": True, "had_sign_in": True}
    assert account.render({"a": "é"}) == '{"a": "é"}'


def test_missing_from_without_a_sign_in() -> None:
    assert auth.missing_from("", ["offline_access", "User.Read"]) == ["User.Read"]
