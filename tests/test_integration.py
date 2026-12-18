"""Integration: a fake Graph and login server, and the real server over stdio as a subprocess."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from collections.abc import Callable
from pathlib import Path

import pytest

from m365_mcp import __main__ as cli
from m365_mcp import auth
from m365_mcp.common import Json
from m365_mcp.config import settings_from_env
from m365_mcp.protocol import ToolOutcome
from m365_mcp.store import file_store
from tests.fakes import Running, running_fake
from tests.samples import ACCESS, CHANNEL_ID, CHAT_ID, MARKS, REFRESH, ROOT_MESSAGE_ID, TEAM_ID

ROOT = Path(__file__).resolve().parent.parent


def env_for(url: str, state: Path, **extra: str) -> dict[str, str]:
    return {
        "PATH": os.environ.get("PATH", ""),
        "HOME": str(state),
        "XDG_STATE_HOME": str(state),
        "M365_MCP_STORE": "file",
        "M365_MCP_CLIENT_ID": "client-1",
        "M365_MCP_TENANT": "contoso",
        "M365_MCP_GRAPH_URL": url,
        "M365_MCP_LOGIN_URL": url,
        **extra,
    }


def run_cli(command: str, env: dict[str, str], *flags: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, "-m", "m365_mcp", command, *flags],
        env=env,
        cwd=ROOT,
        capture_output=True,
        text=True,
        timeout=60,
        check=False,
    )


def rpc_session(env: dict[str, str], calls: list[tuple[str, Json]]) -> tuple[list[Json], str]:
    """Send initialize, then each call; return responses (by order) and stderr."""
    lines = [{"jsonrpc": "2.0", "id": 0, "method": "initialize", "params": {}}]
    lines.append({"jsonrpc": "2.0", "method": "notifications/initialized"})
    for i, (method, params) in enumerate(calls, start=1):
        lines.append({"jsonrpc": "2.0", "id": i, "method": method, "params": params})
    proc = subprocess.run(
        [sys.executable, "-m", "m365_mcp"],
        env=env,
        cwd=ROOT,
        input="\n".join(json.dumps(m) for m in lines) + "\n",
        capture_output=True,
        text=True,
        timeout=60,
        check=False,
    )
    out: list[Json] = [json.loads(line) for line in proc.stdout.splitlines()]
    return out, proc.stderr


def call(name: str, args: dict[str, Json]) -> tuple[str, Json]:
    return "tools/call", {"name": name, "arguments": args}


def result_of(response: Json) -> dict[str, Json]:
    assert isinstance(response, dict)
    result = response["result"]
    assert isinstance(result, dict)
    return result


def text_of(response: Json) -> str:
    content = result_of(response)["content"]
    assert isinstance(content, list) and isinstance(content[0], dict)
    text = content[0]["text"]
    assert isinstance(text, str)
    return text


def tool_names(response: Json) -> list[Json]:
    tools = result_of(response)["tools"]
    assert isinstance(tools, list)
    return [t["name"] for t in tools if isinstance(t, dict)]


def logged_in(url: str, tmp_path: Path, **extra: str) -> dict[str, str]:
    env = env_for(url, tmp_path, **extra)
    done = run_cli("login", env)
    assert done.returncode == 0, done.stderr
    return env


# ---- login -----------------------------------------------------------------------------------


def test_login_status_logout(tmp_path: Path) -> None:
    with running_fake() as srv:
        env = env_for(srv.url, tmp_path, M365_MCP_TOOLS="teams-read,teams-send")
        done = run_cli("login", env)
        assert done.returncode == 0, done.stderr
        assert "ABCD-1234" in done.stdout and "https://microsoft.com/devicelogin" in done.stdout
        assert "Adele Vance" in done.stdout
        stored = list((tmp_path / "m365-mcp").glob("*.json"))
        assert len(stored) == 1 and stored[0].stat().st_mode & 0o777 == 0o600
        device = next(s for s in srv.fake.seen if s.path.endswith("/devicecode"))
        assert device.path == "/contoso/oauth2/v2.0/devicecode"
        assert "scope=offline_access+User.Read+Chat.Read+ChatMessage.Send" in device.body
        polls = [s for s in srv.fake.seen if s.path.endswith("/token")]
        assert len(polls) == 2  # pending, then success

        status = run_cli("status", env)
        assert status.returncode == 0
        assert "Adele Vance <AdeleV@contoso.com>" in status.stdout and "Chat.Read" in status.stdout
        for mark in MARKS:
            assert mark not in status.stdout + status.stderr + done.stdout + done.stderr

        assert run_cli("logout", env).returncode == 0
        assert not list((tmp_path / "m365-mcp").glob("*.json"))
        again = run_cli("status", env)
        assert again.returncode == 3 and "not signed in" in again.stdout


def one_object(done: subprocess.CompletedProcess[str]) -> dict[str, Json]:
    """stdout holds exactly one JSON object and nothing else."""
    data = json.loads(done.stdout)
    assert isinstance(data, dict) and done.stdout.count("\n") == 1
    return data


def test_json_contract(tmp_path: Path) -> None:
    outputs: list[str] = []
    with running_fake() as srv:
        env = env_for(srv.url, tmp_path)
        out = run_cli("status", env, "--json")
        outputs.append(out.stdout + out.stderr)
        data = one_object(out)
        assert out.returncode == 3 and data["state"] == "not_signed_in" and data["signed_in"] is False
        assert data["account"] is None and data["expires_at"] is None and data["tenant"] == "contoso"
        assert data["missing_scopes"] == ["User.Read", "Chat.Read"]
        assert isinstance(data["login"], str) and data["login"].endswith(" login")

        gone = run_cli("logout", env, "--json")
        outputs.append(gone.stdout + gone.stderr)
        assert gone.returncode == 0 and one_object(gone) == {"signed_out": True, "had_sign_in": False}

        done = run_cli("login", env, "--json")
        outputs.append(done.stdout + done.stderr)
        signed = one_object(done)
        assert done.returncode == 0 and signed["signed_in"] is True
        assert signed["account"] == {"displayName": "Adele Vance", "userPrincipalName": "AdeleV@contoso.com"}
        assert "ABCD-1234" in done.stderr and "ABCD-1234" not in done.stdout

        out = run_cli("status", env, "--json")
        outputs.append(out.stdout + out.stderr)
        data = one_object(out)
        assert out.returncode == 0 and data["state"] == "signed_in" and data["signed_in"] is True
        assert data["account"] == signed["account"] and data["missing_scopes"] == []
        assert isinstance(data["expires_at"], str) and data["expires_at"].endswith("Z")
        scopes = data["scopes"]
        assert isinstance(scopes, list) and "Chat.Read" in scopes

        wider = run_cli("status", {**env, "M365_MCP_TOOLS": "teams-read,teams-send"}, "--json")
        outputs.append(wider.stdout + wider.stderr)
        assert wider.returncode == 0  # the fake grants every scope

        out = run_cli("logout", env, "--json")
        outputs.append(out.stdout + out.stderr)
        assert out.returncode == 0 and one_object(out) == {"signed_out": True, "had_sign_in": True}
    for text in outputs:
        for mark in MARKS:
            assert mark not in text, text


def test_status_exit_codes(tmp_path: Path) -> None:
    with running_fake() as srv:
        env = logged_in(srv.url, tmp_path, M365_MCP_TOOLS="teams-read")
        # scopes missing: not signed in (3)
        narrow = {**env, "M365_MCP_TOOLS": "teams-read,teams-send"}
        with running_fake({"scope": "User.Read Chat.Read"}) as narrow_srv:
            env2 = logged_in(narrow_srv.url, tmp_path / "n", M365_MCP_TOOLS="teams-read")
            out = run_cli("status", {**env2, "M365_MCP_TOOLS": "teams-read,teams-send"}, "--json")
            data = one_object(out)
            assert out.returncode == 3 and data["missing_scopes"] == ["ChatMessage.Send"]
        assert run_cli("status", narrow).returncode == 0
        # configuration error (2), in both forms
        bad = {**env, "M365_MCP_TOOLS": "nope"}
        assert run_cli("status", bad).returncode == 2
        assert run_cli("status", bad, "--json").returncode == 2
        assert run_cli("status", env, "--bogus").returncode == 2
    # Graph unreachable: the state is unknown (1)
    down = {**env, "M365_MCP_GRAPH_URL": "http://127.0.0.1:1", "M365_MCP_LOGIN_URL": "http://127.0.0.1:1"}
    out = run_cli("status", down, "--json")
    assert out.returncode == 1 and one_object(out)["state"] == "unknown"
    assert one_object(out)["account"] is None


def test_status_refused_refresh_is_not_signed_in_and_unreachable_is_unknown(tmp_path: Path) -> None:
    with running_fake({"refresh_fail": 1}) as srv:
        env = env_for(srv.url, tmp_path)
        seed(tmp_path / "m365-mcp" / "contoso_client-1.json", expires_at=0.0)
        out = run_cli("status", env, "--json")
        assert out.returncode == 3 and one_object(out)["state"] == "not_signed_in"
    down = {**env, "M365_MCP_LOGIN_URL": "http://127.0.0.1:1"}
    out = run_cli("status", down, "--json")
    assert out.returncode == 1 and one_object(out)["state"] == "unknown"


def test_login_not_finished_exits_3(tmp_path: Path) -> None:
    with running_fake({"login_error": "expired_token"}) as srv:
        env = env_for(srv.url, tmp_path)
        out = run_cli("login", env, "--json")
        assert out.returncode == 3 and one_object(out)["signed_in"] is False
        assert not list((tmp_path / "m365-mcp").glob("*.json"))
    with running_fake({"login_error": "invalid_client"}) as srv:
        assert run_cli("login", env_for(srv.url, tmp_path)).returncode == 1


# ---- tools over stdio ------------------------------------------------------------------------


def test_tools_list_per_group(tmp_path: Path) -> None:
    with running_fake() as srv:
        for groups, expected in (
            ("teams-read", ["whoami", "teams_list_chats", "teams_read_messages"]),
            ("teams-send", ["teams_send_message"]),
            (
                "teams-channels",
                ["teams_list_teams", "teams_list_channels", "teams_read_channel", "teams_read_replies"],
            ),
        ):
            env = env_for(srv.url, tmp_path, M365_MCP_TOOLS=groups)
            responses, _ = rpc_session(env, [("tools/list", {})])
            assert tool_names(responses[1]) == expected


def test_stdout_is_protocol_only_and_unknown_method(tmp_path: Path) -> None:
    with running_fake() as srv:
        responses, stderr = rpc_session(env_for(srv.url, tmp_path), [("ping", {}), ("nope/x", {})])
    assert len(responses) == 3  # initialize, ping, error; the notification is silent
    last = responses[2]
    assert isinstance(last, dict) and last["error"] == {"code": -32601, "message": "method not found: nope/x"}
    assert stderr.strip() == "m365-mcp: started"


def test_not_signed_in_is_an_error_result(tmp_path: Path) -> None:
    with running_fake() as srv:
        env = env_for(srv.url, tmp_path, M365_MCP_LAUNCHER="/opt/m365/launch.sh")
        responses, _ = rpc_session(env, [call("whoami", {})])
        assert result_of(responses[1])["isError"] is True
        assert text_of(responses[1]) == "not signed in: run /opt/m365/launch.sh login"
        assert not [s for s in srv.fake.seen if s.path == "/me"]
        assert not [s for s in srv.fake.seen if s.path.endswith("devicecode")]  # never starts a flow


def test_not_signed_in_names_this_copy(tmp_path: Path) -> None:
    with running_fake() as srv:
        responses, _ = rpc_session(env_for(srv.url, tmp_path), [call("whoami", {})])
        text = text_of(responses[1])
        server = str(Path(__file__).resolve().parent.parent / "server.py")
        assert text.startswith("not signed in: run ") and text.endswith(f"{server} login")
        assert "M365_MCP_CLIENT_ID=client-1" in text


def test_read_tools(tmp_path: Path) -> None:
    with running_fake() as srv:
        env = logged_in(srv.url, tmp_path)
        responses, _ = rpc_session(
            env,
            [
                call("whoami", {}),
                call("teams_list_chats", {"top": 2}),
                call("teams_read_messages", {"chat_id": CHAT_ID, "since": "2026-02-01T00:00:00Z", "top": 3}),
                call("teams_read_messages", {"chat_id": CHAT_ID, "top": 99}),
                call("teams_send_message", {"chat_id": CHAT_ID, "text": "hi"}),
            ],
        )
        assert json.loads(text_of(responses[1]))["displayName"] == "Adele Vance"
        chats = json.loads(text_of(responses[2]))["chats"]
        assert chats[0]["members"] == ["Adele Vance", "Megan Bowen"]
        messages = json.loads(text_of(responses[3]))["messages"]
        assert messages[0]["text"] == "@Adele Vance, please review & reply.\nThanks!"
        assert result_of(responses[4])["isError"] is True and "top must be" in text_of(responses[4])
        assert result_of(responses[5])["isError"] is True  # teams-send is not enabled
        msg_req = next(s for s in srv.fake.seen if s.method == "GET" and s.path.startswith("/chats/"))
        assert msg_req.query["$filter"] == ["lastModifiedDateTime gt 2026-02-01T00:00:00Z"]
        assert msg_req.query["$top"] == ["3"]
        assert msg_req.auth == f"Bearer {ACCESS}"
        assert not [s for s in srv.fake.seen if s.method == "POST" and s.path.startswith("/chats/")]


def test_channel_tools(tmp_path: Path) -> None:
    with running_fake() as srv:
        env = logged_in(srv.url, tmp_path, M365_MCP_TOOLS="teams-channels")
        responses, _ = rpc_session(
            env,
            [
                call("teams_list_teams", {}),
                call("teams_list_channels", {"team_id": TEAM_ID}),
                call("teams_read_channel", {"team_id": TEAM_ID, "channel_id": CHANNEL_ID, "top": 7}),
                call(
                    "teams_read_replies",
                    {"team_id": TEAM_ID, "channel_id": CHANNEL_ID, "message_id": ROOT_MESSAGE_ID},
                ),
                call("teams_read_channel", {"team_id": TEAM_ID, "channel_id": CHANNEL_ID, "top": 99}),
                call("teams_read_messages", {"chat_id": CHAT_ID}),
            ],
        )
        assert json.loads(text_of(responses[1]))["teams"][0] == {
            "id": TEAM_ID,
            "displayName": "Falcon",
            "description": "Project Falcon team",
        }
        assert json.loads(text_of(responses[2]))["channels"][1]["membershipType"] == "private"
        root = json.loads(text_of(responses[3]))["messages"]
        assert root[0]["id"] == ROOT_MESSAGE_ID and root[0]["subject"] == "Release plan"
        assert root[0]["text"] == "@Adele Vance, please review & reply."
        replies = json.loads(text_of(responses[4]))["messages"]
        assert [m["text"] for m in replies] == ["Thanks!", "Done."]
        assert result_of(responses[5])["isError"] is True and "top must be" in text_of(responses[5])
        assert result_of(responses[6])["isError"] is True  # teams-read is not enabled
        gets = [
            s for s in srv.fake.seen if s.method == "GET" and s.path.startswith(("/me/joined", "/teams/"))
        ]
        base = f"/teams/{TEAM_ID}/channels"
        channel = "19%3A561082c0f3f847a58069deb8eb300807%40thread.skype"
        assert [(s.path, s.query) for s in gets] == [
            ("/me/joinedTeams", {}),
            (base, {}),
            (f"{base}/{channel}/messages", {"$top": ["7"]}),
            (f"{base}/{channel}/messages/{ROOT_MESSAGE_ID}/replies", {"$top": ["20"]}),
        ]
        assert all(s.auth == f"Bearer {ACCESS}" for s in gets)


def test_login_asks_for_scopes_of_both_groups(tmp_path: Path) -> None:
    with running_fake() as srv:
        logged_in(srv.url, tmp_path, M365_MCP_TOOLS="teams-read,teams-channels")
        device = next(s for s in srv.fake.seen if s.path.endswith("/devicecode"))
        scope = device.body.split("scope=")[1].split("&")[0]
        assert scope == (
            "offline_access+User.Read+Team.ReadBasic.All+Channel.ReadBasic.All+ChannelMessage.Read.All+Chat.Read"
        )


def test_signin_without_channel_scopes_asks_to_sign_in_again(tmp_path: Path) -> None:
    with running_fake({"scope": "User.Read Chat.Read"}) as srv:
        env = logged_in(srv.url, tmp_path, M365_MCP_TOOLS="teams-read")
        env["M365_MCP_TOOLS"] = "teams-read,teams-channels"
        status = run_cli("status", env, "--json")
        data = json.loads(status.stdout)
        assert status.returncode == 3
        assert data["missing_scopes"] == [
            "Team.ReadBasic.All",
            "Channel.ReadBasic.All",
            "ChannelMessage.Read.All",
        ]
        responses, _ = rpc_session(env, [call("teams_list_teams", {})])
        assert result_of(responses[1])["isError"] is True
        assert text_of(responses[1]).startswith("not signed in: run ") and " login" in text_of(responses[1])


def test_send_allowed_and_refused(tmp_path: Path) -> None:
    with running_fake() as srv:
        env = logged_in(
            srv.url,
            tmp_path,
            M365_MCP_TOOLS="teams-read,teams-send",
            M365_MCP_SEND_CHATS=CHAT_ID,
            M365_MCP_SEND_PREFIX="[bot] ",
        )
        responses, _ = rpc_session(
            env,
            [
                call("teams_send_message", {"chat_id": CHAT_ID, "text": "hello"}),
                call("teams_send_message", {"chat_id": "19:elsewhere", "text": "hello"}),
            ],
        )
        assert json.loads(text_of(responses[1])) == {"id": "1616991000000", "created": "2026-02-01T11:00:00Z"}
        assert result_of(responses[2])["isError"] is True and "refused" in text_of(responses[2])
        posts = [s for s in srv.fake.seen if s.method == "POST" and s.path.startswith("/chats/")]
        assert len(posts) == 1
        assert json.loads(posts[0].body) == {"body": {"contentType": "text", "content": "[bot] hello"}}


def test_retry_after_429(tmp_path: Path) -> None:
    with running_fake({"throttle": 2}) as srv:
        env = logged_in(srv.url, tmp_path)
        responses, _ = rpc_session(env, [call("teams_read_messages", {"chat_id": CHAT_ID})])
        assert result_of(responses[1])["isError"] is False
        attempts = [s for s in srv.fake.seen if s.path.startswith("/chats/")]
        assert len(attempts) == 3
    with running_fake({"throttle": 9}) as srv:
        env = logged_in(srv.url, tmp_path / "b")
        responses, _ = rpc_session(env, [call("teams_read_messages", {"chat_id": CHAT_ID})])
        assert result_of(responses[1])["isError"] is True
        assert "429" in text_of(responses[1]) and "TooManyRequests" in text_of(responses[1])
        assert len([s for s in srv.fake.seen if s.path.startswith("/chats/")]) == 4  # first try + 3 retries


def test_missing_scope_asks_for_login(tmp_path: Path) -> None:
    with running_fake({"scope": "User.Read Chat.Read"}) as srv:
        env = logged_in(srv.url, tmp_path, M365_MCP_TOOLS="teams-read")
        env["M365_MCP_TOOLS"] = "teams-read,teams-send"
        responses, _ = rpc_session(env, [call("teams_send_message", {"chat_id": "c", "text": "x"})])
        assert result_of(responses[1])["isError"] is True


# ---- in-process: refresh, and that no token leaks --------------------------------------------


def in_process(
    srv: Running, tmp_path: Path, **extra: str
) -> tuple[Callable[[str, dict[str, Json]], ToolOutcome], Path]:
    env = env_for(srv.url, tmp_path, **extra)
    settings = settings_from_env(env)
    store = file_store(tmp_path / "tokens.json")

    def run(name: str, args: dict[str, Json], now: float = 1000.0) -> ToolOutcome:
        return cli.run_tool(settings, store, name, args, lambda: now)

    return run, tmp_path / "tokens.json"


def seed(path: Path, expires_at: float) -> None:
    scope = "Chat.Read ChatMessage.Send User.Read"
    tokens = auth.Tokens(ACCESS, REFRESH, expires_at, scope)
    file_store(path).save(auth.tokens_to_json(tokens))


def test_refresh_happens_ahead_of_expiry(tmp_path: Path) -> None:
    with running_fake() as srv:
        run, path = in_process(srv, tmp_path)
        seed(path, expires_at=1100.0)  # inside the 300 s margin at now=1000
        assert not run("whoami", {}).is_error
        refreshes = [s for s in srv.fake.seen if "grant_type=refresh_token" in s.body]
        assert len(refreshes) == 1
        stored = file_store(path).load()
        assert stored is not None and auth.tokens_from_json(stored) is not None
        seed(path, expires_at=1000.0 + 3600)
        assert not run("whoami", {}).is_error
        assert len([s for s in srv.fake.seen if "grant_type=refresh_token" in s.body]) == 1


def test_failed_refresh_means_not_signed_in(tmp_path: Path) -> None:
    with running_fake({"refresh_fail": 1}) as srv:
        run, path = in_process(srv, tmp_path)
        seed(path, expires_at=0.0)
        out = run("whoami", {})
        assert out.is_error and out.text.startswith("not signed in: run python -m m365_mcp login")


def test_no_token_in_any_result_log_or_error(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    texts: list[str] = []
    with running_fake({"graph_error": 1}) as srv:
        run, path = in_process(
            srv, tmp_path, M365_MCP_TOOLS="teams-read,teams-send", M365_MCP_SEND_CHATS=CHAT_ID
        )
        texts.append(run("whoami", {}).text)  # not signed in
        seed(path, expires_at=1e9)
        cases: list[tuple[str, dict[str, Json]]] = [
            ("whoami", {}),  # Graph error whose message echoes the Authorization header
            ("teams_list_chats", {"top": 0}),
            ("teams_send_message", {"chat_id": "no", "text": "x"}),
            ("teams_send_message", {"chat_id": CHAT_ID, "text": "x"}),
            ("nope", {}),
        ]
        texts += [run(name, args).text for name, args in cases]
    with running_fake({"refresh_fail": 1}) as srv:
        run, path = in_process(srv, tmp_path / "r")
        seed(path, expires_at=0.0)
        texts.append(run("whoami", {}).text)
    with running_fake() as srv:
        run, path = in_process(srv, tmp_path / "ok")
        seed(path, expires_at=1e9)
        texts += [run("whoami", {}).text, run("teams_list_chats", {}).text]
        texts.append(run("teams_read_messages", {"chat_id": CHAT_ID}).text)
        texts.append(cli.whoami_text(settings_from_env(env_for(srv.url, tmp_path)), ACCESS).__repr__())
    texts.append(capsys.readouterr().err)
    # the account commands, in process, with and without --json: every byte they print
    options: list[tuple[bool, dict[str, int | str]]] = [
        (False, {}),
        (True, {"graph_error": 1, "refresh_fail": 1}),
    ]
    for failing, fake_options in options:
        with running_fake(fake_options) as srv:
            settings = settings_from_env(env_for(srv.url, tmp_path))
            store = file_store(tmp_path / "acct.json")
            seed(tmp_path / "acct.json", expires_at=0.0 if failing else 1e9)
            for as_json in (False, True):
                cli.status(settings, store, as_json, lambda: 1000.0)
            cli.login(settings, store, True)
            cli.login(settings, store, False)
            cli.logout(store, True)
            cli.logout(store, False)
            captured = capsys.readouterr()
            texts += [captured.out, captured.err]
    for text in texts:
        for mark in MARKS:
            assert mark not in text, text
    assert any("Graph error: HTTP 500, boom" in t for t in texts)
