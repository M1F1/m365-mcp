# m365-mcp

A small MCP server for Microsoft Teams through Microsoft Graph, acting as the signed-in person, for
agents that work on a person's machine. Python standard library only, no dependencies, stdio MCP.
Design: [SPEC.md](SPEC.md). Rules for changing it: [AGENTS.md](AGENTS.md).

## Tools

| group (`M365_MCP_TOOLS`) | tools |
|---|---|
| `teams-read` (default) | `whoami`, `teams_list_chats`, `teams_read_messages` |
| `teams-send` | `teams_send_message`: only to chats in `M365_MCP_SEND_CHATS`, text prefixed with `M365_MCP_SEND_PREFIX` (default `[agent] `) |
| `teams-channels` | `teams_list_teams`, `teams_list_channels`, `teams_read_channel`, `teams_read_replies`: read-only; needs an administrator's consent, see [Teams channels](#teams-channels) |
| `mail-drafts` | later; named here so the group mechanism has a second member |

Only tools of enabled groups are listed or callable, and only their scopes are requested.

## For IT: what to approve

- **Nothing to register by default.** Optionally, one public client app registration of your own
  (no secret), with *Allow public client flows* on, and **delegated** Microsoft Graph permissions: `offline_access`, `User.Read`, plus `Chat.Read` for
  `teams-read`, `ChatMessage.Send` for `teams-send`, and `Team.ReadBasic.All`, `Channel.ReadBasic.All` and
  `ChannelMessage.Read.All` for `teams-channels` (only the last needs admin consent). Steps are in [SETUP.md](SETUP.md).
- **Delegated only:** the server acts as the signed-in person; no app-only access, no `Mail.Send`.
- **What it talks to:** `https://login.microsoftonline.com` (sign-in) and `https://graph.microsoft.com`
  (Graph). Nothing else. No telemetry, no listening port, no webhooks.
- **Sign-in:** OAuth 2.0 device code flow. By default the client is **Microsoft Graph Command Line
  Tools** (`14d82eec-204b-4c2f-b7e8-296a70dab67e`), Microsoft's own public client for Graph from a terminal, which every tenant
  already has. So a person signs in with an existing account, and the consent screen names that client.
  An organization that wants its own name on the consent screen, or its own policies on the app,
  registers one public client app and sets `client-id` (steps in [SETUP.md](SETUP.md)).
- **Tokens:** macOS login Keychain (Security framework); on Linux a file with mode 0600 under
  `$XDG_STATE_HOME/m365-mcp/`, which is weaker than a keychain. Tokens never appear in tool results,
  logs, error texts or command lines.
- **Auditing:** a few hundred lines in `m365_mcp/`, standard library only. `requirements.txt` is empty.
  Revoke access any time by removing the user's consent or the app registration.

## Install

There are two ways. aart-cli is one way to install m365-mcp, not a requirement.

### By hand, any MCP client

Clone the repository. It needs Python 3.10 or newer and nothing else (check `python3 --version`).
Register a stdio server with the command `python3 /path/to/m365-mcp/server.py` (or
`python3 -m m365_mcp`, run from the checkout) and the `M365_MCP_*` [settings](#settings) as
environment variables.

Claude Code:

```sh
claude mcp add m365-mcp -s user -e M365_MCP_TOOLS=teams-read -- python3 /path/to/m365-mcp/server.py
```

OpenCode, in `opencode.json`:

```json
{
  "$schema": "https://opencode.ai/config.json",
  "mcp": {
    "m365-mcp": {
      "type": "local",
      "command": ["python3", "/path/to/m365-mcp/server.py"],
      "environment": { "M365_MCP_TOOLS": "teams-read" }
    }
  }
}
```

Then sign in with the same settings:

```sh
M365_MCP_TOOLS=teams-read python3 /path/to/m365-mcp/server.py login
```

To uninstall, run `logout` with the same settings and remove the entry (`claude mcp remove m365-mcp`,
or delete it from `opencode.json`).

### With aart-cli 0.35.0 or newer

`aart-cli.yaml` is an optional file that only aart-cli reads (harnesses `claude` and `opencode`,
platforms `darwin` and `linux`). aart-cli 0.34 and older refuse its `choices` and `empty_means` fields
(`config input contains unknown field 'choices'`). With 0.35, `tools` is chosen from a list, and every
value can be set later, in the TUI's User Variables screen or with:

```sh
aart-cli consume inputs set lab/mcp/m365-mcp send-chats=<chat id>,<chat id>
```

Inputs and signing in through aart-cli are in [SETUP.md](SETUP.md).

## Teams channels

The `teams-channels` group reads the teams the person has joined, their channels, a channel's thread
starts and a thread's replies. It is read-only and a group of its own, because `ChannelMessage.Read.All`
needs an administrator's consent in a tenant: people who only use chats are never asked for it.

By hand first:

- **Enable it:** add `teams-channels` to `M365_MCP_TOOLS` (for example `teams-read,teams-channels`) in
  the server's registration, then sign in again with the same setting
  (`M365_MCP_TOOLS=teams-read,teams-channels python3 /path/to/m365-mcp/server.py login`). Until you do,
  the tools answer `not signed in` with that command.
- **"Need admin approval" at sign-in:** the tenant has not consented. Ask IT for admin consent to the
  delegated `Team.ReadBasic.All`, `Channel.ReadBasic.All` and `ChannelMessage.Read.All` for the app in
  use: Microsoft Graph Command Line Tools (`14d82eec-204b-4c2f-b7e8-296a70dab67e`) by default, or the
  organization's own registration set as `M365_MCP_CLIENT_ID`.
- **What the agent gets:** what the signed-in person can read in their teams' channels.

With aart-cli, tick "Read Teams channels (needs IT consent)" in the `tools` input, then sign in again
(`aart-cli consume setup`). The consent is the same.

## Account commands

`python -m m365_mcp login | logout | status`, each with `--json` (one JSON object on stdout; the
device code prompt of `login` then goes to stderr). Exit codes, for installers and health checks:

| command | 0 | 3 | 2 | 1 |
|---|---|---|---|---|
| `status` | signed in, scopes cover the enabled groups | not signed in (nothing stored, scopes missing, refresh refused) | configuration error | state unknown (network, Graph error) |
| `login` | signed in | not finished (code expired or declined) | configuration error | anything else |
| `logout` | signed out (also when there was no sign-in) | | configuration error | the store could not be changed |

No output of any command holds a token.

**Uninstalling with aart-cli signs out.** aart-cli runs `logout` before it removes the last installation of
m365-mcp, and keeps the sign-in while another installation stays. Installed by hand, run
`logout` yourself, or delete the Keychain item `m365-mcp` / `<tenant>/<client id>` (on Linux, the
file under `$XDG_STATE_HOME/m365-mcp/`).

## Settings

| variable | meaning | default |
|---|---|---|
| `M365_MCP_CLIENT_ID` | the app's client id | Microsoft Graph Command Line Tools (`14d82eec-204b-4c2f-b7e8-296a70dab67e`) |
| `M365_MCP_TENANT` | tenant id or domain | `organizations` |
| `M365_MCP_TOOLS` | comma list of tool groups | `teams-read` |
| `M365_MCP_SEND_CHATS` | comma list of chat ids that may be sent to | empty (none) |
| `M365_MCP_SEND_PREFIX` | prefix of sent messages | `[agent] ` |
| `M365_MCP_STORE` | `keychain` or `file` | `keychain` on macOS, else `file` |
| `M365_MCP_LAUNCHER` | launcher path shown in "not signed in" errors | none |
| `M365_MCP_GRAPH_URL`, `M365_MCP_LOGIN_URL` | endpoint overrides, for tests only | Microsoft's |

## Develop

```sh
ruff check . && ruff format --check . && mypy && pytest
```

Tests use a fake Graph and login server on `127.0.0.1` and never touch the network beyond it or the
real Keychain. `M365_MCP_KEYCHAIN_TEST=1 pytest tests/test_store.py` also runs the real Keychain test
(macOS; it adds and removes one item in your login Keychain). A sign-in to a real tenant is checked by hand.
