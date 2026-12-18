# Setting up m365-mcp

One thing is needed: a sign-in with your existing account, done once per person (section 3).

By default the server signs in as **Microsoft Graph Command Line Tools** (`14d82eec-204b-4c2f-b7e8-296a70dab67e`),
Microsoft's own public client for Graph from a terminal, so nothing has to be registered. If your
organization requires admin consent for the scopes below, the sign-in page says *Need admin approval*
and lets you ask for it: that is the organization's decision.

## 1. Optional: your organization's own app

An organization that wants its own app on the consent screen registers one **public client** app in Microsoft Entra ID, with no secret and no certificate:

1. Entra admin centre > App registrations > New registration. Supported account types: this
   organizational directory only. No redirect URI.
2. Authentication > Advanced settings > **Allow public client flows: Yes** (this enables the device
   code flow).
3. API permissions > Microsoft Graph > **Delegated permissions**, per tool group:

   | group | scopes |
   |---|---|
   | always | `offline_access`, `User.Read` |
   | `teams-read` | `Chat.Read` |
   | `teams-send` | `ChatMessage.Send` |
   | `teams-channels` | `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `ChannelMessage.Read.All` (the last needs admin consent) |
   | `mail-drafts` (later, not built) | `Mail.ReadWrite`; never `Mail.Send` |

   Grant admin consent if your organization's policy requires it for these scopes.
4. Give the person the **Application (client) id** (the `client-id` input), and the tenant id or domain if needed.

Delegated permissions act as the signed-in person: the server can only see and do what that person
can, and only within the scopes consented to. There is no app-only access.

## 2. Install

There are two ways. aart-cli is one way to install m365-mcp, not a requirement.

### By hand, any MCP client

Clone the repository. It needs Python 3.10 or newer and nothing else (check `python3 --version`).
Register a stdio server with the command `python3 /path/to/m365-mcp/server.py` (or
`python3 -m m365_mcp`, run from the checkout) and the `M365_MCP_*` settings as environment variables
(all optional; the table is in [README.md](README.md#settings)).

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

Then sign in with the same settings (section 3):

```sh
M365_MCP_TOOLS=teams-read python3 /path/to/m365-mcp/server.py login
```

To uninstall, run `logout` with the same settings and remove the entry (section 4).

### With aart-cli 0.35.0 or newer

aart-cli reads the optional `aart-cli.yaml`. aart-cli 0.34 and older refuse its `choices` and
`empty_means` fields (`config input contains unknown field 'choices'`). All inputs are optional:
`client-id` (default Microsoft Graph Command Line Tools), `tenant` (default `organizations`), `tools`
(default `teams-read`; also `teams-send`, `teams-channels`), `send-chats` and `send-prefix`. With 0.35, `tools` is chosen from a list, and
every value can be set later, in the TUI's User Variables screen or with:

```sh
aart-cli consume inputs set lab/mcp/m365-mcp send-chats=<chat id>,<chat id>
```

### Sending

Sending is off until `tools` (`M365_MCP_TOOLS`) includes `teams-send` **and** `send-chats`
(`M365_MCP_SEND_CHATS`) lists the chat ids the server may write to (comma separated). A chat not in
that list is refused by the server itself.

### Teams channels

The `teams-channels` group reads the person's teams, channels, thread starts and replies (read-only).
It is separate because `ChannelMessage.Read.All` needs an administrator's consent.

By hand first:

1. Add `teams-channels` to `M365_MCP_TOOLS` (for example `teams-read,teams-channels`) in the server's
   registration, then sign in again with the same setting (section 3).
2. If the browser says *Need admin approval* at sign-in, the tenant has not consented. Ask IT for admin
   consent to the delegated `Team.ReadBasic.All`, `Channel.ReadBasic.All` and `ChannelMessage.Read.All`
   for the app in use: Microsoft Graph Command Line Tools (`14d82eec-204b-4c2f-b7e8-296a70dab67e`) by
   default, or the organization's own registration set as `M365_MCP_CLIENT_ID`.
3. The agent then reads what the signed-in person can read in their teams' channels.

With aart-cli, tick "Read Teams channels (needs IT consent)" in the `tools` input and sign in again
(`aart-cli consume setup`); the consent is the same.

## 3. Sign in (once per person)

By hand, run the server's own commands from the checkout, with the same `M365_MCP_CLIENT_ID`,
`_TENANT` and `_TOOLS` settings the server is registered with:

```sh
python3 -m m365_mcp login
python3 -m m365_mcp status    # account and granted scopes, never a token
python3 -m m365_mcp logout    # delete the stored tokens
```

`login` prints an address and a code: open the address, enter the code, sign in. Until you are signed
in, any m365 tool answers with the exact line for the installed copy, for example:

```text
not signed in: run M365_MCP_TOOLS=teams-read /usr/local/bin/python3 /path/to/m365-mcp/server.py login
```

The stored sign-in is per tenant and client id, not per copy: installations with the same settings
(say, one for claude and one for opencode) share it. macOS may ask once whether that copy's Python
may read the Keychain item; allow it.

**With aart-cli,** it runs the same `login` for you, in a terminal:

```sh
aart-cli consume setup <alias>/mcp/m365-mcp --profile <claude|opencode> --scope <project|user> --yes
```

Until you have signed in, `aart-cli consume mcp test` reports the installation as
`NOT CONFIGURED: not signed in` and names that exact command, and `aart-cli doctor` and
`consume status` show the sign-in state. aart-cli reads only the commands' exit codes; it never sees
a token. It also says so when you install a second copy that shares the sign-in.

The server never starts a sign-in by itself. If you enable another tool group later, sign in again
to consent to its scopes.

Each command also takes `--json` for scripts. Exit codes: `status` 0 signed in, 3 not signed in,
1 unknown; `login` 0 signed in, 3 not finished; `logout` 0 done; 2 is a configuration error for all.
An installer can read these codes (aart-cli does).

## 4. Uninstalling

**By hand:** run `logout` (section 3), then remove the server entry from your MCP client
(`claude mcp remove m365-mcp`, or delete it from `opencode.json`).

**With aart-cli:** `aart-cli consume uninstall` signs out first (the review says "Signed out before removal"), unless
another installation of m365-mcp stays: then the sign-in is kept for it, and the review says so.
If that sign-out fails, aart-cli says so and gives the command; run it, or delete the Keychain item
with service `m365-mcp` and account `<tenant>/<client id>`.
