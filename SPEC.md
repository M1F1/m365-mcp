# Spec: m365-mcp, a narrow local MCP server for Microsoft Teams (and later mail)

Status: proposed.

## Where the build differs from the text below

Each item has a status: **settled** (the spec left it open and the build chose) or **differs** (the build departs from the text).

- **settled:** extra modules `common.py` (the `Json` type, `Failure`, JSON accessors) and `config.py` (settings from the environment, groups and scopes), and a top-level `server.py`, the entry file that aart-cli's `launch.entrypoint` needs (a package's `__main__.py` cannot be launched as a script).
- **settled:** `M365_MCP_STORE` (`file` or `keychain`; default by platform) and `M365_MCP_LAUNCHER` (the launcher path shown in "not signed in" errors; aart-cli gives the server no path, so unset means `python -m m365_mcp login`). Tests set `M365_MCP_STORE=file`.
- **settled:** the two tokens and the expiry and scope are stored together as one JSON generic-password item, not two.
- **settled:** the stored sign-in must cover the enabled groups' scopes; otherwise tools say "not signed in" and ask for `login` again.
- **differs:** aart-cli refuses an empty default or one with a trailing space, so `send-chats` and `send-prefix` have no manifest default. Unset means the server's own defaults (no chats, `[agent] `). A prefix that does not end in whitespace gets one space appended.
- **differs:** `teams_read_messages` takes one page of at most 50. No tool asks for more than one page, so `@odata.nextLink` is never followed; `next` holds Graph's link as information only.
- **differs:** the stdlib parser for HTML (`html.parser`) must be subclassed, and `HTTPRequestHandler` in the test fake likewise, so those are the only classes beyond dataclasses and `TypedDict`s.
- **settled:** the manifest declares `smoke_test` with `whoami` (read-only). It is red until the person has signed in, which is true to the state.
- **settled:** `urllib` follows HTTP redirects by default; Graph and the login endpoint do not redirect, and no custom handler was added.
- **settled:** the account commands' contract is built as specified, plus: a new pure module `account.py` (exit codes, the `--json` objects); `Failure` has a `kind` (`error`, `refused`, `unfinished`) that tells a refused refresh (a 4xx other than 429 from the login server) and an unfinished sign-in (`expired_token`, `authorization_declined`, `access_denied`, the code timing out) from other failures. Tools still say "not signed in" for any failed refresh; only `status` tells refused (3) from unreachable (1).
- **settled:** `status` exits 1 (unknown) when the store cannot be read; an unreadable stored item counts as nothing stored (3). `login` exits 1 when sign-in worked but the tokens could not be stored. With `--json`, a `login` that fails still prints `{"signed_in": false, "account": null, "scopes": []}`. A configuration error (exit 2, also an unknown flag) prints to stderr only, even with `--json`. `status`'s `detail` is `signed in` when signed in. `expires_at` is the stored access token's expiry (after a refresh, the new one), UTC with `Z`. `missing_scopes` with nothing stored lists all required scopes except `offline_access`. `login --json` lists the scopes Microsoft granted.
- **settled:** the manifest uses aart-cli 0.35's `choices` (on `tools`) and `help.empty_means` (on `send-chats` and `send-prefix`), so installing with aart-cli needs 0.35.0 or newer; 0.34 and older refuse the fields.
- **differs:** aart-cli is one way to install, not a requirement (the text below says "installed with aart-cli"). `aart-cli.yaml` is optional and only aart-cli reads it; nothing in `m365_mcp/` or `server.py` needs it, which a test checks. README and SETUP describe installing by hand first.
- **not done:** the real Keychain code has not been run by the build (its test needs `M365_MCP_KEYCHAIN_TEST=1`), nor a sign-in to a real tenant.

- **differs (by hand, after the build):** a client id is built in after all, as the default: Microsoft Graph Command Line Tools (`14d82eec-204b-4c2f-b7e8-296a70dab67e`), Microsoft's own public client that every tenant has. The user wants to sign in with an existing account and register nothing. An organization's own app id (`client-id`) still overrides it. Whether a tenant asks for admin consent for `Chat.Read`/`ChatMessage.Send` stays the tenant's policy.
- **differs (by hand, after the build):** with no `M365_MCP_LAUNCHER`, the "not signed in" text names the running copy: its interpreter and the `server.py` beside the package, prefixed with the settings a sign-in depends on (`M365_MCP_CLIENT_ID`, `_TENANT`, `_TOOLS`, `_STORE`) when set. aart-cli's `launch.sh` passes no arguments on, so `launch.sh login` would start the server, and `python -m m365_mcp` names no package outside a checkout.
- **settled:** the `teams-channels` group (read-only, separate because `ChannelMessage.Read.All` needs an administrator's consent) is added after the build. It takes one page like `teams_read_messages` (`next` is information only), and sorts a page newest first itself, by `createdDateTime` parsed as a time (any fraction length; an unreadable time sorts last), since Graph promises no order on the channel endpoints and they take no `$orderby`. `teams_read_messages` keeps Graph's order. `teams_list_teams` and `teams_list_channels` send no query parameters, because those endpoints take no paging parameters, so a very long list is whatever Graph returns in one reply.

## Why

**The goal.** An agent works for a person in their normal job. The person steers it from one Teams chat, the control chat. jig runs the work, and jig's `desk` (a later spec) reads the control chat and answers there. For that, an agent needs Teams through MCP:
- the person's own account;
- running on the person's machine;
- easy for an enterprise to approve.

**Why not an existing server:**
- Microsoft's own Teams MCP server (Work IQ, Agent 365) is a hosted preview behind a Copilot licence.
- Community servers are either broad Node packages with many dependencies (`@softeria/ms-365-mcp-server`), or they reuse the browser's Teams tokens, which bypasses the tenant's consent.

**What this is instead.** A small server that an IT department can read in an afternoon:
- Python standard library only, no dependencies;
- stdio MCP;
- Microsoft Graph with delegated permissions, so it acts as the signed-in person, within what the tenant consented to;
- the few tools the work needs.

It is installed with aart-cli (`~/code/aart-cli`), which installs reviewed MCP servers into a harness. jig asks an installer for it (jig's `docs/specs/harness-deps.md`).

## 1. Sign-in

**OAuth 2.0 device code flow** against `https://login.microsoftonline.com/<tenant>/oauth2/v2.0/`:
1. `POST devicecode` with `client_id` and `scope`.
2. Show `verification_uri` and `user_code`.
3. Poll `POST token` with `grant_type=urn:ietf:params:oauth:grant-type:device_code`, honouring `interval`, `authorization_pending` and `slow_down`.
4. Refresh with `grant_type=refresh_token`, ahead of `expires_in`.

**Settings** (environment variables, which aart-cli injects from its inputs):

| variable | meaning | default |
|---|---|---|
| `M365_MCP_CLIENT_ID` | the app registration's client id | required |
| `M365_MCP_TENANT` | tenant id or domain | `organizations` |

- **No client id is built in.** An organization registers one public client app, with no secret, and consents to the scopes in section 3 once. Each person then signs in with their existing account. `README.md` gives IT the exact steps and scope list.
- **For a person's own tenant,** the same steps work, done by that person.

**Scopes** are requested per enabled tool group:
- `offline_access` and `User.Read` always;
- Teams read: `Chat.Read`;
- Teams send: `ChatMessage.Send`;
- Teams channels: `Team.ReadBasic.All`, `Channel.ReadBasic.All` and `ChannelMessage.Read.All`. Only `ChannelMessage.Read.All` needs an administrator's consent in a tenant; the other two do not. That is why channels are a group of their own: people who only use chats are never asked for it. A stored sign-in that lacks a scope of an enabled group means "sign in again", as for any group;
- the mail group, later: `Mail.ReadWrite` for drafts only. Never `Mail.Send`: the person sends a draft themselves.

**Commands** (`python -m m365_mcp <command>`):
- `login` runs the flow on the terminal;
- `logout` deletes the stored tokens;
- `status` prints the signed-in account (`displayName`, `userPrincipalName`) and the granted scopes, never a token.

**The account commands as a contract** (for installers such as aart-cli, which run them in setup, health checks and uninstall without touching a token):

| command | exit 0 | exit 3 | exit 2 | exit 1 |
|---|---|---|---|---|
| `status` | signed in, and the stored sign-in covers the enabled groups' scopes | not signed in: nothing stored, scopes missing, or the refresh was refused | configuration error | anything else (network, Graph error): the state is unknown |
| `login` | signed in | the person did not finish (`expired_token`, `authorization_declined`) | configuration error | anything else |
| `logout` | the stored sign-in is gone (also when there was none) | | configuration error | the store could not be changed |

- `--json` on each prints one JSON object on stdout and nothing else there (the device code prompt of `login` goes to stderr then):
  - `status`: `{"signed_in": bool, "state": "signed_in"|"not_signed_in"|"unknown", "account": {"displayName", "userPrincipalName"} | null, "tenant", "client_id", "scopes": [...], "missing_scopes": [...], "expires_at": ISO time | null, "login": "<the command that signs this copy in>", "detail": str}`. `account` comes from `GET /me` and is `null` when not signed in or unknown.
  - `login`: `{"signed_in": bool, "account": … | null, "scopes": [...]}`.
  - `logout`: `{"signed_out": true, "had_sign_in": bool}`.
- `login` names the copy and settings like the "not signed in" text does (`default_launcher`).
- No output of any command ever holds a token; the token test covers the `--json` outputs too.
- The plain (non-JSON) output stays as it is, with the exit codes above.

**Uninstalling does not sign out** (true before aart-cli 0.34; since 0.34 the manifest's `account` block lets aart-cli run `logout` at uninstall, see README). An installer that removes the server (aart-cli `consume uninstall`) does not know the Keychain item. README and SETUP say so and give the command: run `logout` with the installed copy before uninstalling, or delete the Keychain item `m365-mcp` / `<tenant>/<client id>` afterwards.

**Tokens:**
- **macOS:** the refresh token and access token are stored in the login Keychain, through the Security framework (`ctypes`: `SecItemAdd`, `SecItemUpdate`, `SecItemCopyMatching`, `SecItemDelete`), as a generic password with service `m365-mcp` and account `<tenant>/<client id>`. A token is never put on a command line, in a log or in a tool result.
- **Linux:** a file with mode 0600 under `$XDG_STATE_HOME/m365-mcp/` (default `~/.local/state/m365-mcp/`). The README says this is weaker than a keychain.
- **Not signed in, or the refresh failed:** every tool returns an MCP error result, `not signed in: run python -m m365_mcp login` with the launcher's path where known. It never starts a device flow by itself.

## 2. The MCP server

- **Protocol:** MCP over stdio, JSON-RPC 2.0, one message per line. It handles `initialize` (protocol `2025-06-18`, `capabilities: {tools: {}}`), `notifications/initialized`, `tools/list`, `tools/call` and `ping`.
  - Unknown methods get `-32601`. A tool's failure is a result with `isError: true`, not a protocol error.
  - Nothing but protocol messages goes to stdout. Logs go to stderr, without message texts or tokens.
- **Tool groups.** `M365_MCP_TOOLS` is a comma list of groups, default `teams-read`. Only tools of enabled groups are listed and callable, and only their scopes are requested.

**`teams-read`** (read-only):
- `whoami`: `{id, displayName, userPrincipalName}` from `GET /me`.
- `teams_list_chats {top?: 1..50 = 20}`: `{chats: [{id, topic, chatType, lastUpdated, members: [displayName]}]}`.
  - From `GET /me/chats?$expand=members&$orderby=lastMessagePreview/createdDateTime desc&$top=…`.
  - Members are names only.
- `teams_read_messages {chat_id, since?: ISO time, top?: 1..50 = 20}`: `{messages: [{id, from: {id, displayName}, created, text, reply_to?}], next?: string}`.
  - From `GET /chats/{id}/messages`, newest first, filtered to `lastModifiedDateTime gt since` when given.
  - `text` is the body as plain text: HTML is turned into text with the standard library's `html.parser`, and `<at>` mentions are kept as `@Name`.
  - System messages (`messageType` other than `message`) are left out.

**`teams-send`** (writes):
- `teams_send_message {chat_id, text}`: `{id, created}`, from `POST /chats/{id}/messages` with `{body: {contentType: "text", content: <prefix><text>}}`.
  - **The allowlist:** a chat not in `M365_MCP_SEND_CHATS` (a comma list of chat ids) is refused, with `isError` and the reason. An empty list means no chat at all. This guards in the server itself, below any client's own rules.
  - **The prefix:** `M365_MCP_SEND_PREFIX`, default `[agent] `, so people can see what an agent wrote.

**`teams-channels`** (read-only; needs an administrator's consent for `ChannelMessage.Read.All`):
- `teams_list_teams {}`: `{teams: [{id, displayName, description}]}` from `GET /me/joinedTeams` (no query parameters).
- `teams_list_channels {team_id}`: `{channels: [{id, displayName, description, membershipType}]}` from `GET /teams/{team_id}/channels` (no query parameters). `team_id` comes from `teams_list_teams`.
- `teams_read_channel {team_id, channel_id, top?: 1..50 = 20}`: `{messages: [...], next?: string}` from `GET /teams/{team_id}/channels/{channel_id}/messages?$top=…`. `channel_id` comes from `teams_list_channels`.
  - These are the channel's root messages (thread starts). The message shape is that of `teams_read_messages` (plain text, `<at>` kept as `@Name`, system messages left out), plus `subject` when the message has a non-empty one.
  - The page is sorted newest first by `createdDateTime` in the shaping. No `$orderby` or `$filter` is sent.
- `teams_read_replies {team_id, channel_id, message_id, top?: 1..50 = 20}`: the same result from `GET /teams/{team_id}/channels/{channel_id}/messages/{message_id}/replies?$top=…`, newest first. `message_id` comes from `teams_read_channel`.
- The agent reads what the signed-in person can read in their teams' channels.

**The `mail-drafts` group** is out of scope here and named only so that the group mechanism has a second member in the README.

**Graph:**
- Base `https://graph.microsoft.com/v1.0`, `urllib.request`, JSON. `M365_MCP_GRAPH_URL` and `M365_MCP_LOGIN_URL` override the bases for tests only.
- A `429` or `503` is retried after `Retry-After`, at most three times. `@odata.nextLink` is followed only when the tool asks for more than one page.
- A Graph error becomes the tool's error text: the HTTP status and Graph's `error.code`, never the request's token.

## 3. Installing it with aart-cli

`aart-cli.yaml` (schema `aart-cli.dev/mcp/v1`) at the repository root, following aart-cli's `docs/examples/author-source/example-mcp/aart-cli.yaml` and `docs/authoring/authoring-an-artifact-v1.md`:
- `kind: mcp`, `transport: stdio`, `runtime: python >=3.10`, `launch: python` with the package's entry point. The `requirements.txt` is empty.
- **Inputs, all `kind: config`, injected as the variables above:**
  - `client-id`, required;
  - `tenant`, default `organizations`;
  - `tools`, default `teams-read`;
  - `send-chats`, default empty;
  - `send-prefix`, default `[agent] `.
  - There are no secret inputs, since sign-in holds its own tokens.
- **`compatibility`:** harnesses `claude`, `opencode`; platforms `darwin`, `linux`.
- **`SETUP.md`:** the one manual step, `python -m m365_mcp login` with the installed launcher. It also says what IT registers, and which scopes each group needs.

## 4. Code

- **The package `m365_mcp/`.** Pure functions are separate from the edges, which are marked `# Edge:`.
  - `protocol.py`: JSON-RPC parsing and dispatch, pure. A request and the server's state give a response.
  - `tools.py`: tool definitions, argument checks, and Graph JSON shaped into results, all pure.
  - `text.py`: HTML to text, pure.
  - `auth.py`: the device flow's request bodies and response handling (pure), and the HTTP calls (edge).
  - `graph.py`: the HTTP client (edge).
  - `store.py`: the Keychain and file stores (edge).
  - `__main__.py`: the CLI and the stdio loop (edge).
- **Style:** functional, no classes beyond frozen dataclasses and `TypedDict`s. `mypy --strict` and ruff pass. Everything is in English.

## Tests

- **Unit (pytest, no network):**
  - the protocol's dispatch;
  - each tool's argument checks and shaping, on Graph JSON copied from Microsoft's documentation;
  - the send allowlist and prefix;
  - HTML to text;
  - the device flow's state handling (`authorization_pending`, `slow_down`, `expired_token`, success);
  - the refresh timing;
  - that no result, log line or error text ever contains a token, checked by a test that feeds marked tokens through every path.
- **Integration:**
  - a fake Graph and login server on `127.0.0.1`, using the standard library's `http.server`, started by the test;
  - the real server is started over stdio as a subprocess, with `M365_MCP_GRAPH_URL` and `M365_MCP_LOGIN_URL` pointing at the fake;
  - checked: `login` against the fake device flow (with a file store in a temp `XDG_STATE_HOME`), `tools/list` per group, reading and sending, a refused send, and a 429 retry.
- **No test touches the real Keychain.** The Keychain store has a test that runs only with `M365_MCP_KEYCHAIN_TEST=1`.
- **Not done in the build:** a sign-in to a real tenant. It is checked by hand.

## Out of scope

- Mail drafts, calendar and files: later groups.
- Change notifications (webhooks): the reader polls, so no public endpoint is needed.
- App-only (client credentials) access: the server always acts as the signed-in person.
