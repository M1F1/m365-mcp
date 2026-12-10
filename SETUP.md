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
   | `mail-drafts` (later, not built) | `Mail.ReadWrite`; never `Mail.Send` |

   Grant admin consent if your organization's policy requires it for these scopes.
4. Give the person the **Application (client) id** (the `client-id` input), and the tenant id or domain if needed.

Delegated permissions act as the signed-in person: the server can only see and do what that person
can, and only within the scopes consented to. There is no app-only access.

## 2. Install

Install with aart-cli. All inputs are optional: `client-id` (default Microsoft Graph Command Line Tools), `tenant`
(default `organizations`), `tools` (default `teams-read`), `send-chats` and `send-prefix`.

Sending is off until `tools` includes `teams-send` **and** `send-chats` lists the chat ids the
server may write to (comma separated). A chat not in that list is refused by the server itself.

## 3. Sign in (once per person)

aart-cli 0.34 runs the server's own `login` for you, in a terminal:

```sh
aart-cli consume setup <alias>/mcp/m365-mcp --profile <claude|opencode> --scope <project|user> --yes
```

It prints an address and a code: open the address, enter the code, sign in. Until then
`aart-cli consume mcp test` reports the installation as `NOT CONFIGURED: not signed in` and names
that exact command, and `aart-cli doctor` and `consume status` show the sign-in state. aart-cli reads
only the commands' exit codes; it never sees a token.

The stored sign-in is per tenant and client id, not per copy: installations with the same settings
(say, one for claude and one for opencode) share it, and aart-cli says so when you install the second.
macOS may ask once whether that copy's Python may read the Keychain item; allow it.

Without aart-cli, or to check by hand, the server has the same commands. Any m365 tool, until you
are signed in, answers with the exact line for the installed copy, for example:

```text
not signed in: run /…/m365-mcp/runtime/.venv/bin/python /…/m365-mcp/payload/server.py login
```

From a source checkout:

```sh
python -m m365_mcp login
python -m m365_mcp status    # account and granted scopes, never a token
python -m m365_mcp logout    # delete the stored tokens
```

The server never starts a sign-in by itself. If you enable another tool group later, sign in again
to consent to its scopes.

Each command also takes `--json` for scripts. Exit codes: `status` 0 signed in, 3 not signed in,
1 unknown; `login` 0 signed in, 3 not finished; `logout` 0 done; 2 is a configuration error for all.
These are the codes aart-cli reads.

## 4. Uninstalling

`aart-cli consume uninstall` signs out first (the review says "Signed out before removal"), unless
another installation of m365-mcp stays: then the sign-in is kept for it, and the review says so.
If that sign-out fails, aart-cli says so and gives the command; run it, or delete the Keychain item
with service `m365-mcp` and account `<tenant>/<client id>`.
