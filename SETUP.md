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

The simplest way: ask your agent to call any m365 tool (or `whoami`). Until you are signed in it
answers with the exact command for the copy that is installed, for example:

```text
not signed in: run /…/m365-mcp/runtime/.venv/bin/python /…/m365-mcp/payload/server.py login
```

Run that line in a terminal. It names that copy's own Python and entry file (aart-cli's launcher
passes no arguments on), and the settings that change the sign-in (`client-id`, `tenant`, `tools`)
when they are not the defaults. From a source checkout the same works:

```sh
python -m m365_mcp login
```

The stored sign-in is per tenant and client id, not per copy: signing in from a checkout serves an
installed copy with the same settings too. macOS may ask once whether that copy's Python may read the
Keychain item; allow it.

Open the address it prints, enter the code, and sign in. Then check:

```sh
python -m m365_mcp status    # account and granted scopes, never a token
python -m m365_mcp logout    # delete the stored tokens
```

Until signed in, every tool returns an error asking you to run `login`. The server never starts a
sign-in by itself. If you enable another tool group later, run `login` again to consent to its scopes.

Each command also takes `--json` for scripts. Exit codes: `status` 0 signed in, 3 not signed in,
1 unknown; `login` 0 signed in, 3 not finished; `logout` 0 done; 2 is a configuration error for all.

## 4. Before you uninstall

**Uninstalling does not sign out.** aart-cli removes the server but does not know the Keychain item,
so the sign-in stays behind. Before uninstalling, run `logout` with the installed copy (the command
of section 3, with `logout` in place of `login`):

```sh
/…/m365-mcp/runtime/.venv/bin/python /…/m365-mcp/payload/server.py logout
```

Or, afterwards, delete the Keychain item with service `m365-mcp` and account `<tenant>/<client id>`
in Keychain Access; on Linux, delete the file under `$XDG_STATE_HOME/m365-mcp/`.

Tokens are kept in the macOS login Keychain (service `m365-mcp`), or on Linux in a mode 0600 file
under `$XDG_STATE_HOME/m365-mcp/` (default `~/.local/state/m365-mcp/`), which is weaker than a keychain.
