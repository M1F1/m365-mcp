# Setting up m365-mcp

Two things are needed: an app registration (done once by IT, or by you in your own tenant), and a
sign-in (done once per person).

## 1. What IT registers

One **public client** app registration in Microsoft Entra ID, with no secret and no certificate:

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
4. Give the person the **Application (client) id**, and the tenant id or domain if needed.

Delegated permissions act as the signed-in person: the server can only see and do what that person
can, and only within the scopes consented to. There is no app-only access.

## 2. Install

Install with aart-cli and fill in the inputs: `client-id` (required), and optionally `tenant`
(default `organizations`), `tools` (default `teams-read`), `send-chats` and `send-prefix`.

Sending is off until `tools` includes `teams-send` **and** `send-chats` lists the chat ids the
server may write to (comma separated). A chat not in that list is refused by the server itself.

## 3. Sign in (once per person)

Run the installed launcher's Python entry point with the `login` command, with the same inputs in
its environment. From a source checkout:

```sh
M365_MCP_CLIENT_ID=<client id> python -m m365_mcp login
```

Open the address it prints, enter the code, and sign in. Then check:

```sh
python -m m365_mcp status    # account and granted scopes, never a token
python -m m365_mcp logout    # delete the stored tokens
```

Until signed in, every tool returns an error asking you to run `login`. The server never starts a
sign-in by itself. If you enable another tool group later, run `login` again to consent to its scopes.

Tokens are kept in the macOS login Keychain (service `m365-mcp`), or on Linux in a mode 0600 file
under `$XDG_STATE_HOME/m365-mcp/` (default `~/.local/state/m365-mcp/`), which is weaker than a keychain.
