# Brief: test aart-cli's artifact-managed sign-in with m365-mcp on an enterprise laptop

You are an agent on a company laptop, with the person who owns it at hand. Check that the new
aart-cli branch drives m365-mcp's Microsoft 365 sign-in end to end against the real company tenant,
and report what happened. This is a test: change nothing outside the temporary folders below.

## What is being tested

- aart-cli PR https://github.com/M1F1/aart-cli/pull/154, branch `feat/artifact-managed-account`
  (it still reports version 0.33.0). An MCP artifact may declare an `account` block naming its own
  `status` / `login` / `logout` commands; aart-cli reads only their exit codes (0 signed in, 3 not
  signed in, 2 configuration error, else unknown) and never sees the token.
- m365-mcp, branch `aart-account` of https://github.com/M1F1/m365-mcp: the manifest with the
  `account` block. (`main` has no block, because aart-cli 0.33 refuses the field.)

## Rules

- Never print, copy, log or report a token, a refresh token, or the contents of the token store.
  Report states and exit codes, not account names or e-mail addresses.
- Use only the `teams-read` tool group (the default). Do not enable `teams-send` and send nothing.
- Use a temporary `AART_CLI_HOME` and a temporary project. Do not touch the person's real
  aart-cli state, harness configs or existing installs; do not push, open issues or PRs.
- The device-code sign-in is done by the person: show them the code and URL, wait for them.
- If something needs an admin (consent, policy), stop there and report it; do not look for ways
  around the company's policy.

## Before you start

- macOS or Linux only (m365-mcp declares `darwin` and `linux`). On Windows, stop and report that.
- Python 3.10 or newer, git, network access to github.com, login.microsoftonline.com and
  graph.microsoft.com. Note any proxy or TLS interception you have to configure.

## Steps

Work in one shell so the variables stay set.

```sh
export T=$(mktemp -d) && cd "$T"
export AART_CLI_HOME="$T/aart-home"

# 1. aart-cli from the branch, in its own venv
git clone --branch feat/artifact-managed-account https://github.com/M1F1/aart-cli.git aart-src
python3 -m venv aart-venv && aart-venv/bin/pip install -q ./aart-src
aart() { "$T/aart-venv/bin/aart-cli" "$@"; }
aart --version                       # 0.33.0 (the branch keeps the number)

# 2. check the manifest is accepted (proves you run the branch, not 0.33)
git clone --branch aart-account https://github.com/M1F1/m365-mcp.git m365-src
aart author check --source m365-src  # expect: ok  aart-cli.yaml -> mcp/m365-mcp

# 3. a local lab Registry with m365-mcp 1.0.0 from the aart-account branch
mkdir registry && cd registry && git init -q -b main && git commit -q --allow-empty -m init
aart maintain registry init --source . --source-id lab --display-name Lab --yes
aart maintain upstream adopt --source . --url https://github.com/M1F1/m365-mcp.git \
  --ref aart-account --artifact mcp/m365-mcp@1.0.0 --yes
aart maintain registry publish --source . --yes
cd "$T"
aart consume registry add --alias lab --kind local --location "$T/registry" --ref main --default
aart consume list                    # expect lab/mcp/m365-mcp@1.0.0

# 4. install for both harnesses, project scope
mkdir proj && cd proj && git init -q
aart consume install lab/mcp/m365-mcp --profile claude,opencode --project "$T/proj" --scope project --yes
```

Now check each row and record the actual output next to the expected one.

| # | command (from `$T/proj`) | expected |
|---|---|---|
| A | `aart consume mcp test lab/mcp/m365-mcp@1.0.0 --harness claude,opencode --project "$T/proj" --scope project` | for each harness: `NOT CONFIGURED installation-configuration: not signed in …` naming `aart-cli consume setup … --yes`; `NOT RUN mcp-startup-and-protocol` |
| B | `aart consume setup lab/mcp/m365-mcp --profile claude --scope project --project "$T/proj" --yes </dev/null` | login not run: "no terminal", names the command |
| C | the same without `</dev/null`, in a real terminal | the server prints a device code and URL; the person signs in in a browser; setup ends PASS |
| D | rerun A | both harnesses: PASS on both stages |
| E | `aart consume status --profile claude --project "$T/proj" --scope project` and `aart doctor` | a "Sign-in" section: `signed in` for claude and opencode |
| F | `grep -rIl -E 'eyJ[A-Za-z0-9_-]{20,}' "$AART_CLI_HOME" "$T/proj"` | no output (no token in aart state or the project) |
| G | `aart consume uninstall lab/mcp/m365-mcp --profile claude --project "$T/proj" --scope project` | review only: "Sign-in kept … opencode … stays installed" |
| H | G with `--yes` | succeeds; then A for opencode still PASS |
| I | `aart consume uninstall lab/mcp/m365-mcp --profile opencode --project "$T/proj" --scope project` | review lists "Signed out before removal, by the artifact's own logout" |
| J | I with `--yes` | succeeds and prints `Signed out: …` |
| K | reinstall (step 4), then A | NOT CONFIGURED again: the sign-in really was removed |

Optional, if the person agrees: after D, start the harness in `$T/proj` (Claude Code or OpenCode)
and ask it to call the m365 `whoami` and `teams_list_chats` tools. Report only whether they worked
and how many chats came back, not their content.

At the end, uninstall both profiles again with `--yes` (as in H and J), so no sign-in stays in the
Keychain, and delete `$T` (`chmod -R u+w "$T" && rm -rf "$T"`; aart payload files are read-only).

## Enterprise things to watch for and report

- C fails with an `AADSTS` error: give the code (e.g. `AADSTS65001` = admin consent needed,
  `AADSTS53003` = blocked by Conditional Access). Do not retry with another client id unless the
  person says IT gave one; then set it with `aart consume inputs set` (input `client-id`, for each installation) and say so.
- Keychain prompts (macOS): did one appear, for which program, and what did the person answer.
- Proxy / TLS errors in install (pip), adopt (git) or the device flow.
- Anything that took the person more than one step or was unclear in aart's own messages.

## Report

1. Environment: OS and version, Python version, the aart-cli commit (`git -C aart-src rev-parse HEAD`),
   the m365-mcp commit (`git -C m365-src rev-parse HEAD`), proxy yes/no.
2. The table A–K with "as expected" or the actual output (redact names, chat ids, tokens).
3. Every deviation, with the exact command, its exit code and the relevant output lines.
4. The enterprise findings above.
5. Your judgement: would this work for a normal employee on this laptop, and what blocks it.
