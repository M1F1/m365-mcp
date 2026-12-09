# Brief for aart-cli: an MCP that signs in by itself (artifact-managed credential)

For the agent who implements this in `M1F1/aart-cli`. Follow that repository's `AGENTS.md`: the
Product Specification is the authority, and choices go to `docs/refactor/DECISIONS.md`, slices,
`NEXT.md` and `BACKLOG.md`. This brief is a request from a consumer, not a specification. Where it
conflicts with the Product Specification, the Product Specification wins; record the difference.

## The case

[m365-mcp](https://github.com/M1F1/m365-mcp) is a local stdio MCP server for Microsoft Teams through
Microsoft Graph. It is the first artifact with an OAuth sign-in that aart-cli installs.
- **The sign-in is the server's own.** OAuth 2.0 device code: the person runs `login`, opens
  `microsoft.com/devicelogin`, enters a code and signs in with their existing account.
- **Where the tokens live.** The server keeps the refresh token in the macOS login Keychain
  (generic password, service `m365-mcp`, account `<tenant>/<client id>`), or in a 0600 file on Linux.
- **The server refreshes the tokens itself and writes them back.** A token never leaves the server:
  not in a result, a log, an error text or a command line.
- **Its manifest** (`aart-cli.yaml`) has only `kind: config` inputs (`client-id`, `tenant`, `tools`,
  `send-chats`, `send-prefix`) and no secrets.

**Why `kind: secret` does not fit:**
- The token is not a value the person types at install.
- It changes on every refresh.
- It is one sign-in per tenant and client, not one per installation.
- It must never be in the server's environment.

So aart-cli must not hold it. What aart-cli lacks is the **life cycle** around it.

## What goes wrong today (aart-cli 0.33.0)

1. **`consume mcp test` says FAIL when the person has not signed in yet.** The smoke call `whoami`
   returns `isError: true` with `not signed in: run … login`, and `mcp_smoke.py` turns every
   `isError` into `FAIL` ("MCP result reports isError"). The truth is NOT CONFIGURED: a person still
   owes a sign-in.
2. **`consume uninstall` leaves the sign-in behind.** The Keychain item stays, because aart-cli
   does not know it exists (§208 covers aart-cli's own credentials only).
3. **`doctor` and `consume status` cannot say whether an installation is signed in.**
4. **The sign-in is not part of setup.** The person has to copy a command from an error text.
5. **`launch.sh` does not pass its arguments on** (`exec "$INTERPRETER" "$ENTRYPOINT"`), so
   `launch.sh login` starts the server instead of signing in.

## The contract m365-mcp offers

From m365-mcp's `SPEC.md` ("The account commands as a contract"). It is being built now; read the
repository's `main` for the state.

| command | exit 0 | exit 3 | exit 2 | exit 1 |
|---|---|---|---|---|
| `status` | signed in, and the stored sign-in covers the enabled scopes | not signed in (nothing stored, scopes missing, refresh refused) | configuration error | state unknown (network, Graph) |
| `login` | signed in | the person did not finish | configuration error | other |
| `logout` | the sign-in is gone (also when there was none) | | configuration error | the store could not be changed |

- **`--json` on each command** prints exactly one object on stdout. The device-code prompt of
  `login --json` goes to stderr.
- **What `status --json` returns:** `{signed_in, state, account: {displayName, userPrincipalName} | null,
  tenant, client_id, scopes, missing_scopes, expires_at, login, detail}`. It never contains a token.
- **How the commands are run:** each one is an argument to the artifact's own entry point. The
  installer starts it exactly as the launcher does: the same interpreter, the same entry file, and
  the same environment (the injected inputs, because `tenant`, `client-id` and `tools` decide which
  sign-in and which scopes).

## What is asked of aart-cli

A way for an artifact to declare that **it manages its own sign-in**, and for aart-cli to drive the
life cycle without touching the credential.

**A draft shape for the manifest.** Names and placement are yours to decide under the Product
Specification:

```yaml
account:                       # or `credential: {kind: artifact-managed, ...}`
  summary: Microsoft 365 sign-in (device code)
  commands:                    # arguments to the artifact's own entry point
    status: [status, --json]
    login: [login]
    logout: [logout, --json]
  exit: {signed_in: 0, not_signed_in: 3, configuration_error: 2}
  login_needs_terminal: true   # device code: a person reads a code and opens a page
```

**The behaviour asked for:**

1. **`consume mcp test`.**
   - Before the startup stage, run `status`:
     - exit 3 is **NOT CONFIGURED**, with a reason that names the command that fixes it (for example `aart-cli consume setup <installation>`);
     - exit 2 is NOT CONFIGURED as well (configuration);
     - exit 1 is not PASS, and not a broken server either (BLOCKED or an "unknown" outcome: your choice, recorded);
     - exit 0 goes on to the smoke call.
   - Keep the JSON shape `targets[].stages[].{stage, outcome, reason}`; consumers read it (jig maps a `NOT CONFIGURED` stage to "needs setup, by a person").
2. **`consume setup`.**
   - When `status` says not signed in, run `login` attached to the person's terminal, then `status` again.
   - Without a terminal, run nothing and report NOT CONFIGURED with the exact command.
   - The setup record or receipt notes that the run happened and how it ended, never its output.
3. **`doctor`, `consume status` and `consume inputs`:** show signed in, not signed in or unknown for each installation that declares an account.
   - Showing the account name is optional: it is personal data, though not secret.
   - Keep it out of telemetry, which carries numbers and identifiers only.
4. **`consume uninstall`.**
   - The review lists "sign out" as an effect.
   - On `--yes`, run `logout` before the files are removed.
   - If `logout` fails, say so and give the command. Do not block the uninstall silently.
5. **The launcher** passes its arguments on (`"$@"`), so the launcher a harness runs can also run `login` by hand. This is small and separate; do it if the Product Specification allows it, otherwise backlog it.
6. **The TUI** follows the same states, where existing views already show setup, credentials or MCP tests.

**Invariants that must hold:**
- aart-cli never reads, stores, copies or passes on the artifact's token.
- It does not parse `login` output.
- It reads only `status --json` and exit codes.
- No secret value enters plans, receipts, logs, fixtures or telemetry.

## Acceptance

- **A fake artifact in the tests.** A Python standard-library script honours the contract and keeps
  its "sign-in" in a temporary file. It drives:
  - `mcp test`: NOT CONFIGURED before the sign-in and PASS after it, with exit 1 giving the non-PASS outcome you chose;
  - `setup`: with a pseudo-terminal it runs `login`; without one it runs nothing and names the command;
  - `uninstall`: it runs `logout`, and a failing `logout` is reported;
  - `doctor` and `status`: they show each state.
- **What no test does:** no test reaches a network or the real Keychain.
- **The existing behaviour stays unchanged** for every artifact without the declaration (characterization tests first).
- **A targeted mutation for each new claim,** as `AGENTS.md` asks.
- **By hand, after the build:** the real m365-mcp, installed from a local Registry into `opencode`
  and `claude` at project scope. `mcp test` says NOT CONFIGURED before `login`. The device-code
  sign-in to a real tenant is the person's own step.

## Found on the way, out of scope here

**`consume update` of an installed MCP (aart-cli 0.33.0).** Put it in `BACKLOG.md` with this repro, or
fix it separately.
- **Install without a pin, then update:** 1.0.0 was installed without a pin, then 1.0.1 was published
  and `consume update … --yes` was run. The result was `ok`, and status says `@1.0.1 current, ready`,
  but `payload/` still held the 1.0.0 files. The payload path has no version, and the directory is
  read-only (`dr-x------`).
- **Install with a pin, then update:** 1.0.0 was installed as `lab/mcp/m365-mcp@1.0.0`. `update`
  fails with `installation-proposal-invalid: a previous version was named for
  opencode/project:lab/mcp/m365-mcp, which is not being installed`, and status then lists both
  1.0.0 and 1.0.1 as `ready`.
