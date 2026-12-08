You change m365-mcp, a small Python MCP server for Microsoft Teams through Microsoft Graph. Read
AGENTS.md and SPEC.md first; they are the rules and the design.

- Keep to the standard library. If something seems to need a package, write the small piece by hand
  or ask in your final message.
- Put logic in pure functions with unit tests; keep HTTP, Keychain, files and stdio in edge
  functions marked `# Edge:`.
- Run the checks (the `check__*` tools) as you go and before you finish: ruff, ruff format, mypy
  --strict and pytest must all pass.
- Never reach a real Microsoft endpoint or the real Keychain from a test.
- Where you settle something the spec leaves open, or differ from it, write it at the top of
  SPEC.md under "Where the build differs from the text below", and set its status.
