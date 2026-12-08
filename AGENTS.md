# Working on m365-mcp (for agents and people)

A narrow local MCP server for Microsoft Teams through Microsoft Graph, acting as the signed-in
person. What it does and why: [SPEC.md](SPEC.md).

## Check your change

```sh
ruff check . && ruff format --check . && mypy && pytest
```

## Rules

- Python standard library only. No runtime dependencies, ever: `requirements.txt` stays empty.
  Dev tools (pytest, mypy, ruff) are the machine's.
- Functional Python: pure functions, frozen dataclasses and `TypedDict`s; no other classes. Side
  effects (HTTP, Keychain, files, stdio) stay in edge functions, labelled with a `# Edge:` comment.
- `mypy --strict` passes. No `Any`, no `# type: ignore`, no `# noqa`.
- A token never appears in a tool result, a log line, an error text or a command line.
- Tests never reach the network beyond `127.0.0.1`, and never the real Keychain.
- Everything in the repository is in English.
