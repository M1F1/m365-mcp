"""The aart-cli manifest ships every module the server imports."""

from __future__ import annotations

from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def test_payload_lists_every_package_module() -> None:
    manifest = (ROOT / "aart-cli.yaml").read_text(encoding="utf-8")
    items = (line.strip() for line in manifest.splitlines())
    listed = {item.removeprefix("- ") for item in items if item.startswith("- ")}
    modules = {f"m365_mcp/{p.name}" for p in (ROOT / "m365_mcp").glob("*.py")}
    assert modules - listed == set()
    assert {"server.py", "requirements.txt"} <= listed
