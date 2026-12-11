"""The aart-cli manifest stays true to the code, and the code needs nothing of aart-cli."""

from __future__ import annotations

import ast
from pathlib import Path

from m365_mcp.config import DEFAULT_PREFIX, GROUP_SCOPES, settings_from_env

ROOT = Path(__file__).resolve().parent.parent


def manifest_lines() -> list[str]:
    return (ROOT / "aart-cli.yaml").read_text(encoding="utf-8").splitlines()


def input_lines(name: str) -> list[str]:
    """The stripped lines of one input, up to the next input or section."""
    lines = manifest_lines()
    block: list[str] = []
    for line in lines[lines.index(f"  - id: {name}") + 1 :]:
        if line and not line.startswith("    "):
            break
        block.append(line.strip())
    return block


def values(name: str, key: str) -> list[str]:
    return [line.removeprefix(f"{key}: ") for line in input_lines(name) if line.startswith(f"{key}: ")]


def test_payload_lists_every_package_module() -> None:
    items = (line.strip() for line in manifest_lines())
    listed = {item.removeprefix("- ") for item in items if item.startswith("- ")}
    modules = {f"m365_mcp/{p.name}" for p in (ROOT / "m365_mcp").glob("*.py")}
    assert modules - listed == set()
    assert {"server.py", "requirements.txt"} <= listed


def test_tools_options_are_the_tool_groups() -> None:
    assert "multiple: true" in input_lines("tools")
    assert sorted(values("tools", "- value")) == sorted(GROUP_SCOPES)


def test_declared_defaults_are_the_code_defaults() -> None:
    settings = settings_from_env({})
    assert values("client-id", "default") == [settings.client_id]
    assert values("tenant", "default") == [settings.tenant]
    [tools] = values("tools", "default")
    assert set(tools.split(",")) == settings.groups


def test_send_prefix_empty_means_names_the_default_prefix() -> None:
    [text] = values("send-prefix", "empty_means")
    assert f'"{DEFAULT_PREFIX}"' in text


def aart_uses(source: str) -> list[str]:
    """Imports and string literals that name aart. Comments and docstrings do not count."""
    nodes = list(ast.walk(ast.parse(source)))
    prose = {id(node.value) for node in nodes if isinstance(node, ast.Expr)}
    found: list[str] = []
    for node in nodes:
        names: list[str] = []
        if isinstance(node, ast.Import):
            names = [alias.name for alias in node.names]
        elif isinstance(node, ast.ImportFrom):
            names = [node.module or "", *(alias.name for alias in node.names)]
        elif isinstance(node, ast.Constant) and id(node) not in prose:
            names = [str(node.value)]
        found.extend(name for name in names if "aart" in name.lower())
    return found


def test_aart_uses_sees_imports_and_reads_but_not_prose() -> None:
    assert aart_uses("import aart_cli") == ["aart_cli"]
    assert aart_uses("from aart_cli import x") == ["aart_cli"]
    assert aart_uses("open('aart-cli.yaml')") == ["aart-cli.yaml"]
    assert aart_uses("env.get(f'AART_{x}')") == ["AART_"]
    assert aart_uses('"""aart-cli."""\n# aart-cli\nenv.get("M365_MCP_LAUNCHER")') == []


def test_server_needs_nothing_of_aart_cli() -> None:
    sources = [ROOT / "server.py", *(ROOT / "m365_mcp").rglob("*.py")]
    uses = {str(p.relative_to(ROOT)): aart_uses(p.read_text(encoding="utf-8")) for p in sources}
    assert {path: found for path, found in uses.items() if found} == {}
