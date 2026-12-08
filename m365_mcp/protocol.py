"""JSON-RPC 2.0 for MCP: a message and the server's state give a response. Pure."""

from __future__ import annotations

import json
from collections.abc import Callable
from dataclasses import dataclass

from m365_mcp.common import Json, JsonObject, get_obj, get_str
from m365_mcp.config import Settings
from m365_mcp.tools import tool_listing

PROTOCOL_VERSION = "2025-06-18"


@dataclass(frozen=True)
class ToolOutcome:
    text: str
    is_error: bool = False


RunTool = Callable[[str, dict[str, Json]], ToolOutcome]


@dataclass(frozen=True)
class ServerState:
    settings: Settings
    run_tool: RunTool


def _error(msg_id: Json, code: int, message: str) -> JsonObject:
    return {"jsonrpc": "2.0", "id": msg_id, "error": {"code": code, "message": message}}


def _result(msg_id: Json, result: Json) -> JsonObject:
    return {"jsonrpc": "2.0", "id": msg_id, "result": result}


def handle_message(message: Json, state: ServerState) -> JsonObject | None:
    """Answer one parsed message; None for notifications."""
    if not isinstance(message, dict):
        return _error(None, -32600, "invalid request")
    method = message.get("method")
    has_id = "id" in message
    msg_id = message.get("id")
    if not isinstance(method, str):
        return _error(msg_id, -32600, "invalid request") if has_id else None
    if not has_id:
        return None  # notifications, including notifications/initialized
    params = get_obj(message, "params")
    if method == "initialize":
        return _result(
            msg_id,
            {
                "protocolVersion": PROTOCOL_VERSION,
                "capabilities": {"tools": {}},
                "serverInfo": {"name": "m365-mcp", "version": "0.1.0"},
            },
        )
    if method == "ping":
        return _result(msg_id, {})
    if method == "tools/list":
        return _result(msg_id, {"tools": tool_listing(state.settings.groups)})
    if method == "tools/call":
        name = get_str(params, "name")
        if name is None:
            return _error(msg_id, -32602, "tools/call needs a tool name")
        args = get_obj(params, "arguments")
        outcome = state.run_tool(name, args)
        return _result(
            msg_id, {"content": [{"type": "text", "text": outcome.text}], "isError": outcome.is_error}
        )
    return _error(msg_id, -32601, f"method not found: {method}")


def handle_line(line: str, state: ServerState) -> str | None:
    """One input line to one output line (or None)."""
    try:
        message: Json = json.loads(line)
    except ValueError:
        return json.dumps(_error(None, -32700, "parse error"))
    response = handle_message(message, state)
    return None if response is None else json.dumps(response, ensure_ascii=False)
