"""Tool definitions, argument checks, and Graph JSON shaped into results. All pure."""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime
from urllib.parse import quote

from m365_mcp.common import Failure, Json, JsonObject, get_list, get_obj, get_str
from m365_mcp.config import Settings
from m365_mcp.text import html_to_text


@dataclass(frozen=True)
class GraphRequest:
    method: str
    path: str  # relative to the Graph base, already percent-encoded
    query: tuple[tuple[str, str], ...] = ()
    body: JsonObject | None = None


Plan = GraphRequest | Failure
Args = dict[str, Json]


@dataclass(frozen=True)
class ToolSpec:
    name: str
    group: str
    description: str
    input_schema: JsonObject
    plan: Callable[[Settings, Args], Plan]
    shape: Callable[[Json], Json]


# ---- argument checks -------------------------------------------------------------------------


def _int_arg(args: Args, name: str, default: int, low: int, high: int) -> int | Failure:
    value = args.get(name, default)
    if isinstance(value, bool) or not isinstance(value, int) or not low <= value <= high:
        return Failure(f"{name} must be an integer from {low} to {high}")
    return value


def _str_arg(args: Args, name: str) -> str | Failure:
    value = args.get(name)
    if not isinstance(value, str) or not value.strip():
        return Failure(f"{name} must be a non-empty string")
    return value


def _check_iso(value: str) -> bool:
    try:
        datetime.fromisoformat(value[:-1] + "+00:00" if value.endswith("Z") else value)
    except ValueError:
        return False
    return True


# ---- plans -----------------------------------------------------------------------------------


def _plan_whoami(settings: Settings, args: Args) -> Plan:
    return GraphRequest("GET", "/me", (("$select", "id,displayName,userPrincipalName"),))


def _plan_list_chats(settings: Settings, args: Args) -> Plan:
    top = _int_arg(args, "top", 20, 1, 50)
    if isinstance(top, Failure):
        return top
    return GraphRequest(
        "GET",
        "/me/chats",
        (
            ("$expand", "members"),
            ("$orderby", "lastMessagePreview/createdDateTime desc"),
            ("$top", str(top)),
        ),
    )


def _plan_read_messages(settings: Settings, args: Args) -> Plan:
    chat_id = _str_arg(args, "chat_id")
    if isinstance(chat_id, Failure):
        return chat_id
    top = _int_arg(args, "top", 20, 1, 50)
    if isinstance(top, Failure):
        return top
    query: list[tuple[str, str]] = [("$top", str(top)), ("$orderby", "lastModifiedDateTime desc")]
    since = args.get("since")
    if since is not None:
        if not isinstance(since, str) or not _check_iso(since):
            return Failure("since must be an ISO 8601 time, for example 2026-01-31T09:00:00Z")
        query.append(("$filter", f"lastModifiedDateTime gt {since}"))
    return GraphRequest("GET", f"/chats/{quote(chat_id, safe='')}/messages", tuple(query))


def _plan_send_message(settings: Settings, args: Args) -> Plan:
    chat_id = _str_arg(args, "chat_id")
    if isinstance(chat_id, Failure):
        return chat_id
    text = _str_arg(args, "text")
    if isinstance(text, Failure):
        return text
    if chat_id not in settings.send_chats:
        return Failure("refused: this chat is not in M365_MCP_SEND_CHATS, so the server will not send to it")
    return GraphRequest(
        "POST",
        f"/chats/{quote(chat_id, safe='')}/messages",
        body={"body": {"contentType": "text", "content": settings.send_prefix + text}},
    )


# ---- shaping ---------------------------------------------------------------------------------


def _shape_whoami(data: Json) -> Json:
    return {key: get_str(data, key) for key in ("id", "displayName", "userPrincipalName")}


def _shape_chats(data: Json) -> Json:
    chats: list[Json] = []
    for chat in get_list(data, "value"):
        members: list[Json] = []
        for member in get_list(chat, "members"):
            name = get_str(member, "displayName")
            if name is not None:
                members.append(name)
        chats.append(
            {
                "id": get_str(chat, "id"),
                "topic": get_str(chat, "topic"),
                "chatType": get_str(chat, "chatType"),
                "lastUpdated": get_str(chat, "lastUpdatedDateTime"),
                "members": members,
            }
        )
    return {"chats": chats}


def _shape_messages(data: Json) -> Json:
    messages: list[Json] = []
    for msg in get_list(data, "value"):
        if get_str(msg, "messageType") != "message":
            continue
        body = get_obj(msg, "body")
        content = get_str(body, "content") or ""
        text = html_to_text(content) if get_str(body, "contentType") == "html" else content
        sender = get_obj(msg, "from")
        who = get_obj(sender, "user") or get_obj(sender, "application")
        item: JsonObject = {
            "id": get_str(msg, "id"),
            "from": {"id": get_str(who, "id"), "displayName": get_str(who, "displayName")},
            "created": get_str(msg, "createdDateTime"),
            "text": text,
        }
        reply_to = get_str(msg, "replyToId")
        if reply_to:
            item["reply_to"] = reply_to
        messages.append(item)
    result: JsonObject = {"messages": messages}
    next_link = get_str(data, "@odata.nextLink")
    if next_link:
        result["next"] = next_link
    return result


def _shape_sent(data: Json) -> Json:
    return {"id": get_str(data, "id"), "created": get_str(data, "createdDateTime")}


# ---- definitions -----------------------------------------------------------------------------

_TOP: JsonObject = {"type": "integer", "minimum": 1, "maximum": 50, "default": 20}
_CHAT_ID: JsonObject = {"type": "string", "description": "The chat id, from teams_list_chats"}

ALL_TOOLS: tuple[ToolSpec, ...] = (
    ToolSpec(
        "whoami",
        "teams-read",
        "The signed-in account: id, displayName, userPrincipalName.",
        {"type": "object", "properties": {}, "additionalProperties": False},
        _plan_whoami,
        _shape_whoami,
    ),
    ToolSpec(
        "teams_list_chats",
        "teams-read",
        "List the signed-in person's chats, most recently active first. Members are names only.",
        {"type": "object", "properties": {"top": _TOP}, "additionalProperties": False},
        _plan_list_chats,
        _shape_chats,
    ),
    ToolSpec(
        "teams_read_messages",
        "teams-read",
        "Read messages of one chat, newest first, as plain text. System messages are left out.",
        {
            "type": "object",
            "properties": {
                "chat_id": _CHAT_ID,
                "since": {"type": "string", "description": "ISO 8601 time: only messages modified after it"},
                "top": _TOP,
            },
            "required": ["chat_id"],
            "additionalProperties": False,
        },
        _plan_read_messages,
        _shape_messages,
    ),
    ToolSpec(
        "teams_send_message",
        "teams-send",
        "Send a text message to a chat that the operator allowed. A prefix marks it as written by an agent.",
        {
            "type": "object",
            "properties": {"chat_id": _CHAT_ID, "text": {"type": "string"}},
            "required": ["chat_id", "text"],
            "additionalProperties": False,
        },
        _plan_send_message,
        _shape_sent,
    ),
)


def enabled_tools(groups: frozenset[str]) -> list[ToolSpec]:
    return [tool for tool in ALL_TOOLS if tool.group in groups]


def find_tool(groups: frozenset[str], name: str) -> ToolSpec | None:
    return next((tool for tool in enabled_tools(groups) if tool.name == name), None)


def tool_listing(groups: frozenset[str]) -> list[Json]:
    return [
        {"name": t.name, "description": t.description, "inputSchema": t.input_schema}
        for t in enabled_tools(groups)
    ]
