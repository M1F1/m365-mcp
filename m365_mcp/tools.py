"""Tool definitions, argument checks, and Graph JSON shaped into results. All pure."""

from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime, timezone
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


def _created_key(value: str | None) -> datetime:
    """A sort key for Graph's createdDateTime (any fraction length, Z or offset); unreadable sorts oldest."""
    oldest = datetime.min.replace(tzinfo=timezone.utc)
    if not value:
        return oldest
    text = re.sub(r"\.(\d{1,6})\d*", lambda m: "." + m.group(1).ljust(6, "0"), value)
    try:
        parsed = datetime.fromisoformat(text[:-1] + "+00:00" if text.endswith("Z") else text)
    except ValueError:
        return oldest
    return parsed if parsed.tzinfo else parsed.replace(tzinfo=timezone.utc)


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


def _plan_list_teams(settings: Settings, args: Args) -> Plan:
    return GraphRequest("GET", "/me/joinedTeams")


def _plan_list_channels(settings: Settings, args: Args) -> Plan:
    team_id = _str_arg(args, "team_id")
    if isinstance(team_id, Failure):
        return team_id
    return GraphRequest("GET", f"/teams/{quote(team_id, safe='')}/channels")


def _channel_path(args: Args) -> str | Failure:
    team_id = _str_arg(args, "team_id")
    if isinstance(team_id, Failure):
        return team_id
    channel_id = _str_arg(args, "channel_id")
    if isinstance(channel_id, Failure):
        return channel_id
    return f"/teams/{quote(team_id, safe='')}/channels/{quote(channel_id, safe='')}/messages"


def _plan_read_channel(settings: Settings, args: Args) -> Plan:
    path = _channel_path(args)
    if isinstance(path, Failure):
        return path
    top = _int_arg(args, "top", 20, 1, 50)
    if isinstance(top, Failure):
        return top
    return GraphRequest("GET", path, (("$top", str(top)),))


def _plan_read_replies(settings: Settings, args: Args) -> Plan:
    path = _channel_path(args)
    if isinstance(path, Failure):
        return path
    message_id = _str_arg(args, "message_id")
    if isinstance(message_id, Failure):
        return message_id
    top = _int_arg(args, "top", 20, 1, 50)
    if isinstance(top, Failure):
        return top
    return GraphRequest("GET", f"{path}/{quote(message_id, safe='')}/replies", (("$top", str(top)),))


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


def _shape_teams(data: Json) -> Json:
    return {"teams": [_pick(t, ("id", "displayName", "description")) for t in get_list(data, "value")]}


def _shape_channels(data: Json) -> Json:
    keys = ("id", "displayName", "description", "membershipType")
    return {"channels": [_pick(c, keys) for c in get_list(data, "value")]}


def _pick(item: Json, keys: tuple[str, ...]) -> Json:
    return {key: get_str(item, key) for key in keys}


def _shape_messages(data: Json) -> Json:
    return _messages_result(data, with_subject=False, newest_first=False)


def _shape_channel_messages(data: Json) -> Json:
    return _messages_result(data, with_subject=True, newest_first=True)


def _messages_result(data: Json, with_subject: bool, newest_first: bool) -> Json:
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
        subject = get_str(msg, "subject")
        if with_subject and subject and subject.strip():
            item["subject"] = subject
        messages.append(item)
    if newest_first:
        messages.sort(key=lambda m: _created_key(get_str(m, "created")), reverse=True)
    result: JsonObject = {"messages": messages}
    next_link = get_str(data, "@odata.nextLink")
    if next_link:
        result["next"] = next_link
    return result


def _shape_sent(data: Json) -> Json:
    return {"id": get_str(data, "id"), "created": get_str(data, "createdDateTime")}


# ---- definitions -----------------------------------------------------------------------------

_TOP: JsonObject = {"type": "integer", "minimum": 1, "maximum": 50, "default": 20}
_TEAM_ID: JsonObject = {"type": "string", "description": "The team id, from teams_list_teams"}
_CHANNEL_ID: JsonObject = {"type": "string", "description": "The channel id, from teams_list_channels"}
_MESSAGE_ID: JsonObject = {
    "type": "string",
    "description": "The id of a thread's first message, from teams_read_channel",
}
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
    ToolSpec(
        "teams_list_teams",
        "teams-channels",
        "List the teams the signed-in person has joined: id, displayName, description.",
        {"type": "object", "properties": {}, "additionalProperties": False},
        _plan_list_teams,
        _shape_teams,
    ),
    ToolSpec(
        "teams_list_channels",
        "teams-channels",
        "List the channels of one team: id, displayName, description, membershipType.",
        {
            "type": "object",
            "properties": {"team_id": _TEAM_ID},
            "required": ["team_id"],
            "additionalProperties": False,
        },
        _plan_list_channels,
        _shape_channels,
    ),
    ToolSpec(
        "teams_read_channel",
        "teams-channels",
        "Read the latest thread starts (root messages) of one channel, newest first, as plain text. "
        "Replies are read with teams_read_replies. System messages are left out.",
        {
            "type": "object",
            "properties": {"team_id": _TEAM_ID, "channel_id": _CHANNEL_ID, "top": _TOP},
            "required": ["team_id", "channel_id"],
            "additionalProperties": False,
        },
        _plan_read_channel,
        _shape_channel_messages,
    ),
    ToolSpec(
        "teams_read_replies",
        "teams-channels",
        "Read the replies to one channel message (a thread), newest first, as plain text.",
        {
            "type": "object",
            "properties": {
                "team_id": _TEAM_ID,
                "channel_id": _CHANNEL_ID,
                "message_id": _MESSAGE_ID,
                "top": _TOP,
            },
            "required": ["team_id", "channel_id", "message_id"],
            "additionalProperties": False,
        },
        _plan_read_replies,
        _shape_channel_messages,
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
