"""Settings from environment variables, and the tool groups with their scopes."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass

DEFAULT_GRAPH_URL = "https://graph.microsoft.com/v1.0"
DEFAULT_LOGIN_URL = "https://login.microsoftonline.com"
DEFAULT_PREFIX = "[agent] "
# Microsoft Graph Command Line Tools: Microsoft's own public client for Graph from a terminal (it is
# what Graph PowerShell signs in with). With it a person signs in with an existing account and no app
# registration; an organization that registers its own app sets M365_MCP_CLIENT_ID instead.
GRAPH_CLI_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"

GROUP_SCOPES: dict[str, tuple[str, ...]] = {
    "teams-read": ("Chat.Read",),
    "teams-send": ("ChatMessage.Send",),
}
BASE_SCOPES = ("offline_access", "User.Read")


@dataclass(frozen=True)
class Settings:
    client_id: str
    tenant: str
    groups: frozenset[str]
    send_chats: frozenset[str]
    send_prefix: str
    graph_url: str
    login_url: str
    launcher: str | None


def _split(value: str) -> list[str]:
    return [part.strip() for part in value.split(",") if part.strip()]


def _prefix(value: str) -> str:
    """A prefix is separated from the text by whitespace; aart-cli strips a trailing space."""
    return value if not value or value[-1].isspace() else value + " "


def settings_from_env(env: Mapping[str, str]) -> Settings:
    """Build settings. Raises ValueError with a readable message on bad input."""
    client_id = env.get("M365_MCP_CLIENT_ID", "").strip() or GRAPH_CLI_CLIENT_ID
    groups = frozenset(_split(env.get("M365_MCP_TOOLS", "") or "teams-read"))
    unknown = sorted(groups - set(GROUP_SCOPES))
    if unknown:
        raise ValueError(f"unknown tool group(s): {', '.join(unknown)}")
    return Settings(
        client_id=client_id,
        tenant=env.get("M365_MCP_TENANT", "").strip() or "organizations",
        groups=groups,
        send_chats=frozenset(_split(env.get("M365_MCP_SEND_CHATS", ""))),
        send_prefix=_prefix(env.get("M365_MCP_SEND_PREFIX", DEFAULT_PREFIX)),
        graph_url=(env.get("M365_MCP_GRAPH_URL") or DEFAULT_GRAPH_URL).rstrip("/"),
        login_url=(env.get("M365_MCP_LOGIN_URL") or DEFAULT_LOGIN_URL).rstrip("/"),
        launcher=env.get("M365_MCP_LAUNCHER") or None,
    )


def scopes_for(groups: frozenset[str]) -> list[str]:
    scopes = list(BASE_SCOPES)
    for group in sorted(groups):
        scopes.extend(s for s in GROUP_SCOPES[group] if s not in scopes)
    return scopes


def not_signed_in_text(launcher: str | None) -> str:
    command = f"{launcher} login" if launcher else "python -m m365_mcp login"
    return f"not signed in: run {command}"
