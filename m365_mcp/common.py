"""Shared types and small pure helpers for reading JSON."""

from __future__ import annotations

from dataclasses import dataclass

Json = dict[str, "Json"] | list["Json"] | str | int | float | bool | None
JsonObject = dict[str, Json]


@dataclass(frozen=True)
class Failure:
    """An expected failure, with text that is safe to show (never a token)."""

    text: str
    kind: str = (
        "error"  # "error", "refused" (the login server said no) or "unfinished" (the person did not finish)
    )


def get_obj(data: Json, key: str) -> JsonObject:
    if isinstance(data, dict):
        value = data.get(key)
        if isinstance(value, dict):
            return value
    return {}


def get_list(data: Json, key: str) -> list[Json]:
    if isinstance(data, dict):
        value = data.get(key)
        if isinstance(value, list):
            return value
    return []


def get_str(data: Json, key: str) -> str | None:
    if isinstance(data, dict):
        value = data.get(key)
        if isinstance(value, str):
            return value
    return None


def get_num(data: Json, key: str) -> float | None:
    if isinstance(data, dict):
        value = data.get(key)
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return float(value)
    return None
