"""No test reaches the real Keychain: loading the Security framework is made an error."""

from __future__ import annotations

import os
from collections.abc import Iterator

import pytest

from m365_mcp import store


def _forbidden() -> store._Libs:
    raise AssertionError("a test tried to reach the real Keychain")


@pytest.fixture(autouse=True)
def no_real_keychain(monkeypatch: pytest.MonkeyPatch) -> Iterator[None]:
    if os.environ.get("M365_MCP_KEYCHAIN_TEST") != "1":
        monkeypatch.setattr(store, "_libs", _forbidden)
    yield
