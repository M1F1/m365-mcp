"""Store tests: the file store and backend choice. The Keychain test runs only on request."""

from __future__ import annotations

import os
import stat
import sys
import uuid
from pathlib import Path

import pytest

from m365_mcp import store


def test_file_store_roundtrip_and_mode(tmp_path: Path) -> None:
    s = store.file_store(tmp_path / "sub" / "t.json")
    assert s.load() is None
    s.save("one")
    s.save("two")
    assert s.load() == "two"
    path = tmp_path / "sub" / "t.json"
    assert stat.S_IMODE(path.stat().st_mode) == 0o600
    s.delete()
    s.delete()
    assert s.load() is None


def test_paths_and_backend_choice(tmp_path: Path) -> None:
    env = {"XDG_STATE_HOME": str(tmp_path)}
    assert store.token_file(env, "organizations", "c/1") == tmp_path / "m365-mcp" / "organizations_c_1.json"
    default = store.token_file({"HOME": "/h"}, "t", "c")
    assert default == Path("/h/.local/state/m365-mcp/t_c.json")
    assert store.choose_backend({}, "darwin") == "keychain"
    assert store.choose_backend({}, "linux") == "file"
    assert store.choose_backend({"M365_MCP_STORE": "file"}, "darwin") == "file"
    assert store.account_name("t", "c") == "t/c"


def test_guard_blocks_real_keychain() -> None:
    if os.environ.get("M365_MCP_KEYCHAIN_TEST") == "1":
        pytest.skip("real Keychain test enabled")
    with pytest.raises(AssertionError):
        store.keychain_store("x/y").load()


@pytest.mark.skipif(
    os.environ.get("M365_MCP_KEYCHAIN_TEST") != "1" or sys.platform != "darwin",
    reason="set M365_MCP_KEYCHAIN_TEST=1 on macOS to touch the real login Keychain",
)
def test_real_keychain_roundtrip() -> None:
    s = store.keychain_store(f"test/{uuid.uuid4()}")
    try:
        assert s.load() is None
        s.save("first")
        s.save("second")
        assert s.load() == "second"
    finally:
        s.delete()
    assert s.load() is None
