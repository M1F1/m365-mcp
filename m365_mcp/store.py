"""Token stores: the macOS login Keychain (Security framework through ctypes) and a 0600 file."""

from __future__ import annotations

import ctypes
import os
import re
import sys
from collections.abc import Callable, Mapping
from dataclasses import dataclass
from pathlib import Path

SERVICE = "m365-mcp"
_ERR_NOT_FOUND = -25300
_ERR_DUPLICATE = -25299
_UTF8 = 0x08000100


@dataclass(frozen=True)
class Store:
    load: Callable[[], str | None]
    save: Callable[[str], None]
    delete: Callable[[], None]


def account_name(tenant: str, client_id: str) -> str:
    return f"{tenant}/{client_id}"


def state_dir(env: Mapping[str, str]) -> Path:
    base = env.get("XDG_STATE_HOME") or str(Path(env.get("HOME", str(Path.home()))) / ".local" / "state")
    return Path(base) / "m365-mcp"


def token_file(env: Mapping[str, str], tenant: str, client_id: str) -> Path:
    safe = re.sub(r"[^A-Za-z0-9._-]", "_", f"{tenant}_{client_id}")
    return state_dir(env) / f"{safe}.json"


def choose_backend(env: Mapping[str, str], platform: str) -> str:
    forced = env.get("M365_MCP_STORE")
    if forced in ("file", "keychain"):
        return forced
    return "keychain" if platform == "darwin" else "file"


# ---- file store ------------------------------------------------------------------------------


def file_store(path: Path) -> Store:
    def load() -> str | None:
        # Edge: file
        try:
            return path.read_text(encoding="utf-8")
        except FileNotFoundError:
            return None

    def save(value: str) -> None:
        # Edge: file
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_name(path.name + ".tmp")
        fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(value)
        os.chmod(tmp, 0o600)
        os.replace(tmp, path)

    def delete() -> None:
        # Edge: file
        path.unlink(missing_ok=True)

    return Store(load, save, delete)


# ---- Keychain store --------------------------------------------------------------------------


@dataclass(frozen=True)
class _Libs:
    sec: ctypes.CDLL
    cf: ctypes.CDLL


def _libs() -> _Libs:
    # Edge: loads system frameworks
    sec = ctypes.CDLL("/System/Library/Frameworks/Security.framework/Security")
    cf = ctypes.CDLL("/System/Library/Frameworks/CoreFoundation.framework/CoreFoundation")
    vp = ctypes.c_void_p
    cf.CFStringCreateWithCString.restype = vp
    cf.CFStringCreateWithCString.argtypes = [vp, ctypes.c_char_p, ctypes.c_uint32]
    cf.CFDataCreate.restype = vp
    cf.CFDataCreate.argtypes = [vp, ctypes.c_char_p, ctypes.c_long]
    cf.CFDataGetLength.restype = ctypes.c_long
    cf.CFDataGetLength.argtypes = [vp]
    cf.CFDataGetBytePtr.restype = ctypes.POINTER(ctypes.c_char)
    cf.CFDataGetBytePtr.argtypes = [vp]
    cf.CFDictionaryCreateMutable.restype = vp
    cf.CFDictionaryCreateMutable.argtypes = [vp, ctypes.c_long, vp, vp]
    cf.CFDictionarySetValue.restype = None
    cf.CFDictionarySetValue.argtypes = [vp, vp, vp]
    cf.CFRelease.restype = None
    cf.CFRelease.argtypes = [vp]
    sec.SecItemAdd.restype = ctypes.c_int32
    sec.SecItemAdd.argtypes = [vp, vp]
    sec.SecItemUpdate.restype = ctypes.c_int32
    sec.SecItemUpdate.argtypes = [vp, vp]
    sec.SecItemCopyMatching.restype = ctypes.c_int32
    sec.SecItemCopyMatching.argtypes = [vp, ctypes.POINTER(vp)]
    sec.SecItemDelete.restype = ctypes.c_int32
    sec.SecItemDelete.argtypes = [vp]
    return _Libs(sec, cf)


def _const(lib: ctypes.CDLL, name: str) -> int | None:
    return ctypes.c_void_p.in_dll(lib, name).value


def _dict(libs: _Libs, items: list[tuple[int | None, int | None]]) -> int | None:
    cf = libs.cf
    d = cf.CFDictionaryCreateMutable(
        None,
        0,
        ctypes.addressof(ctypes.c_void_p.in_dll(cf, "kCFTypeDictionaryKeyCallBacks")),
        ctypes.addressof(ctypes.c_void_p.in_dll(cf, "kCFTypeDictionaryValueCallBacks")),
    )
    for key, value in items:
        cf.CFDictionarySetValue(d, key, value)
    return int(d) if d else None


def keychain_store(account: str) -> Store:
    def base_items(libs: _Libs) -> tuple[list[tuple[int | None, int | None]], list[int | None]]:
        cf, sec = libs.cf, libs.sec
        svc = cf.CFStringCreateWithCString(None, SERVICE.encode(), _UTF8)
        acc = cf.CFStringCreateWithCString(None, account.encode(), _UTF8)
        items = [
            (_const(sec, "kSecClass"), _const(sec, "kSecClassGenericPassword")),
            (_const(sec, "kSecAttrService"), svc),
            (_const(sec, "kSecAttrAccount"), acc),
        ]
        return items, [svc, acc]

    def release(libs: _Libs, objs: list[int | None]) -> None:
        for obj in objs:
            if obj:
                libs.cf.CFRelease(obj)

    def load() -> str | None:
        # Edge: Keychain
        libs = _libs()
        items, owned = base_items(libs)
        items += [
            (_const(libs.sec, "kSecReturnData"), _const(libs.cf, "kCFBooleanTrue")),
            (_const(libs.sec, "kSecMatchLimit"), _const(libs.sec, "kSecMatchLimitOne")),
        ]
        query = _dict(libs, items)
        out = ctypes.c_void_p()
        status = libs.sec.SecItemCopyMatching(query, ctypes.byref(out))
        release(libs, [*owned, query])
        if status == _ERR_NOT_FOUND:
            return None
        if status != 0 or not out.value:
            raise OSError(f"Keychain read failed (status {status})")
        length = libs.cf.CFDataGetLength(out.value)
        raw = ctypes.string_at(libs.cf.CFDataGetBytePtr(out.value), length)
        libs.cf.CFRelease(out.value)
        return raw.decode("utf-8")

    def save(value: str) -> None:
        # Edge: Keychain
        libs = _libs()
        items, owned = base_items(libs)
        data = libs.cf.CFDataCreate(None, value.encode(), len(value.encode()))
        owned.append(data)
        add = _dict(libs, [*items, (_const(libs.sec, "kSecValueData"), data)])
        status = libs.sec.SecItemAdd(add, None)
        owned.append(add)
        if status == _ERR_DUPLICATE:
            query = _dict(libs, items)
            update = _dict(libs, [(_const(libs.sec, "kSecValueData"), data)])
            status = libs.sec.SecItemUpdate(query, update)
            owned += [query, update]
        release(libs, owned)
        if status != 0:
            raise OSError(f"Keychain write failed (status {status})")

    def delete() -> None:
        # Edge: Keychain
        libs = _libs()
        items, owned = base_items(libs)
        query = _dict(libs, items)
        status = libs.sec.SecItemDelete(query)
        release(libs, [*owned, query])
        if status not in (0, _ERR_NOT_FOUND):
            raise OSError(f"Keychain delete failed (status {status})")

    return Store(load, save, delete)


def make_store(env: Mapping[str, str], tenant: str, client_id: str) -> Store:
    # Edge: chooses the real backend
    if choose_backend(env, sys.platform) == "keychain":
        return keychain_store(account_name(tenant, client_id))
    return file_store(token_file(env, tenant, client_id))
