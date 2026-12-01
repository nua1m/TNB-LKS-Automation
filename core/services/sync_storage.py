"""Per-user sync state. Credentials are always DPAPI protected, never plaintext."""

from __future__ import annotations

import ctypes
import json
import os
import tempfile
import threading
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path

from core.services.vendor_profile import STATE_DIR


class SyncError(Exception):
    """Only safe, operator-facing messages belong in this exception."""


class SyncBusy(SyncError):
    pass


@dataclass(frozen=True)
class SyncPaths:
    directory: Path = STATE_DIR

    @property
    def profile(self):
        return self.directory / "vendor_profile.json"

    @property
    def database(self):
        return self.directory / "history.sqlite3"

    @property
    def credential(self):
        return self.directory / "device_credential.dpapi"

    @property
    def state(self):
        return self.directory / "usage_sync.json"

    @property
    def task(self):
        return self.directory / "usage_sync_task.json"


def read_json(path: Path, default=None):
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(value, dict):
            raise ValueError("Expected object")
        return value
    except FileNotFoundError:
        return default
    except (OSError, ValueError):
        raise SyncError("Local sync settings could not be read. Contact support; do not reset history.") from None


def atomic_write(path: Path, data: bytes):
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, name = tempfile.mkstemp(prefix=path.name + ".", suffix=".tmp", dir=path.parent)
    try:
        with os.fdopen(fd, "wb") as stream:
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(name, path)
    finally:
        if os.path.exists(name):
            os.unlink(name)


def write_json(path: Path, value: dict):
    atomic_write(path, (json.dumps(value, sort_keys=True) + "\n").encode("utf-8"))


def _dpapi(data: bytes, *, decrypt: bool) -> bytes:
    if os.name != "nt":
        raise SyncError("Device activation requires Windows credential protection.")
    from ctypes import wintypes

    class Blob(ctypes.Structure):
        _fields_ = [("size", wintypes.DWORD), ("data", ctypes.POINTER(ctypes.c_ubyte))]

    crypt = ctypes.WinDLL("crypt32", use_last_error=True)
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.LocalFree.argtypes = [ctypes.c_void_p]
    kernel.LocalFree.restype = ctypes.c_void_p
    buffer = ctypes.create_string_buffer(data)
    source = Blob(len(data), ctypes.cast(buffer, ctypes.POINTER(ctypes.c_ubyte)))
    target = Blob()
    function = crypt.CryptUnprotectData if decrypt else crypt.CryptProtectData
    function.argtypes = [ctypes.POINTER(Blob), ctypes.c_void_p, ctypes.c_void_p,
                         ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(Blob)]
    function.restype = wintypes.BOOL
    try:
        # UI_FORBIDDEN only; never LOCAL_MACHINE, which would allow other users.
        if not function(ctypes.byref(source), None, None, None, None, 1, ctypes.byref(target)):
            raise SyncError("Windows could not protect or unlock this device credential. Use the original Windows account or reactivate.")
        return ctypes.string_at(target.data, target.size)
    finally:
        ctypes.memset(buffer, 0, len(data))
        if target.data:
            ctypes.memset(target.data, 0, target.size)
            kernel.LocalFree(ctypes.cast(target.data, ctypes.c_void_p))


def protect(data: bytes):
    return _dpapi(data, decrypt=False)


def unprotect(data: bytes):
    return _dpapi(data, decrypt=True)


def save_credential(paths: SyncPaths, value: dict):
    atomic_write(paths.credential, protect(json.dumps(value).encode("utf-8")))


def load_credential(paths: SyncPaths):
    try:
        value = json.loads(unprotect(paths.credential.read_bytes()).decode("utf-8"))
        if not isinstance(value, dict):
            raise ValueError("Invalid credential")
        return value
    except FileNotFoundError:
        return None
    except (OSError, ValueError):
        raise SyncError("Saved device credential is unreadable. Reactivate without deleting history.") from None


_thread_locks = {"usage_sync": threading.Lock(), "offline_permit": threading.Lock()}


@contextmanager
def sync_lock(paths: SyncPaths, name="usage_sync"):
    lock = _thread_locks[name]
    if not lock.acquire(blocking=False):
        raise SyncBusy("Another activation or sync is already running.")
    stream = None
    locked = False
    try:
        paths.directory.mkdir(parents=True, exist_ok=True)
        stream = (paths.directory / (name + ".lock")).open("a+b")
        stream.seek(0, os.SEEK_END)
        if stream.tell() == 0:
            stream.write(b"0")
            stream.flush()
        stream.seek(0)
        try:
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            locked = True
        except OSError:
            raise SyncBusy("Another activation or sync is already running.") from None
        yield
    finally:
        try:
            if stream and locked:
                stream.seek(0)
                if os.name == "nt":
                    import msvcrt
                    msvcrt.locking(stream.fileno(), msvcrt.LK_UNLCK, 1)
                else:
                    import fcntl
                    fcntl.flock(stream.fileno(), fcntl.LOCK_UN)
        finally:
            try:
                if stream:
                    stream.close()
            finally:
                lock.release()
