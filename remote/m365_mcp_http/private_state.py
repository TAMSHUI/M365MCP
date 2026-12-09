"""Private, atomic state-file helpers for gateway configuration and state."""

import json
import os
import re
import secrets
import stat
import threading
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Callable


class CommitOutcomeUnknown(OSError):
    pass


def private_directory_fd(directory: Path) -> int:
    fd = os.open(directory, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW | os.O_CLOEXEC)
    info = os.fstat(fd)
    if (
        not stat.S_ISDIR(info.st_mode) or info.st_uid != os.getuid()
        or stat.S_IMODE(info.st_mode) & 0o077
    ):
        os.close(fd)
        raise PermissionError("The state directory must be private and owned by this user.")
    return fd


def _private_regular_file(fd: int) -> None:
    info = os.fstat(fd)
    if (
        not stat.S_ISREG(info.st_mode) or info.st_uid != os.getuid()
        or info.st_nlink != 1 or stat.S_IMODE(info.st_mode) & 0o077
    ):
        raise PermissionError("The state file must be a private, owned regular file.")


@contextmanager
def open_private_json(path: Path, *, maximum: int = 1024 * 1024):
    path = Path(path)
    directory = private_directory_fd(path.parent)
    try:
        fd = os.open(path.name, os.O_RDONLY | os.O_NOFOLLOW | os.O_CLOEXEC, dir_fd=directory)
        try:
            _private_regular_file(fd)
            if os.fstat(fd).st_size > maximum:
                raise ValueError("The state file exceeds the size limit.")
            with os.fdopen(os.dup(fd), "rb") as file:
                payload = file.read(maximum + 1)
            if len(payload) > maximum:
                raise ValueError("The state file exceeds the size limit.")
            result = json.loads(payload)
            os.lseek(fd, 0, os.SEEK_SET)
            if not isinstance(result, dict):
                raise ValueError("The state file must contain a JSON object.")
            yield result, fd, directory
        finally:
            os.close(fd)
    finally:
        os.close(directory)


def write_private_bytes_atomically(path: Path, payload: bytes) -> None:
    path = Path(path)
    directory = private_directory_fd(path.parent)
    temporary = f".{path.name}.{secrets.token_hex(16)}.tmp"
    created = False
    try:
        try:
            original = os.open(path.name, os.O_RDONLY | os.O_NOFOLLOW | os.O_CLOEXEC, dir_fd=directory)
        except FileNotFoundError:
            pass
        else:
            try:
                _private_regular_file(original)
            finally:
                os.close(original)
        fd = os.open(
            temporary, os.O_WRONLY | os.O_CREAT | os.O_EXCL | os.O_NOFOLLOW | os.O_CLOEXEC,
            0o600, dir_fd=directory,
        )
        created = True
        with os.fdopen(fd, "wb") as file:
            file.write(payload)
            file.flush()
            os.fsync(file.fileno())
        os.replace(temporary, path.name, src_dir_fd=directory, dst_dir_fd=directory)
        created = False
        try:
            os.fsync(directory)
        except OSError as error:
            raise CommitOutcomeUnknown(
                "State was replaced, but its durability is unknown; do not retry automatically."
            ) from error
    finally:
        if created:
            os.unlink(temporary, dir_fd=directory)
        os.close(directory)


def write_private_json_atomically(path: Path, data: dict[str, Any]) -> None:
    payload = json.dumps(data, ensure_ascii=False, indent=2, allow_nan=False).encode("utf-8")
    write_private_bytes_atomically(path, payload)


def create_private_json_once(path: Path, data: dict[str, Any]) -> None:
    payload = json.dumps(data, ensure_ascii=False, indent=2, allow_nan=False).encode("utf-8")
    path = Path(path)
    directory = private_directory_fd(path.parent)
    temporary = f".{path.name}.{secrets.token_hex(16)}.tmp"
    created = False
    try:
        fd = os.open(
            temporary, os.O_WRONLY | os.O_CREAT | os.O_EXCL | os.O_NOFOLLOW | os.O_CLOEXEC,
            0o600, dir_fd=directory,
        )
        created = True
        with os.fdopen(fd, "wb") as file:
            file.write(payload)
            file.flush()
            os.fsync(file.fileno())
        os.link(temporary, path.name, src_dir_fd=directory, dst_dir_fd=directory, follow_symlinks=False)
        os.unlink(temporary, dir_fd=directory)
        created = False
        try:
            os.fsync(directory)
        except OSError as error:
            raise CommitOutcomeUnknown(
                "The file was created, but its durability is unknown; inspect before retrying."
            ) from error
    finally:
        if created:
            os.unlink(temporary, dir_fd=directory)
        os.close(directory)


def save_vendor_state_atomically(api) -> None:
    timestamp = int(time.time() * 1000)
    write_private_json_atomically(api.auth_data_path, {**api.auth_data, "saveTime": timestamp})
    api.auth_data["saveTime"] = timestamp


async def connect_using_saved_login(adapter, api_factory: Callable) -> bool:
    adapter._connected = False
    adapter._api = None
    adapter._auth_data = None
    path = adapter._auth_manager.get_file_path()
    try:
        with open_private_json(path) as (state, fd, directory):
            validation = dict(state)
            validation.pop("_metadata", None)
            if not adapter._auth_manager.validate(validation):
                raise RuntimeError("Saved login is invalid; it was not removed.")
            api = api_factory(str(path), fd)
            actual = dict(api.auth_data)
            if "deviceId" not in state:
                actual.pop("deviceId", None)
            if actual != state:
                raise RuntimeError("Saved login changed during loading; it was not replaced.")
            opened = os.fstat(fd)
            try:
                current = os.stat(path.name, dir_fd=directory, follow_symlinks=False)
            except FileNotFoundError as error:
                raise RuntimeError("Saved login changed during loading; it was not replaced.") from error
            if (opened.st_dev, opened.st_ino) != (current.st_dev, current.st_ino):
                raise RuntimeError("Saved login changed during loading; it was not replaced.")
    except (FileNotFoundError, json.JSONDecodeError, ValueError) as error:
        raise RuntimeError("Saved login is unavailable or invalid; it was not removed.") from error
    if not api.available:
        raise RuntimeError("Cannot verify saved login; it was not removed or replaced.")
    adapter._api = api
    adapter._auth_data = api.auth_data
    adapter._connected = True
    return True


class DeviceSpecCache:
    def __init__(self) -> None:
        self._lock = threading.Lock()

    def load(self, spec_type: str, directory: Path, *, expected_version, fetch: Callable) -> dict:
        if (
            not isinstance(spec_type, str) or len(spec_type) > 200
            or not re.fullmatch(r"[A-Za-z0-9._:-]+", spec_type)
        ):
            raise ValueError("Invalid device specification type.")
        target = Path(directory) / f"{spec_type.replace(':', '_')}.json"
        with self._lock:
            try:
                with open_private_json(target, maximum=4 * 1024 * 1024) as (cached, _fd, _directory):
                    if cached.get("version") == expected_version and cached.get("spec_type") == spec_type:
                        return cached
            except FileNotFoundError:
                pass
            result = fetch(spec_type)
            if (
                not isinstance(result, dict) or result.get("version") != expected_version
                or result.get("spec_type") != spec_type
            ):
                raise ValueError("The retrieved device specification does not match the request.")
            write_private_json_atomically(target, result)
            return result
