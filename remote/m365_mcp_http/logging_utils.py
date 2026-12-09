"""Emit useful diagnostics without logging backend data or credentials."""

import logging
import os
import stat
import sys
from pathlib import Path

from .private_state import private_directory_fd

_SAFE_MESSAGES = frozenset({
    "Backend initialization failed: %s",
    "An MCP session reached its lifetime limit.",
    "An HTTP request exceeded the gateway deadline.",
    "Rejected an unbound or invalid backend confirmation.",
    "Backend operation was interrupted; its outcome is unknown.",
    "Backend operation failed with an unknown outcome: %s",
    "Backend did not stop in time; its outcome is unknown.",
    "Rejected an unexpected backend confirmation.",
    "Rejected an unsupported backend confirmation schema.",
    "%s backend request was interrupted; its outcome may be unknown.",
    "%s backend request failed: %s",
    "%s caller disconnected; the started operation is still tracked.",
    "%s request timed out; its outcome is unknown.",
    "%s request failed with an unknown outcome: %s",
    "Backend work is still running; its outcome may be unknown.",
    "M365 backend emitted diagnostics; details were withheld.",
    "M365 diagnostic stream did not close in time.",
    "Service startup failed: %s",
})
_SAFE_VALUES = frozenset({
    "m365", "ValueError", "TypeError", "PermissionError",
    "FileNotFoundError", "OSError", "RuntimeError", "TimeoutError",
    "ConnectionError", "ExceptionGroup",
})


class SafeLogFormatter(logging.Formatter):
    def format(self, record):
        if (
            record.name.startswith("m365_mcp_http.")
            and isinstance(record.msg, str) and record.msg in _SAFE_MESSAGES
        ):
            args = record.args if isinstance(record.args, tuple) else ()
            category = record.msg
            for value in args:
                safe = value if isinstance(value, str) and value in _SAFE_VALUES else "<redacted>"
                category = category.replace("%s", safe, 1)
            category = category.replace("%s", "<redacted>")
        elif record.name == "mcp.server.streamable_http_manager":
            category = "MCP session diagnostic"
        elif record.name == "mcp.server.transport_security":
            category = "MCP transport security diagnostic"
        else:
            category = "Diagnostic details withheld"
        return f"{record.levelname} {record.name}: {category}"


class _OwnedStreamHandler(logging.StreamHandler):
    def close(self):
        try:
            self.flush()
            self.stream.close()
        finally:
            super().close()


def configure_logging(*, log_dir: Path | None = None, level: str = "WARNING") -> Path | None:
    numeric_level = logging.getLevelNamesMapping().get(level.upper())
    if not isinstance(numeric_level, int):
        raise ValueError("The configured log level is invalid.")
    if log_dir is not None:
        log_dir = Path(log_dir)
        if not log_dir.is_absolute() or ".." in log_dir.parts:
            raise ValueError("The log directory must be an absolute path without parent traversal.")
    formatter = SafeLogFormatter()
    stream_handler = logging.StreamHandler(sys.stderr)
    stream_handler.setFormatter(formatter)
    handlers: list[logging.Handler] = [stream_handler]
    log_path = None
    if log_dir is not None:
        directory = private_directory_fd(log_dir)
        try:
            fd = os.open(
                "run.log", os.O_WRONLY | os.O_APPEND | os.O_CREAT | os.O_NOFOLLOW | os.O_CLOEXEC,
                0o600, dir_fd=directory,
            )
        finally:
            os.close(directory)
        try:
            info = os.fstat(fd)
            if (
                not stat.S_ISREG(info.st_mode) or info.st_uid != os.getuid()
                or info.st_nlink != 1 or stat.S_IMODE(info.st_mode) & 0o077
            ):
                raise PermissionError("The log file must be private and owned by this user.")
            file = os.fdopen(fd, "a", encoding="utf-8", buffering=1)
        except BaseException:
            os.close(fd)
            raise
        file_handler = _OwnedStreamHandler(file)
        file_handler.setFormatter(formatter)
        handlers.append(file_handler)
        log_path = log_dir / "run.log"
    logging.basicConfig(level=numeric_level, handlers=handlers, force=True)
    return log_path