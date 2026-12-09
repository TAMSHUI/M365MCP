"""Strict, private configuration for the M365 HTTP MCP server."""

import math
import re
import uuid
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urlsplit
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

from .private_state import open_private_json

DEFAULT_SESSION_IDLE = 28_800.0  # 8 hours without in-flight HTTP
DEFAULT_MAX_SESSIONS = 12
DEFAULT_JWT_LEEWAY = 60.0


@dataclass(frozen=True)
class GatewayConfig:
    issuer: str
    audience: str
    email: str
    public_host: str
    port: int
    m365_app: Path
    m365_state_dir: Path
    m365_download_dir: Path
    m365_download_staging_dir: Path | None
    m365_client_id: str
    m365_allow_write: bool
    m365_allow_external_send: bool
    m365_allow_nonpublic_downloads: bool
    m365_calendar_timezone: str
    session_idle: float
    session_lifetime: float | None
    max_sessions: int
    jwt_leeway: float

    @classmethod
    def load(cls, path: Path) -> "GatewayConfig":
        if not path.is_absolute():
            raise ValueError("The gateway configuration path must be absolute.")
        with open_private_json(path, maximum=16384) as (value, _fd, _directory):
            return cls.from_mapping(value)

    @classmethod
    def from_mapping(cls, value: dict) -> "GatewayConfig":
        required = {
            "issuer", "audience", "email", "public_host", "port",
            "m365_app", "m365_state_dir", "m365_download_dir", "m365_client_id",
            "m365_allow_write", "m365_allow_external_send",
        }
        optional = {
            "m365_allow_nonpublic_downloads", "m365_download_staging_dir", "m365_calendar_timezone",
            "session_idle", "session_lifetime", "max_sessions", "jwt_leeway",
        }
        if not isinstance(value, dict) or not required.issubset(value) or set(value) - required - optional:
            raise ValueError("The gateway configuration has missing or unexpected fields.")

        def nonempty(name: str, maximum: int = 1024) -> str:
            text = value[name]
            if (
                not isinstance(text, str) or not text or len(text) > maximum
                or text != text.strip() or any(ord(char) < 32 or ord(char) == 127 for char in text)
            ):
                raise ValueError(f"{name} must be a non-empty configuration string.")
            return text

        def directory(name: str) -> Path:
            result = Path(nonempty(name))
            if not result.is_absolute() or ".." in result.parts or result == Path(result.anchor):
                raise ValueError(f"{name} must be an absolute non-root path without parent traversal.")
            return result

        issuer = nonempty("issuer", 255)
        parsed_issuer = urlsplit(issuer)
        if (
            parsed_issuer.scheme != "https" or not parsed_issuer.hostname
            or not re.fullmatch(
                r"[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.cloudflareaccess\.com",
                parsed_issuer.hostname,
            )
            or parsed_issuer.netloc != parsed_issuer.hostname
            or parsed_issuer.path not in ("", "/") or parsed_issuer.query or parsed_issuer.fragment
        ):
            raise ValueError("issuer must be a Cloudflare Access team origin.")
        audience = nonempty("audience", 256)
        if not re.fullmatch(r"[A-Za-z0-9_-]+", audience):
            raise ValueError("audience must be a Cloudflare Access application audience.")
        email = nonempty("email", 254)
        if email != email.lower() or not re.fullmatch(r"[^@\s]+@[^@\s]+", email):
            raise ValueError("email must be the lower-case authorized email address.")
        public_host = nonempty("public_host", 253)
        if (
            not re.fullmatch(r"[a-z0-9](?:[a-z0-9.-]*[a-z0-9])?", public_host)
            or "." not in public_host or ".." in public_host
        ):
            raise ValueError("public_host must be a lower-case public DNS hostname.")
        port = value["port"]
        if isinstance(port, bool) or not isinstance(port, int) or not 1 <= port <= 65535:
            raise ValueError("port must be a valid TCP port.")
        client_id = nonempty("m365_client_id", 36)
        try:
            if str(uuid.UUID(client_id)) != client_id:
                raise ValueError
        except ValueError:
            raise ValueError("m365_client_id must be a canonical UUID.") from None
        for flag in ("m365_allow_write", "m365_allow_external_send"):
            if not isinstance(value[flag], bool):
                raise ValueError(f"{flag} must be a boolean.")
        allow_nonpublic = value.get("m365_allow_nonpublic_downloads", True)
        if not isinstance(allow_nonpublic, bool):
            raise ValueError("m365_allow_nonpublic_downloads must be a boolean.")
        calendar_timezone = value.get("m365_calendar_timezone", "Asia/Shanghai")
        if (
            not isinstance(calendar_timezone, str) or len(calendar_timezone) > 128
            or not re.fullmatch(r"[A-Za-z0-9._+-]+(?:/[A-Za-z0-9._+-]+)*", calendar_timezone)
        ):
            raise ValueError("m365_calendar_timezone must be a valid IANA timezone.")
        try:
            ZoneInfo(calendar_timezone)
        except (ZoneInfoNotFoundError, ValueError):
            raise ValueError("m365_calendar_timezone must be a valid IANA timezone.") from None
        download_dir = directory("m365_download_dir")
        staging_dir = directory("m365_download_staging_dir") if "m365_download_staging_dir" in value else None
        if staging_dir is not None and staging_dir.is_relative_to(download_dir):
            raise ValueError("m365_download_staging_dir must be outside m365_download_dir.")

        def positive_duration(name: str, raw, *, allow_none: bool = False) -> float | None:
            if raw is None:
                if allow_none:
                    return None
                raise ValueError(f"{name} must be a positive duration in seconds.")
            if isinstance(raw, bool) or not isinstance(raw, (int, float)) or not math.isfinite(raw) or raw <= 0:
                raise ValueError(f"{name} must be a positive duration in seconds.")
            return float(raw)

        session_idle = positive_duration(
            "session_idle", value.get("session_idle", DEFAULT_SESSION_IDLE),
        )
        session_lifetime = positive_duration(
            "session_lifetime", value["session_lifetime"] if "session_lifetime" in value else None,
            allow_none=True,
        )
        max_sessions = value.get("max_sessions", DEFAULT_MAX_SESSIONS)
        if isinstance(max_sessions, bool) or not isinstance(max_sessions, int) or max_sessions < 1:
            raise ValueError("max_sessions must be a positive integer.")
        jwt_leeway = value.get("jwt_leeway", DEFAULT_JWT_LEEWAY)
        if (
            isinstance(jwt_leeway, bool) or not isinstance(jwt_leeway, (int, float))
            or not math.isfinite(jwt_leeway) or jwt_leeway < 0 or jwt_leeway > 300
        ):
            raise ValueError("jwt_leeway must be a non-negative duration of at most 300 seconds.")

        return cls(
            issuer=issuer.rstrip("/"), audience=audience, email=email, public_host=public_host,
            port=port, m365_app=directory("m365_app"),
            m365_state_dir=directory("m365_state_dir"),
            m365_download_dir=download_dir, m365_download_staging_dir=staging_dir,
            m365_client_id=client_id,
            m365_allow_write=value["m365_allow_write"],
            m365_allow_external_send=value["m365_allow_external_send"],
            m365_allow_nonpublic_downloads=allow_nonpublic,
            m365_calendar_timezone=calendar_timezone,
            session_idle=session_idle, session_lifetime=session_lifetime,
            max_sessions=max_sessions, jwt_leeway=float(jwt_leeway),
        )

    def m365_environment(self) -> dict[str, str]:
        environment = {
            "CLIENT_ID": self.m365_client_id,
            "M365_STATE_DIR": str(self.m365_state_dir),
            "M365_DOWNLOAD_DIR": str(self.m365_download_dir),
            "M365_ALLOW_WRITE": str(self.m365_allow_write).lower(),
            "M365_ALLOW_EXTERNAL_SEND": str(self.m365_allow_external_send).lower(),
            "M365_ALLOW_NONPUBLIC_DOWNLOADS": str(self.m365_allow_nonpublic_downloads).lower(),
            "M365_CALENDAR_TIMEZONE": self.m365_calendar_timezone,
        }
        if self.m365_download_staging_dir is not None:
            environment["M365_DOWNLOAD_STAGING_DIR"] = str(self.m365_download_staging_dir)
        return environment