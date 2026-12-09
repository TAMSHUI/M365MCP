import contextlib
import json
import logging
import os
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from m365_mcp_http.__main__ import preflight
from m365_mcp_http.config import (
    DEFAULT_JWT_LEEWAY,
    DEFAULT_MAX_SESSIONS,
    DEFAULT_SESSION_IDLE,
    GatewayConfig,
)
from m365_mcp_http.gateway import create_gateway
from m365_mcp_http.logging_utils import SafeLogFormatter, configure_logging
from m365_mcp_http.private_state import create_private_json_once
from m365_mcp_http.runtime import redacted_backend_stderr


def fixture():
    return {
        "issuer": "https://fixture.cloudflareaccess.com",
        "audience": "fixture-audience",
        "email": "user@fixture.invalid",
        "public_host": "mcp.fixture.invalid",
        "port": 3000,
        "m365_app": "/fixture/m365/app",
        "m365_state_dir": "/fixture/m365/cache",
        "m365_download_dir": "/fixture/m365/downloads",
        "m365_client_id": "00000000-0000-4000-8000-000000000001",
        "m365_allow_write": True,
        "m365_allow_external_send": False,
    }


class ConfigTests(unittest.TestCase):
    def test_strict_config_propagates_m365_state_and_flags(self):
        config = GatewayConfig.from_mapping(fixture())
        self.assertEqual(config.m365_environment(), {
            "CLIENT_ID": fixture()["m365_client_id"],
            "M365_STATE_DIR": "/fixture/m365/cache",
            "M365_DOWNLOAD_DIR": "/fixture/m365/downloads",
            "M365_ALLOW_WRITE": "true", "M365_ALLOW_EXTERNAL_SEND": "false",
            "M365_ALLOW_NONPUBLIC_DOWNLOADS": "true",
            "M365_CALENDAR_TIMEZONE": "Asia/Shanghai",
        })
        self.assertEqual(config.session_idle, DEFAULT_SESSION_IDLE)
        self.assertIsNone(config.session_lifetime)
        self.assertEqual(config.max_sessions, DEFAULT_MAX_SESSIONS)
        self.assertEqual(config.jwt_leeway, DEFAULT_JWT_LEEWAY)

    def test_session_and_jwt_lifetime_options_are_validated(self):
        configured = GatewayConfig.from_mapping(fixture() | {
            "session_idle": 14_400, "session_lifetime": 86_400,
            "max_sessions": 8, "jwt_leeway": 30,
        })
        self.assertEqual(configured.session_idle, 14_400.0)
        self.assertEqual(configured.session_lifetime, 86_400.0)
        self.assertEqual(configured.max_sessions, 8)
        self.assertEqual(configured.jwt_leeway, 30.0)
        omitted_lifetime = GatewayConfig.from_mapping(fixture() | {"session_lifetime": None})
        self.assertIsNone(omitted_lifetime.session_lifetime)
        for change in (
            {"session_idle": 0}, {"session_idle": -1}, {"session_idle": True},
            {"session_lifetime": 0}, {"session_lifetime": "3600"},
            {"max_sessions": 0}, {"max_sessions": True},
            {"jwt_leeway": -1}, {"jwt_leeway": 301}, {"jwt_leeway": True},
        ):
            with self.subTest(change=change), self.assertRaises(ValueError):
                GatewayConfig.from_mapping(fixture() | change)

    def test_create_gateway_defaults_match_agent_oriented_session_idle(self):
        self.assertEqual(DEFAULT_SESSION_IDLE, 28_800.0)
        self.assertEqual(DEFAULT_JWT_LEEWAY, 60.0)
        self.assertEqual(DEFAULT_MAX_SESSIONS, 12)

        class Verifier:
            async def verify(self, token):
                return None

        @contextlib.asynccontextmanager
        async def session_factory():
            yield object()

        create_gateway(
            Verifier(), session_factory,
            allowed_hosts=("127.0.0.1:3000",), allowed_origins=(),
        )

    def test_external_download_network_policy_is_validated_and_forwarded(self):
        for configured, expected in ((None, "true"), (True, "true"), (False, "false")):
            value = fixture()
            if configured is not None:
                value["m365_allow_nonpublic_downloads"] = configured
            with self.subTest(configured=configured):
                config = GatewayConfig.from_mapping(value)
                self.assertEqual(config.m365_environment()["M365_ALLOW_NONPUBLIC_DOWNLOADS"], expected)
        for invalid in ("true", 0, None):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                GatewayConfig.from_mapping(fixture() | {"m365_allow_nonpublic_downloads": invalid})

    def test_calendar_timezone_is_validated_and_forwarded(self):
        baseline = GatewayConfig.from_mapping(fixture())
        self.assertEqual(baseline.m365_environment()["M365_CALENDAR_TIMEZONE"], "Asia/Shanghai")
        settings = fixture() | {"m365_calendar_timezone": "America/New_York"}
        configured = GatewayConfig.from_mapping(settings)
        self.assertEqual(configured.m365_environment()["M365_CALENDAR_TIMEZONE"], "America/New_York")
        for invalid in ("", "Not/AZone", 'UTC"\r\nX-Injection: bad', 3):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                GatewayConfig.from_mapping(fixture() | {"m365_calendar_timezone": invalid})

    def test_optional_private_download_staging_is_validated_and_forwarded(self):
        baseline = GatewayConfig.from_mapping(fixture())
        self.assertNotIn("M365_DOWNLOAD_STAGING_DIR", baseline.m365_environment())
        settings = fixture() | {"m365_download_staging_dir": "/fixture/m365/cache/download-staging"}
        configured = GatewayConfig.from_mapping(settings)
        self.assertEqual(configured.m365_environment()["M365_DOWNLOAD_STAGING_DIR"], settings["m365_download_staging_dir"])
        for invalid in ("", "/", "relative", "/fixture/m365/downloads", "/fixture/m365/downloads/staging"):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                GatewayConfig.from_mapping(fixture() | {"m365_download_staging_dir": invalid})

    def test_preflight_validates_private_staging_and_resolved_destination(self):
        with tempfile.TemporaryDirectory(prefix="gateway-staging-") as root:
            root = Path(root)
            app, state, downloads, staging = (root / name for name in ("app", "state", "downloads", "staging"))
            for path in (state, downloads, staging, app / "dist"):
                path.mkdir(parents=True, mode=0o700)
            (app / "dist" / "tools.js").write_text("", encoding="utf-8")
            settings = fixture() | {
                "m365_app": str(app), "m365_state_dir": str(state),
                "m365_download_dir": str(downloads), "m365_download_staging_dir": str(staging),
            }
            with patch("m365_mcp_http.__main__.os.access", return_value=True):
                preflight(GatewayConfig.from_mapping(settings))
                staging.chmod(0o755)
                with self.assertRaises(PermissionError):
                    preflight(GatewayConfig.from_mapping(settings))
                staging.chmod(0o700)
                nested = downloads / "nested"
                nested.mkdir(mode=0o700)
                alias = root / "downloads-alias"
                alias.symlink_to(downloads)
                with self.assertRaisesRegex(ValueError, "outside"):
                    preflight(GatewayConfig.from_mapping(settings | {"m365_download_staging_dir": str(alias / "nested")}))
                with (
                    patch("m365_mcp_http.__main__.private_directory_fd", side_effect=[10, 11, 12]),
                    patch("m365_mcp_http.__main__.os.close"),
                    patch("m365_mcp_http.__main__.os.fstat", side_effect=[
                        SimpleNamespace(st_dev=1), SimpleNamespace(st_dev=2),
                    ]),
                ):
                    with self.assertRaisesRegex(ValueError, "same filesystem"):
                        preflight(GatewayConfig.from_mapping(settings))

    def test_config_must_be_private_and_not_symlinked(self):
        with tempfile.TemporaryDirectory(prefix="gateway-config-") as root:
            path = Path(root) / "config.json"
            path.write_text(json.dumps(fixture()), encoding="utf-8")
            path.chmod(0o600)
            self.assertEqual(GatewayConfig.load(path).port, 3000)
            path.chmod(0o644)
            with self.assertRaises(PermissionError):
                GatewayConfig.load(path)
            path.chmod(0o600)
            link = Path(root) / "link.json"
            link.symlink_to(path)
            with self.assertRaises(OSError):
                GatewayConfig.load(link)

    def test_config_creation_is_exclusive_and_private(self):
        with tempfile.TemporaryDirectory(prefix="gateway-config-") as root:
            path = Path(root) / "config.json"
            create_private_json_once(path, fixture())
            self.assertEqual(path.stat().st_mode & 0o777, 0o600)
            before = path.read_bytes()
            with self.assertRaises(FileExistsError):
                create_private_json_once(path, fixture() | {"port": 3001})
            self.assertEqual(path.read_bytes(), before)
            self.assertEqual([item.name for item in Path(root).iterdir()], ["config.json"])

    def test_rejects_bad_types_unexpected_fields_and_unsafe_addresses(self):
        changes = (
            {"unexpected": True},
            {"issuer": "https://fixture.cloudflareaccess.com.attacker.invalid"},
            {"issuer": "https://fixture.cloudflareaccess.com:443"},
            {"audience": "bad audience"},
            {"email": "USER@fixture.invalid"},
            {"public_host": "mcp.fixture.invalid:3000"},
            {"public_host": "*.fixture.invalid"},
            {"port": True},
            {"port": 0},
            {"m365_client_id": "not-a-uuid"},
            {"m365_state_dir": "/fixture/../other"},
            {"m365_download_dir": "/"},
            {"m365_allow_write": "true"},
            {"mijia_socket": "/fixture/socket"},
        )
        for change in changes:
            with self.subTest(change=change), self.assertRaises(ValueError):
                GatewayConfig.from_mapping(fixture() | change)

    def test_logging_withholds_credentials_and_foreign_error_details(self):
        formatter = SafeLogFormatter()
        gateway = logging.LogRecord(
            "m365_mcp_http.routing", logging.ERROR, __file__, 1,
            "%s backend request failed: %s", ("fixture-token", "private-detail"), None,
        )
        sdk = logging.LogRecord(
            "mcp.server.transport_security", logging.WARNING, __file__, 1,
            "Invalid Host header: fixture-token", (), None,
        )
        vendor = logging.LogRecord(
            "adapter.vendor", logging.ERROR, __file__, 1,
            "Failed to get fixture-token with private-detail", (), None,
        )
        for record in (gateway, sdk, vendor):
            result = formatter.format(record)
            self.assertNotIn("fixture-token", result)
            self.assertNotIn("private-detail", result)

    def test_log_file_rejects_unsafe_paths(self):
        for path in (Path("relative"), Path("/tmp/../unsafe")):
            with self.subTest(path=path), self.assertRaises(ValueError):
                configure_logging(log_dir=path)
        with tempfile.TemporaryDirectory(prefix="gateway-logs-") as root:
            directory = Path(root)
            target = directory / "target"
            target.write_text("unchanged", encoding="utf-8")
            (directory / "run.log").symlink_to(target)
            with self.assertRaises(OSError):
                configure_logging(log_dir=directory)
            self.assertEqual(target.read_text(), "unchanged")


class RedactedStderrTests(unittest.IsolatedAsyncioTestCase):
    async def test_stderr_is_consumed_without_recording_its_contents(self):
        with self.assertLogs("m365_mcp_http.runtime", level="WARNING") as captured:
            async with redacted_backend_stderr() as stream:
                os.write(stream.fileno(), b"fixture-token private-detail\n")
        self.assertIn("details were withheld", "\n".join(captured.output))
        self.assertNotIn("fixture-token", "\n".join(captured.output))
        self.assertNotIn("private-detail", "\n".join(captured.output))