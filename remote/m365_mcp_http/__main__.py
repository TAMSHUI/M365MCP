"""Start the loopback-only M365 HTTP MCP server after reading its private configuration."""

import argparse
import asyncio
import contextlib
import logging
import os
from pathlib import Path

import httpx
import uvicorn

from .access import CloudflareAccessVerifier
from .config import GatewayConfig
from .gateway import create_gateway
from .logging_utils import configure_logging
from .private_state import private_directory_fd
from .runtime import backend_session

_LOG = logging.getLogger("m365_mcp_http.startup")


def preflight(config: GatewayConfig) -> None:
    if not (config.m365_app / "dist" / "tools.js").is_file():
        raise ValueError("The configured M365 app is not built.")
    if not os.access("/opt/homebrew/bin/node", os.X_OK):
        raise ValueError("The configured shared Node runtime is unavailable.")
    state_fd = private_directory_fd(config.m365_state_dir)
    os.close(state_fd)
    download_fd = private_directory_fd(config.m365_download_dir)
    try:
        if config.m365_download_staging_dir is not None:
            staging_fd = private_directory_fd(config.m365_download_staging_dir)
            try:
                if os.fstat(download_fd).st_dev != os.fstat(staging_fd).st_dev:
                    raise ValueError("The M365 staging and download directories must be on the same filesystem.")
                if config.m365_download_staging_dir.resolve().is_relative_to(config.m365_download_dir.resolve()):
                    raise ValueError("The M365 staging directory must be outside the download directory.")
            finally:
                os.close(staging_fd)
    finally:
        os.close(download_fd)


async def run(config: GatewayConfig) -> None:
    preflight(config)
    async with httpx.AsyncClient(
        timeout=httpx.Timeout(10, connect=5), follow_redirects=False, trust_env=False,
    ) as client:
        verifier = CloudflareAccessVerifier(
            issuer=config.issuer, audience=config.audience, email=config.email, client=client,
            leeway=config.jwt_leeway,
        )

        @contextlib.asynccontextmanager
        async def make_session():
            async with backend_session(
                m365_app=config.m365_app, m365_env=config.m365_environment(),
            ) as state:
                yield state

        app = create_gateway(
            verifier, make_session,
            allowed_hosts=(config.public_host, f"127.0.0.1:{config.port}"),
            allowed_origins=("https://claude.ai",),
            max_sessions=config.max_sessions,
            session_idle=config.session_idle,
            session_lifetime=config.session_lifetime,
        )
        server = uvicorn.Server(uvicorn.Config(
            app, host="127.0.0.1", port=config.port, workers=1, access_log=False,
            log_config=None, log_level="warning", limit_concurrency=24,
            timeout_keep_alive=5, timeout_graceful_shutdown=300,
        ))
        await server.serve()


def main() -> None:
    parser = argparse.ArgumentParser(description="Run the authenticated M365 HTTP MCP server.")
    parser.add_argument("--config", type=Path, required=True)
    parser.add_argument("--log-dir", type=Path)
    arguments = parser.parse_args()
    os.umask(0o077)
    configure_logging(log_dir=arguments.log_dir)
    try:
        config = GatewayConfig.load(arguments.config)
        asyncio.run(run(config))
    except Exception as error:
        _LOG.error("Service startup failed: %s", type(error).__name__)
        raise SystemExit(1) from None


if __name__ == "__main__":
    main()