"""Local M365 STDIO backend connection for the authenticated HTTP server."""

import asyncio
import contextlib
import logging
import os
from pathlib import Path

import mcp.types as types
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

from .routing import GatewaySession, M365_BACKEND_TIMEOUT

_LOG = logging.getLogger(__name__)


@contextlib.asynccontextmanager
async def redacted_backend_stderr():
    read_fd, write_fd = os.pipe()
    reader_file = os.fdopen(read_fd, "rb", buffering=0)
    writer_file = os.fdopen(write_fd, "w", encoding="utf-8", buffering=1)
    reader = asyncio.StreamReader()
    try:
        transport, _ = await asyncio.get_running_loop().connect_read_pipe(
            lambda: asyncio.StreamReaderProtocol(reader), reader_file,
        )
    except BaseException:
        reader_file.close()
        writer_file.close()
        raise

    async def consume():
        reported = False
        while await reader.read(4096):
            if not reported:
                _LOG.warning("M365 backend emitted diagnostics; details were withheld.")
                reported = True

    task = asyncio.create_task(consume())
    try:
        yield writer_file
    finally:
        writer_file.close()
        try:
            async with asyncio.timeout(2):
                await asyncio.shield(task)
        except TimeoutError:
            _LOG.error("M365 diagnostic stream did not close in time.")
            task.cancel()
            await asyncio.gather(task, return_exceptions=True)
        finally:
            transport.close()


@contextlib.asynccontextmanager
async def backend_session(
    *, m365_app: Path, m365_env: dict[str, str],
    approval_ttl: float = 90, response_wait: float = 1,
    stdio_parameters: StdioServerParameters | None = None,
):
    if not m365_app.is_absolute():
        raise ValueError("The M365 app path must be absolute.")
    launcher = Path(__file__).with_name("m365_backend.mjs")
    params = stdio_parameters or StdioServerParameters(
        command="/opt/homebrew/bin/node", args=[str(launcher)], cwd=m365_app,
        env={**m365_env, "M365_APP_DIR": str(m365_app)},
    )
    state: GatewaySession | None = None

    async def elicit(context, requested):
        if state is None:
            return types.ElicitResult(action="cancel")
        return await state.elicit(context, requested)

    async with contextlib.AsyncExitStack() as stack:
        stderr = await stack.enter_async_context(redacted_backend_stderr())
        read, write = await stack.enter_async_context(stdio_client(params, errlog=stderr))
        m365 = await stack.enter_async_context(
            ClientSession(
                read, write, read_timeout_seconds=None,
                elicitation_callback=elicit,
            )
        )
        async with asyncio.timeout(M365_BACKEND_TIMEOUT.total_seconds()):
            await m365.initialize()
        state = GatewaySession(m365, approval_ttl=approval_ttl, response_wait=response_wait)
        await state.initialize()
        try:
            yield state
        finally:
            await state.close()