import asyncio
import contextlib
import json
import socket
import time
import unittest

import httpx
import mcp.types as types
import uvicorn
from mcp import ClientSession, McpError
from mcp.client.streamable_http import streamable_http_client

from m365_mcp_http.gateway import create_gateway
from m365_mcp_http.routing import CORRELATION_FIELD, GatewaySession


def object_schema(properties=None, required=None):
    return {
        "type": "object", "properties": properties or {}, "required": required or [],
        "additionalProperties": False,
    }


class FakeM365Backend:
    def __init__(self):
        self.gateway = None
        self.effects = []
        self.stage_release = None

    async def list_tools(self):
        return types.ListToolsResult(tools=[
            types.Tool(
                name="onedrive_download_to_file", description="Download a local file.",
                inputSchema=object_schema(
                    {"itemId": {"type": "string"}, "saveAs": {"type": "string"}},
                    ["itemId", "saveAs"],
                ),
            ),
            types.Tool(name="mail_list_messages", inputSchema=object_schema()),
        ])

    async def call_tool(self, name, arguments, *, meta=None, read_timeout_seconds=None):
        if name == "onedrive_download_to_file":
            if self.stage_release is not None:
                await self.stage_release.wait()
            params = types.ElicitRequestFormParams(
                mode="form", message=f"Download as {arguments['saveAs']}",
                requestedSchema={
                    "type": "object", "properties": {"approve": {"type": "boolean"}},
                    "required": ["approve"],
                },
                _meta={CORRELATION_FIELD: meta[CORRELATION_FIELD]},
            )
            decision = await self.gateway.elicit(None, params)
            if decision.action == "accept":
                self.effects.append(arguments["saveAs"])
                return types.CallToolResult(content=[types.TextContent(type="text", text="saved")])
            return types.CallToolResult(
                isError=True, content=[types.TextContent(type="text", text="declined")],
            )
        return types.CallToolResult(content=[types.TextContent(type="text", text="ok")])


class FixtureVerifier:
    issuer = "https://fixture.cloudflareaccess.com"
    audience = "fixture-audience"

    async def verify(self, token):
        if token != "fixture-token":
            return None
        return {
            "iss": self.issuer, "aud": self.audience, "sub": "fixture-user",
            "email": "user@fixture.invalid", "exp": int(time.time()) + 60,
        }


class GatewayHTTPFixture:
    async def asyncSetUp(self):
        self.instances = []
        self.listener = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        self.listener.bind(("127.0.0.1", 0))
        self.listener.listen(32)
        port = self.listener.getsockname()[1]
        self.url = f"http://127.0.0.1:{port}/M365MCP"

        @contextlib.asynccontextmanager
        async def session_factory():
            m365 = FakeM365Backend()
            state = GatewaySession(m365, approval_ttl=0.2, response_wait=0.1, direct_timeout=0.05)
            m365.gateway = state
            await state.initialize()
            self.instances.append((state, m365))
            try:
                yield state
            finally:
                await state.close()

        app = create_gateway(
            FixtureVerifier(), session_factory,
            allowed_hosts=(f"127.0.0.1:{port}",), allowed_origins=(),
            session_idle=10, backend_start_timeout=0.1, http_timeout=3,
        )
        self.server = uvicorn.Server(uvicorn.Config(
            app, log_level="critical", access_log=False, lifespan="on",
        ))
        self.server_task = asyncio.create_task(self.server.serve(sockets=[self.listener]))
        async with asyncio.timeout(5):
            while not self.server.started:
                if self.server_task.done():
                    await self.server_task
                    raise RuntimeError("The test server did not start.")
                await asyncio.sleep(0.01)

    async def asyncTearDown(self):
        self.server.should_exit = True
        try:
            await asyncio.wait_for(self.server_task, 5)
        finally:
            self.listener.close()

    @contextlib.asynccontextmanager
    async def client(self):
        async with httpx.AsyncClient(
            headers={"Cf-Access-Jwt-Assertion": "fixture-token"}, timeout=5, trust_env=False,
        ) as http:
            async with streamable_http_client(self.url, http_client=http) as (read, write, _get_id):
                async with ClientSession(read, write) as client:
                    await client.initialize()
                    yield client

    @staticmethod
    def unpack(result):
        return json.loads(result.content[0].text)


class GatewayHTTPTests(GatewayHTTPFixture, unittest.IsolatedAsyncioTestCase):
    async def test_unauthenticated_request_returns_401(self):
        async with httpx.AsyncClient(trust_env=False) as http:
            denied = await http.post(self.url, json={})
            self.assertEqual(denied.status_code, 401)
            self.assertEqual(denied.headers["cache-control"], "no-store")

    async def test_m365_only_tool_list_and_staged_continuation(self):
        async with self.client() as client:
            names = {tool.name for tool in (await client.list_tools()).tools}
            self.assertIn("m365_onedrive_download_to_file", names)
            self.assertIn("m365_onedrive_download_to_file_continue", names)
            self.assertIn("m365_operation_status", names)
            self.assertNotIn("mijia_ping", names)
            with self.assertRaises(McpError):
                await client.list_resources()
            prepared = self.unpack(await client.call_tool(
                "m365_onedrive_download_to_file", {"itemId": "fixture", "saveAs": "fixture.txt"},
            ))
            self.assertEqual(prepared["status"], "needs_confirmation")
            self.assertEqual(self.instances[-1][1].effects, [])
            finished = await client.call_tool(prepared["continue_tool"], prepared["confirmation"])
            self.assertEqual(self.unpack(finished)["status"], "finished")
            self.assertEqual(self.instances[-1][1].effects, ["fixture.txt"])