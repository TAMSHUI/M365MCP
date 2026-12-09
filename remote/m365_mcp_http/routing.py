"""Per-session routing for the M365 MCP backend."""

import asyncio
import json
import logging
import secrets
from datetime import timedelta
from typing import Any

import jsonschema
import mcp.types as types
from referencing import Registry

from .approval import ApprovalUnavailable, NativeApprovalSession
from .policy import CANCEL_TOOL, M365_READ_ONLY, M365_STAGED, STATUS_TOOL, continuation_name, tools_for

_LOG = logging.getLogger(__name__)
CORRELATION_FIELD = "personal-gateway/call-correlation"
MAX_QUEUED_WRITES = 16
M365_BACKEND_TIMEOUT = timedelta(seconds=900)


def failure(message: str) -> types.CallToolResult:
    return types.CallToolResult(
        isError=True, content=[types.TextContent(type="text", text=message)],
    )


def _result(value: dict[str, Any]) -> types.CallToolResult:
    response = dict(value)
    if "result" in response and isinstance(response["result"], types.CallToolResult):
        response["result"] = response["result"].model_dump(by_alias=True, exclude_none=True)
    confirmation = response.get("confirmation")
    if confirmation is not None:
        response["continue_tool"] = continuation_name(confirmation["tool"])
    return types.CallToolResult(
        content=[types.TextContent(
            type="text", text=json.dumps(response, ensure_ascii=True, allow_nan=False),
        )],
    )


class GatewaySession:
    """Keep the M365 backend reference and pending operations within one MCP session."""

    def __init__(
        self, m365, *, approval_ttl: float = 90,
        response_wait: float = 1, direct_timeout: float = 120, close_grace: float = 3,
        write_wait_timeout: float = 25,
    ) -> None:
        self.clients = {"m365": m365}
        self.session = secrets.token_urlsafe(24)
        self.approval_ttl = approval_ttl
        self.response_wait = response_wait
        self.direct_timeout = direct_timeout
        self.close_grace = close_grace
        self.write_wait_timeout = write_wait_timeout
        self.principal: str | None = None
        self.approvals: NativeApprovalSession | None = None
        self.callback = None
        self.tools: list[types.Tool] = []
        self.routes: dict[str, tuple[str, str]] = {}
        self.validators: dict[str, Any] = {}
        self._active: dict[str, asyncio.Task] = {}
        self._active_reads: set[asyncio.Task] = set()
        self._m365_write_lock = asyncio.Lock()
        self._queued_writes: set[asyncio.Task] = set()
        self._quarantined: set[str] = set()
        self._closed = False

    async def initialize(self) -> None:
        async with asyncio.timeout(M365_BACKEND_TIMEOUT.total_seconds()):
            m365_tools = (await self.clients["m365"].list_tools()).tools
        self.tools, self.routes = tools_for(m365_tools)
        for tool in self.tools:
            validator = jsonschema.validators.validator_for(tool.inputSchema)
            validator.check_schema(tool.inputSchema)
            self.validators[tool.name] = validator(tool.inputSchema, registry=Registry())

    def bind(self, principal: str) -> None:
        if not isinstance(principal, str) or not principal:
            raise ApprovalUnavailable("An authenticated principal is required.")
        if self.principal is None:
            self.principal = principal
            self.approvals = NativeApprovalSession(
                principal, self.session, ttl=self.approval_ttl,
                response_wait=self.response_wait, close_grace=self.close_grace,
            )
        elif self.principal != principal:
            raise ApprovalUnavailable("The MCP session belongs to another principal.")

    async def elicit(self, _context, params) -> types.ElicitResult:
        if not isinstance(params, types.ElicitRequestFormParams) or self.callback is None:
            _LOG.warning("Rejected an unexpected backend confirmation.")
            return types.ElicitResult(action="cancel")
        schema = params.requestedSchema
        properties = schema.get("properties")
        if (
            schema.get("type") != "object" or not isinstance(properties, dict)
            or set(properties) != {"approve"}
            or not isinstance(properties["approve"], dict)
            or properties["approve"].get("type") != "boolean"
            or schema.get("required") != ["approve"]
        ):
            _LOG.warning("Rejected an unsupported backend confirmation schema.")
            return types.ElicitResult(action="cancel")
        correlation = params.meta.model_extra.get(CORRELATION_FIELD) if params.meta else None
        permitted = await self.callback(correlation, params.message)
        if permitted:
            return types.ElicitResult(action="accept", content={"approve": True})
        return types.ElicitResult(action="cancel")

    def _namespace_available(self, namespace: str, *, read_only: bool = False) -> str | None:
        if self._closed:
            return "The gateway session is closing; the operation was not started."
        if namespace in self._quarantined:
            return "A previous operation has an unknown outcome; check it before reconnecting."
        if namespace == "m365" and self.approvals is not None:
            if self.approvals.quarantined:
                return "A previous M365 operation has an unknown outcome; check it before reconnecting."
            if not read_only and self.approvals.busy:
                return "Another M365 operation is in progress; this operation was not started."
        active = self._active.get(namespace)
        if not read_only and active is not None and not active.done():
            return "Another operation is in progress; this operation was not started."
        return None

    def _track(self, namespace: str, task: asyncio.Task, *, read_only: bool = False) -> None:
        if read_only:
            self._active_reads.add(task)
        else:
            self._active[namespace] = task

        def finished(done: asyncio.Task) -> None:
            if read_only:
                self._active_reads.discard(done)
            elif self._active.get(namespace) is done:
                self._active.pop(namespace, None)
            if done.cancelled():
                _LOG.error("%s backend %s was interrupted.", namespace, "read" if read_only else "request")
            else:
                error = done.exception()
                if error is not None:
                    _LOG.error("%s backend request failed: %s", namespace, type(error).__name__)

        task.add_done_callback(finished)

    async def _acquire_m365_write(self) -> str | None:
        if self._closed:
            return "The gateway session is closing; the operation was not started."
        if len(self._queued_writes) >= MAX_QUEUED_WRITES:
            return "The M365 write queue is full; the operation was not started."
        current = asyncio.current_task()
        assert current is not None
        self._queued_writes.add(current)
        try:
            try:
                async with asyncio.timeout(self.write_wait_timeout):
                    await self._m365_write_lock.acquire()
            except TimeoutError:
                return "The M365 write queue timed out; the operation was not started."
        finally:
            self._queued_writes.discard(current)
        if self._closed:
            self._m365_write_lock.release()
            return "The gateway session is closing; the operation was not started."
        return None

    async def _direct(
        self, namespace: str, backend: str, arguments: dict, *, read_only: bool = False,
    ) -> types.CallToolResult:
        unavailable = self._namespace_available(namespace, read_only=read_only)
        if unavailable:
            return failure(unavailable)
        call = self.clients[namespace].call_tool(
            backend, arguments, meta={CORRELATION_FIELD: secrets.token_urlsafe(32)},
            read_timeout_seconds=M365_BACKEND_TIMEOUT,
        )
        task = asyncio.create_task(call)
        self._track(namespace, task, read_only=read_only)
        try:
            async with asyncio.timeout(self.direct_timeout):
                return await asyncio.shield(task)
        except asyncio.CancelledError:
            if not read_only:
                self._quarantined.add(namespace)
            _LOG.warning("%s caller disconnected; the started request is still tracked.", namespace)
            raise
        except TimeoutError:
            if read_only:
                _LOG.warning("%s read timed out.", namespace)
                return failure("The read timed out.")
            self._quarantined.add(namespace)
            _LOG.error("%s request timed out; its outcome is unknown.", namespace)
            return failure("The operation may have run; check the actual result before retrying.")
        except Exception as error:
            if read_only:
                _LOG.warning("%s read failed: %s", namespace, type(error).__name__)
                return failure("The backend read failed.")
            self._quarantined.add(namespace)
            _LOG.error("%s request failed with an unknown outcome: %s", namespace, type(error).__name__)
            return failure("The backend failed and the operation may have run; check before retrying.")

    async def call(self, principal: str, name: str, arguments: dict[str, Any]) -> types.CallToolResult:
        try:
            self.bind(principal)
        except ApprovalUnavailable as error:
            return failure(str(error))
        route = self.routes.get(name)
        if route is None:
            return failure("Unknown or disallowed tool; the operation was not started.")
        try:
            self.validators[name].validate(arguments)
        except jsonschema.ValidationError:
            return failure("Invalid tool arguments; the operation was not started.")
        approvals = self.approvals
        if approvals is None:
            return failure("The authenticated operation session is unavailable.")
        namespace, backend = route
        try:
            if name == STATUS_TOOL:
                return _result(approvals.status(principal, self.session, arguments["request"]))
            if name == CANCEL_TOOL:
                identifier = arguments["request"]
                approvals.cancel(principal, self.session, identifier)
                await approvals.wait(principal, self.session, identifier)
                return _result(approvals.status(principal, self.session, identifier))
            if namespace == "continue":
                if arguments["tool"] != backend:
                    return failure("The continuation tool does not match the operation.")
                identifier = arguments["request"]
                approvals.continue_operation(
                    principal, self.session, identifier, phase_number=arguments["phase"],
                    token=arguments["token"], tool=arguments["tool"],
                    arguments=arguments["arguments"], details=arguments["details"],
                )
                await approvals.wait(
                    principal, self.session, identifier, next_phase=arguments["phase"] + 1,
                )
                return _result(approvals.status(principal, self.session, identifier))
            if namespace == "m365" and backend in M365_STAGED:
                unavailable = await self._acquire_m365_write()
                if unavailable:
                    return failure(unavailable)
                deferred_release = False
                try:
                    unavailable = self._namespace_available(namespace)
                    if unavailable:
                        return failure(unavailable)

                    async def execute(frozen, correlation, callback):
                        self.callback = callback
                        try:
                            timeout = None if backend == "onedrive_upload_from_download" else M365_BACKEND_TIMEOUT
                            return await self.clients["m365"].call_tool(
                                backend, frozen, meta={CORRELATION_FIELD: correlation},
                                read_timeout_seconds=timeout,
                            )
                        finally:
                            self.callback = None

                    try:
                        return _result(await approvals.start(
                            principal, self.session, backend, arguments, execute,
                        ))
                    finally:
                        task = approvals.active_task
                        if task is not None and not task.done():
                            task.add_done_callback(lambda _task: self._m365_write_lock.release())
                            deferred_release = True
                finally:
                    if not deferred_release:
                        self._m365_write_lock.release()
            if namespace == "m365" and backend not in M365_READ_ONLY:
                unavailable = await self._acquire_m365_write()
                if unavailable:
                    return failure(unavailable)
                try:
                    return await self._direct(namespace, backend, arguments)
                finally:
                    self._m365_write_lock.release()
            return await self._direct(
                namespace, backend, arguments,
                read_only=namespace == "m365" and backend in M365_READ_ONLY,
            )
        except ApprovalUnavailable as error:
            return failure(str(error))

    async def close(self) -> None:
        if self._closed:
            return
        self._closed = True
        queued = tuple(self._queued_writes)
        for task in queued:
            task.cancel()
        if queued:
            await asyncio.gather(*queued, return_exceptions=True)
        if self.approvals is not None:
            await self.approvals.close()
        active = [*self._active.values(), *self._active_reads]
        if active:
            try:
                async with asyncio.timeout(self.close_grace):
                    await asyncio.shield(asyncio.gather(*active, return_exceptions=True))
            except TimeoutError:
                _LOG.error("Backend work is still running; its outcome may be unknown.")