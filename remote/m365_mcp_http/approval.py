"""Bind a backend confirmation to a Claude-authorized continuation call."""

import asyncio
import json
import logging
import math
import secrets
from collections import OrderedDict
from dataclasses import dataclass
from typing import Any, Awaitable, Callable

_LOG = logging.getLogger(__name__)
_MAX_ARGUMENT_BYTES = 65536
_MAX_MESSAGE_BYTES = 16384
_MAX_JSON_NODES = 10000

ApprovalCallback = Callable[[str, str], Awaitable[bool]]
BackendCall = Callable[[dict[str, Any], str, ApprovalCallback], Awaitable[Any]]


class ApprovalUnavailable(RuntimeError):
    """A request or confirmation cannot safely be continued."""


def _arguments_json(arguments: dict[str, Any]) -> str:
    if not isinstance(arguments, dict):
        raise ValueError("Operation arguments must be a JSON object.")
    pending: list[Any] = [arguments]
    nodes = 0
    while pending:
        value = pending.pop()
        nodes += 1
        if nodes > _MAX_JSON_NODES:
            raise ValueError("Operation arguments are too complex.")
        if isinstance(value, dict):
            if any(not isinstance(key, str) for key in value):
                raise ValueError("Operation argument keys must be strings.")
            pending.extend(value.values())
        elif isinstance(value, list):
            pending.extend(value)
        elif value is not None and type(value) not in (str, int, float, bool):
            raise ValueError("Operation arguments must contain only JSON values.")
    try:
        encoded = json.dumps(arguments, sort_keys=True, ensure_ascii=True, allow_nan=False)
    except (TypeError, ValueError, RecursionError) as error:
        raise ValueError("Operation arguments are not valid JSON.") from error
    if len(encoded.encode("utf-8")) > _MAX_ARGUMENT_BYTES:
        raise ValueError("Operation arguments exceed the size limit.")
    return encoded


@dataclass(frozen=True)
class _Action:
    principal: str
    session: str
    backend_epoch: str
    tool: str
    arguments_json: str


@dataclass
class _Phase:
    number: int
    details: str
    token: str
    deadline: float
    decision: asyncio.Future[bool]
    state: str = "pending"


@dataclass
class _Operation:
    identifier: str
    correlation: str
    action: _Action
    state: str = "running"
    phase: _Phase | None = None
    sequence: int = 0
    task: asyncio.Task[None] | None = None
    result: Any = None
    cancel_requested: bool = False


class NativeApprovalSession:
    """Keep one backend call alive while its host-authorized phases continue.

    The continuation is an ordinary MCP tool call. Its authorization comes
    from the trusted client's tool-permission setting, not from its token.
    """

    def __init__(
        self, principal: str, session: str, *, ttl: float = 90,
        response_wait: float = 1, close_grace: float = 2, history_limit: int = 32,
    ) -> None:
        if (
            not isinstance(principal, str) or not principal
            or not isinstance(session, str) or not session
            or any(
                isinstance(value, bool) or not isinstance(value, (int, float))
                or not math.isfinite(value) or value <= 0
                for value in (ttl, response_wait, close_grace)
            )
            or isinstance(history_limit, bool) or not isinstance(history_limit, int)
            or history_limit < 1
        ):
            raise ValueError("A principal, session and positive limits are required.")
        self.principal = principal
        self.session = session
        self.backend_epoch = secrets.token_urlsafe(24)
        self.ttl = ttl
        self.response_wait = response_wait
        self.close_grace = close_grace
        self.history_limit = history_limit
        self._active: _Operation | None = None
        self._operations: OrderedDict[str, _Operation] = OrderedDict()
        self._changed = asyncio.Event()
        self._closed_event = asyncio.Event()
        self._closed = False
        self._quarantined = False

    def _notify(self) -> None:
        previous = self._changed
        self._changed = asyncio.Event()
        previous.set()

    @property
    def busy(self) -> bool:
        return self._active is not None and self._active.state == "running"

    @property
    def quarantined(self) -> bool:
        return self._quarantined

    @property
    def active_task(self) -> asyncio.Task[None] | None:
        return self._active.task if self._active is not None else None

    def _owner(self, principal: str, session: str) -> None:
        if principal != self.principal or session != self.session:
            raise ApprovalUnavailable("The operation is unavailable in this session.")

    def _get(self, principal: str, session: str, identifier: str) -> _Operation:
        self._owner(principal, session)
        if not isinstance(identifier, str):
            raise ApprovalUnavailable("The operation is unavailable in this session.")
        operation = self._operations.get(identifier)
        if operation is None:
            raise ApprovalUnavailable("The operation is unavailable in this session.")
        return operation

    def _expire(self, phase: _Phase) -> None:
        if phase.state == "pending":
            phase.state = "expired"
            phase.token = ""
            if not phase.decision.done():
                phase.decision.set_result(False)
            self._notify()

    async def start(
        self, principal: str, session: str, tool: str, arguments: dict[str, Any],
        execute: BackendCall,
    ) -> dict[str, Any]:
        self._owner(principal, session)
        if self._closed or self._quarantined:
            raise ApprovalUnavailable("The backend session is unavailable or quarantined.")
        if self._active is not None and self._active.state == "running":
            raise ApprovalUnavailable("Another operation is in progress.")
        if not isinstance(tool, str) or not tool:
            raise ValueError("An operation name is required.")
        encoded = _arguments_json(arguments)
        action = _Action(principal, session, self.backend_epoch, tool, encoded)
        operation = _Operation(secrets.token_urlsafe(24), secrets.token_urlsafe(32), action)
        self._active = operation
        self._operations[operation.identifier] = operation
        while len(self._operations) > self.history_limit:
            self._operations.popitem(last=False)

        async def approval(correlation: str, details: str) -> bool:
            if (
                self._active is not operation or self._closed or operation.cancel_requested
                or not isinstance(correlation, str) or not correlation.isascii()
                or not secrets.compare_digest(correlation, operation.correlation)
                or not isinstance(details, str) or not details
                or len(details.encode("utf-8")) > _MAX_MESSAGE_BYTES
                or (operation.phase is not None and operation.phase.state == "pending")
            ):
                _LOG.warning("Rejected an unbound or invalid backend confirmation.")
                return False
            operation.sequence += 1
            loop = asyncio.get_running_loop()
            phase = _Phase(
                operation.sequence, details, secrets.token_urlsafe(32),
                loop.time() + self.ttl, loop.create_future(),
            )
            operation.phase = phase
            self._notify()
            try:
                return await asyncio.wait_for(asyncio.shield(phase.decision), self.ttl)
            except TimeoutError:
                self._expire(phase)
                return False
            except asyncio.CancelledError:
                self._expire(phase)
                raise

        async def run() -> None:
            try:
                result = await execute(json.loads(action.arguments_json), operation.correlation, approval)
            except asyncio.CancelledError:
                operation.state = "outcome_unknown"
                self._quarantined = True
                _LOG.error("Backend operation was interrupted; its outcome is unknown.")
                raise
            except Exception as error:
                operation.state = "outcome_unknown"
                self._quarantined = True
                _LOG.error("Backend operation failed with an unknown outcome: %s", type(error).__name__)
            else:
                if operation.state != "outcome_unknown":
                    operation.result = result
                    operation.state = "finished"
            finally:
                if operation.phase is not None and operation.phase.state == "pending":
                    operation.phase.state = "cancelled"
                    operation.phase.token = ""
                    if not operation.phase.decision.done():
                        operation.phase.decision.set_result(False)
                self._notify()

        operation.task = asyncio.create_task(run())
        try:
            await self.wait(principal, session, operation.identifier)
        except asyncio.CancelledError:
            self.cancel(principal, session, operation.identifier)
            raise
        return self.status(principal, session, operation.identifier)

    async def wait(
        self, principal: str, session: str, identifier: str, *, next_phase: int = 1,
    ) -> None:
        operation = self._get(principal, session, identifier)

        async def until_changed() -> None:
            while operation.state == "running":
                phase = operation.phase
                if phase is not None and phase.state == "pending" and phase.number >= next_phase:
                    return
                event = self._changed
                await event.wait()

        try:
            async with asyncio.timeout(self.response_wait):
                await until_changed()
        except TimeoutError:
            return

    def status(self, principal: str, session: str, identifier: str) -> dict[str, Any]:
        operation = self._get(principal, session, identifier)
        phase = operation.phase
        if phase is not None and phase.state == "pending":
            if asyncio.get_running_loop().time() >= phase.deadline:
                self._expire(phase)
        status = operation.state
        if status == "running" and phase is not None and phase.state == "pending":
            status = "needs_confirmation"
        elif status == "running" and operation.cancel_requested:
            status = "cancel_requested"
        output: dict[str, Any] = {
            "request": operation.identifier,
            "status": status,
            "phase": operation.sequence,
            "phase_state": phase.state if phase is not None else None,
        }
        if status == "needs_confirmation" and phase is not None:
            output["confirmation"] = {
                "request": operation.identifier,
                "phase": phase.number,
                "token": phase.token,
                "tool": operation.action.tool,
                "arguments": json.loads(operation.action.arguments_json),
                "details": phase.details,
            }
        if status == "finished":
            output["result"] = operation.result
        elif status == "outcome_unknown":
            output["message"] = "The operation may have run. Check its actual result before retrying."
        return output

    def continue_operation(
        self, principal: str, session: str, identifier: str, *, phase_number: int,
        token: str, tool: str, arguments: dict[str, Any], details: str,
    ) -> None:
        operation = self._get(principal, session, identifier)
        phase = operation.phase
        try:
            encoded = _arguments_json(arguments)
        except ValueError as error:
            raise ApprovalUnavailable("The continuation details do not match.") from error
        if phase is not None and phase.state == "pending":
            if asyncio.get_running_loop().time() >= phase.deadline:
                self._expire(phase)
        if (
            self._closed or self._active is not operation or operation.state != "running"
            or operation.cancel_requested or phase is None or phase.state != "pending"
            or isinstance(phase_number, bool) or phase.number != phase_number
            or not isinstance(token, str) or not token.isascii()
            or not secrets.compare_digest(token, phase.token)
            or tool != operation.action.tool or encoded != operation.action.arguments_json
            or details != phase.details
        ):
            raise ApprovalUnavailable("The continuation is unavailable or does not match.")
        phase.state = "continued"
        phase.token = ""
        phase.decision.set_result(True)
        self._notify()

    def cancel(self, principal: str, session: str, identifier: str) -> bool:
        operation = self._get(principal, session, identifier)
        if operation.state != "running":
            return False
        operation.cancel_requested = True
        phase = operation.phase
        if phase is not None and phase.state == "pending":
            phase.state = "cancelled"
            phase.token = ""
            if not phase.decision.done():
                phase.decision.set_result(False)
        else:
            self._quarantined = True
        self._notify()
        return True

    async def close(self) -> None:
        if self._closed:
            await asyncio.shield(self._closed_event.wait())
            return
        if self._active is not None and self._active.state == "running":
            self.cancel(self.principal, self.session, self._active.identifier)
        self._closed = True
        try:
            operation = self._active
            if operation is not None and operation.task is not None:
                try:
                    async with asyncio.timeout(self.close_grace):
                        await asyncio.shield(operation.task)
                except TimeoutError:
                    operation.state = "outcome_unknown"
                    operation.result = None
                    self._quarantined = True
                    self._notify()
                    _LOG.error("Backend did not stop in time; its outcome is unknown.")
                except asyncio.CancelledError:
                    operation.state = "outcome_unknown"
                    operation.result = None
                    self._quarantined = True
                    self._notify()
                    if not operation.task.cancelled():
                        raise
        finally:
            self._closed_event.set()
