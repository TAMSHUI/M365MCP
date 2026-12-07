"""Opt-in operational counters without MCP traffic or business data."""

import contextlib
import os
import time


class GatewayMetrics:
    def __init__(self):
        self.started_at = time.time()
        self.backend_sessions = 0
        self.requests = 0
        self.http_errors = 0
        self.timeouts = 0
        self.capacity = lambda: {}

    @contextlib.asynccontextmanager
    async def session(self, factory):
        entered = False
        try:
            async with factory() as state:
                self.backend_sessions += 1
                entered = True
                yield state
        finally:
            if entered:
                self.backend_sessions -= 1

    def snapshot(self):
        return {
            "version": 1, "pid": os.getpid(),
            "observed_at": time.time(), "started_at": self.started_at,
            "backend_sessions": self.backend_sessions,
            "requests": self.requests, "http_errors": self.http_errors,
            "timeouts": self.timeouts, **self.capacity(),
        }