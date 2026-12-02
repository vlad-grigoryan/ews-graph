"""Small, offline-testable utilities for the serial tenant suite."""
from __future__ import annotations

import time
import uuid


def run_prefix():
    return "ewsgraph-live-" + uuid.uuid4().hex


def poll(fetch, *, timeout=180, interval=3, clock=time.monotonic, sleep=time.sleep):
    deadline = clock() + timeout
    while True:
        result = fetch()
        if result:
            return result
        remaining = deadline - clock()
        if remaining <= 0:
            raise TimeoutError("Timed out waiting for tenant data")
        sleep(min(interval, remaining))


class CleanupRegistry:
    def __init__(self):
        self.callbacks = []

    def add(self, callback):
        self.callbacks.append(callback)

    def run(self):
        failures = []
        while self.callbacks:
            try:
                self.callbacks.pop()()
            except Exception as exc:
                failures.append(type(exc).__name__)
        return failures
