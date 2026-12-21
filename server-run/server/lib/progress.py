# -*- coding: utf-8 -*-
"""Structured progress events for the pipeline.

Every event is one stdout line::

    PROGRESS {"step": "05", "message": "pairing rows", "done": 1400, "total": 2249, "ts": ...}

CMD users see them as ordinary log lines. The API runner parses them off the
subprocess stream and exposes the latest one at ``GET /route/jobs/{id}/progress``.

``heartbeat`` wraps a long silent block so the log proves the process is
alive while it works (the step 05 pairing pass sits quiet for minutes
without it).
"""

from __future__ import annotations

import json
import threading
import time

PREFIX = "PROGRESS "


def emit(step: str, message: str, *, done: int | None = None, total: int | None = None) -> None:
    payload: dict = {"step": str(step), "message": str(message), "ts": round(time.time(), 3)}
    if done is not None:
        payload["done"] = int(done)
    if total is not None:
        payload["total"] = int(total)
    try:
        print(PREFIX + json.dumps(payload, ensure_ascii=False), flush=True)
    except Exception:
        pass


def parse_line(text: str) -> dict | None:
    """Return the event dict when a log line is a PROGRESS line, else None."""
    if not text.startswith(PREFIX):
        return None
    try:
        event = json.loads(text[len(PREFIX):])
    except ValueError:
        return None
    return event if isinstance(event, dict) else None


class heartbeat:
    """Emit ``message — still working (Ns)`` every ``interval`` seconds while
    the wrapped block runs. Stops cleanly even when the block raises."""

    def __init__(self, step: str, message: str, interval: float = 20.0) -> None:
        self._step = step
        self._message = message
        self._interval = max(1.0, float(interval))
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None

    def _run(self) -> None:
        t0 = time.time()
        while not self._stop.wait(self._interval):
            elapsed = int(time.time() - t0)
            emit(self._step, f"{self._message} — still working ({elapsed}s)")

    def __enter__(self) -> "heartbeat":
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()
        return self

    def __exit__(self, exc_type, exc, tb) -> bool:
        self._stop.set()
        if self._thread is not None:
            self._thread.join(timeout=2.0)
        return False
