"""Reusable single-threaded worker with timeout and poisoned-state protection."""

from __future__ import annotations

import os
import queue
import threading
from concurrent.futures import Future
from typing import Any, Callable, Optional, Tuple

from docx_pilot.core.exceptions import ERROR_MESSAGES, LiveWordError


def get_export_timeout(default: float = 120.0) -> float:
    """Return timeout (seconds) for long-running live PDF exports."""
    raw = os.getenv("LIVE_EXPORT_TIMEOUT", "").strip()
    if not raw:
        return default
    try:
        val = float(raw)
        return val if val > 0 else default
    except ValueError:
        return default


class SingleThreadWorker:
    """Dedicated single worker thread for serialized bridge operations (COM / UNO)."""

    def __init__(
        self,
        default_timeout: float = 20.0,
        thread_name: str = "LiveBridgeWorker",
        timeout_error_key: str = "modal_dialog_or_timeout",
        poisoned_error_key: str = "worker_poisoned",
    ):
        self._default_timeout = float(os.getenv("LIVE_CALL_TIMEOUT", default_timeout))
        self._thread_name = thread_name
        self._timeout_error_key = timeout_error_key
        self._poisoned_error_key = poisoned_error_key
        self._queue: queue.Queue[Optional[Tuple[Callable[..., Any], tuple, dict, Future]]] = queue.Queue()
        self._thread: Optional[threading.Thread] = None
        self._poisoned = False
        self._lock = threading.Lock()
        self._running = False

    def _on_thread_start(self) -> None:
        """Hook called once inside the worker thread before entering the loop."""

    def _on_thread_exit(self) -> None:
        """Hook called once inside the worker thread during teardown."""

    def start(self) -> None:
        """Start worker thread if not already active."""
        with self._lock:
            if self._thread is None or not self._thread.is_alive():
                self._running = True
                self._thread = threading.Thread(
                    target=self._worker_loop,
                    name=self._thread_name,
                    daemon=True,
                )
                self._thread.start()

    def _worker_loop(self) -> None:
        self._on_thread_start()
        try:
            while self._running:
                item = self._queue.get()
                if item is None:
                    self._queue.task_done()
                    break

                func, args, kwargs, future = item
                try:
                    result = func(*args, **kwargs)
                    if not future.done():
                        future.set_result(result)
                except BaseException as exc:
                    if not future.done():
                        future.set_exception(exc)
                finally:
                    self._queue.task_done()
                    with self._lock:
                        # Clear poisoned state once the blocked call eventually finishes.
                        if self._poisoned:
                            self._poisoned = False
        finally:
            self._on_thread_exit()

    def run(self, func: Callable[..., Any], *args: Any, timeout: Optional[float] = None, **kwargs: Any) -> Any:
        """Submit a callable to the worker thread and await its result within timeout."""
        if self._thread is not None and threading.current_thread() is self._thread:
            return func(*args, **kwargs)

        self.start()
        effective_timeout = timeout if timeout is not None else self._default_timeout

        with self._lock:
            if self._poisoned:
                raise LiveWordError(ERROR_MESSAGES[self._poisoned_error_key])

        fut: Future = Future()
        self._queue.put((func, args, kwargs, fut))

        try:
            return fut.result(timeout=effective_timeout)
        except TimeoutError:
            with self._lock:
                self._poisoned = True
            msg = ERROR_MESSAGES[self._timeout_error_key].format(timeout=effective_timeout)
            raise LiveWordError(msg) from None

    def is_poisoned(self) -> bool:
        """Check if worker is currently in poisoned state."""
        with self._lock:
            return self._poisoned

    def clear_poison(self) -> None:
        """Manual reset of poisoned flag if needed."""
        with self._lock:
            self._poisoned = False

    def stop(self) -> None:
        """Stop the worker thread cleanly."""
        with self._lock:
            self._running = False
        self._queue.put(None)
        if self._thread and self._thread.is_alive():
            self._thread.join(timeout=2.0)
        self._thread = None
