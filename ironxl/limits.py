"""Configurable resource limits (PRD section 6). Override per call or via env IRONXL_LIMITS_JSON."""
from __future__ import annotations

import json
import os
import threading
import time
from dataclasses import dataclass, asdict, replace

from .errors import CancelledError


@dataclass(frozen=True)
class Limits:
    max_file_bytes: int = 256 * 1024 * 1024          # compressed input size
    max_zip_entries: int = 10_000
    max_part_bytes: int = 512 * 1024 * 1024          # one decompressed part
    max_total_uncompressed: int = 2 * 1024 * 1024 * 1024
    max_compression_ratio: float = 250.0             # per-part, for parts > 1 MiB
    max_cells: int = 5_000_000                       # relevant (materialized) cells
    max_data_records: int = 2_000_000
    max_seconds: float = 600.0

    def to_dict(self) -> dict:
        return asdict(self)


def default_limits() -> Limits:
    raw = os.environ.get("IRONXL_LIMITS_JSON")
    if not raw:
        return Limits()
    data = json.loads(raw)
    return replace(Limits(), **{k: v for k, v in data.items() if k in Limits.__dataclass_fields__})


class CancelToken:
    """Cooperative cancellation + deadline. Long loops call ``check()``."""

    def __init__(self, deadline_seconds: float | None = None):
        self._event = threading.Event()
        self._deadline = time.monotonic() + deadline_seconds if deadline_seconds else None

    def cancel(self) -> None:
        self._event.set()

    @property
    def cancelled(self) -> bool:
        return self._event.is_set()

    def check(self) -> None:
        if self._event.is_set():
            raise CancelledError("operation cancelled")
        if self._deadline is not None and time.monotonic() > self._deadline:
            raise CancelledError("operation exceeded its time limit")
