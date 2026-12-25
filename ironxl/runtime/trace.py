"""Optional IronTrace-compatible operational events (JSON lines).

Enabled by setting ``IRONXL_TRACE=/path/to/events.jsonl``. Events carry ids, statuses and counts
only: no cell values, file contents, or model reasoning (payloads are redacted to a safe allowlist).
"""
from __future__ import annotations

import datetime as dt
import json
import os
import threading

_LOCK = threading.Lock()
_SAFE_KEYS = {"blueprint_id", "plan_id", "run_id", "status", "regions", "cells", "ops", "exceptions", "partial",
              "checks", "version", "tool", "duration_ms", "exit_code"}


def emit(event: str, payload: dict) -> None:
    path = os.environ.get("IRONXL_TRACE")
    if not path:
        return
    rec = {"ts": dt.datetime.now(dt.timezone.utc).isoformat(), "source": "ironxl", "event": f"ironxl.{event}",
           "data": {k: v for k, v in payload.items() if k in _SAFE_KEYS}}
    with _LOCK, open(path, "a", encoding="utf-8") as fh:
        fh.write(json.dumps(rec, sort_keys=True, default=str) + "\n")
