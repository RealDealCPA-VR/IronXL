"""Blueprint bundle (.ixl): a zip holding the versioned IR plus the preserved reference package.

Layout::

    manifest.json            schema, ids, version, hashes, exportability
    blueprint.json           current Blueprint IR (canonical JSON)
    reference/workbook.xlsx  byte-exact reference package (DATA-BEARING: local only)
    history/v<N>.json        every previous blueprint version (rollback)
"""
from __future__ import annotations

import io
import json
import os
import tempfile
import zlib
import zipfile
from pathlib import Path

from ..adapters.package import sha256_bytes
from ..runtime.resources import building
from ..errors import InvalidInputError, OutputExistsError, UnsafeInputError, UnsupportedOperationError
from .schema import Blueprint, from_dict, iter_canonical_json

BUNDLE_SCHEMA = "ironxl.bundle/1"
_MAX_BUNDLE_PART = 512 * 1024 * 1024


class HistoryEntry:
    """One previous blueprint version, kept as compressed canonical JSON and decoded only when asked for.

    Every plan, recreate and verify loads the bundle, and none of them reads history; decoding each previous
    version into a dict tree cost over a gigabyte per version at a million cells."""

    def __init__(self, *, packed: bytes | None = None, zip_bytes: bytes | None = None, member: str | None = None):
        self._packed, self._zip, self._member = packed, zip_bytes, member

    @classmethod
    def of(cls, obj) -> "HistoryEntry":
        """Snapshot a blueprint (or its JSON data) now; later changes to ``obj`` do not affect the entry."""
        co = zlib.compressobj(6)
        parts = []
        for piece in iter_canonical_json(obj):
            parts.append(co.compress(piece.encode("utf-8")))
        parts.append(co.flush())
        return cls(packed=b"".join(parts))

    def chunks(self, size: int = 1 << 20):
        if self._packed is not None:
            do = zlib.decompressobj()
            for i in range(0, len(self._packed), size):
                out = do.decompress(self._packed[i:i + size])
                if out:
                    yield out
            tail = do.flush()
            if tail:
                yield tail
            return
        with zipfile.ZipFile(io.BytesIO(self._zip)) as zf, zf.open(self._member) as fh:
            while True:
                b = fh.read(size)
                if not b:
                    return
                yield b

    def data(self) -> dict:
        try:
            return json.loads(b"".join(self.chunks()))
        except (ValueError, KeyError, zipfile.BadZipFile, zlib.error) as exc:
            raise InvalidInputError(f"bundle history entry {self._member or ''} is corrupted") from exc


def history_data(entry) -> dict:
    return entry.data() if isinstance(entry, HistoryEntry) else entry


class Bundle:
    def __init__(self, blueprint: Blueprint, reference: bytes, reference_name: str,
                 history: dict[int, dict] | None = None):
        self.blueprint = blueprint
        self.reference = reference
        self.reference_name = reference_name
        self.history = history or {}
        self.stored: "HistoryEntry | None" = None   # set by load_bundle: the stored, unmodified document

    @property
    def reference_sha256(self) -> str:
        return sha256_bytes(self.reference)


def _check_size(name: str, n: int) -> None:
    if n > _MAX_BUNDLE_PART:   # never write a bundle that load_bundle would refuse
        raise UnsupportedOperationError(
            f"{name} would be over the {_MAX_BUNDLE_PART // 2**20} MiB per-part limit; split the workbook or raise "
            "the limit deliberately")


def _write_streamed(zf: zipfile.ZipFile, name: str, pieces) -> None:
    total, pending, size = 0, [], 0
    with zf.open(name, "w", force_zip64=True) as w:
        for b in pieces:
            total += len(b)
            _check_size(name, total)
            pending.append(b)
            size += len(b)
            if size >= 1 << 20:
                w.write(b"".join(pending))
                pending, size = [], 0
        if pending:
            w.write(b"".join(pending))


def save_bundle(bundle: Bundle, path: str | Path, *, overwrite: bool = True) -> str:
    p = Path(path)
    if p.exists() and not overwrite:
        raise OutputExistsError(f"{p} exists")
    bp = bundle.blueprint
    ext = bundle.reference_name.rsplit(".", 1)[-1].lower() if "." in bundle.reference_name else "xlsx"
    manifest = {
        "schema": BUNDLE_SCHEMA,
        "blueprint_schema": bp.schema_version,
        "blueprint_id": bp.blueprint_id,
        "version": bp.version,
        "semantic_hash": bp.semantic_hash,
        "reference_part": f"reference/workbook.{ext}",
        "reference_name": bundle.reference_name,
        "reference_sha256": bundle.reference_sha256,
        "exportable": bp.exportable,
        "data_bearing_parts": [f"reference/workbook.{ext}", "blueprint.json (cell values, cached results)"],
        "history_versions": sorted(bundle.history),
    }
    # compact canonical JSON, streamed: a blueprint records every relevant cell, and building the whole
    # document (or its dict tree) in memory costs gigabytes at a million cells
    small = {"manifest.json": json.dumps(manifest, indent=2, sort_keys=True).encode("utf-8"),
             manifest["reference_part"]: bundle.reference}
    for name, data in small.items():
        _check_size(name, len(data))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as zf:
        zf.writestr("manifest.json", small.pop("manifest.json"))
        _write_streamed(zf, "blueprint.json", (p.encode("utf-8") for p in iter_canonical_json(bp)))
        for name, data in small.items():
            zf.writestr(name, data)
        for v, entry in sorted(bundle.history.items()):
            chunks = entry.chunks() if isinstance(entry, HistoryEntry) else \
                (p.encode("utf-8") for p in iter_canonical_json(entry))
            _write_streamed(zf, f"history/v{v}.json", chunks)
    atomic_write(p, buf.getvalue())
    return sha256_bytes(buf.getvalue())


def load_bundle(path: str | Path) -> Bundle:
    p = Path(path)
    if not p.exists():
        raise InvalidInputError(f"blueprint bundle not found: {p}")
    raw = p.read_bytes()
    try:
        zf = zipfile.ZipFile(io.BytesIO(raw))
    except zipfile.BadZipFile as exc:
        raise InvalidInputError(f"{p.name}: not a blueprint bundle") from exc
    with zf:
        for info in zf.infolist():
            if ".." in info.filename.split("/") or info.filename.startswith("/") or info.file_size > _MAX_BUNDLE_PART:
                raise UnsafeInputError(f"{p.name}: unsafe bundle entry {info.filename}")
        try:
            manifest = json.loads(zf.read("manifest.json"))
        except KeyError as exc:
            raise InvalidInputError(f"{p.name}: bundle has no manifest") from exc
        if manifest.get("schema") != BUNDLE_SCHEMA:
            raise InvalidInputError(f"{p.name}: unsupported bundle schema {manifest.get('schema')}")
        with building():
            bp = from_dict(Blueprint, json.loads(zf.read("blueprint.json")))
        ref = zf.read(manifest["reference_part"])
        if sha256_bytes(ref) != manifest["reference_sha256"]:
            raise InvalidInputError(f"{p.name}: reference package hash mismatch (bundle corrupted)")
        hist = {}
        for name in zf.namelist():
            if name.startswith("history/v") and name.endswith(".json"):
                hist[int(name[len("history/v"):-5])] = HistoryEntry(zip_bytes=raw, member=name)
    b = Bundle(bp, ref, manifest.get("reference_name", "workbook.xlsx"), hist)
    b.stored = HistoryEntry(zip_bytes=raw, member="blueprint.json")   # the document this blueprint came from
    return b


def atomic_write(path: Path, data: bytes) -> None:
    """Crash-safe write: temp file in the target directory, fsync, then atomic rename."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".ironxl-", suffix=".tmp", dir=str(path.parent))
    try:
        with os.fdopen(fd, "wb") as fh:
            fh.write(data)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp, path)
    except BaseException:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise
