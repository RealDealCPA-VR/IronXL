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
import zipfile
from pathlib import Path

from ..adapters.package import sha256_bytes
from ..errors import InvalidInputError, OutputExistsError, UnsafeInputError, UnsupportedOperationError
from .schema import Blueprint, from_dict, to_jsonable

BUNDLE_SCHEMA = "ironxl.bundle/1"
_MAX_BUNDLE_PART = 512 * 1024 * 1024


class Bundle:
    def __init__(self, blueprint: Blueprint, reference: bytes, reference_name: str,
                 history: dict[int, dict] | None = None):
        self.blueprint = blueprint
        self.reference = reference
        self.reference_name = reference_name
        self.history = history or {}

    @property
    def reference_sha256(self) -> str:
        return sha256_bytes(self.reference)


def _compact(obj) -> bytes:
    return json.dumps(obj, sort_keys=True, separators=(",", ":"), ensure_ascii=False).encode("utf-8")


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
    # compact canonical JSON: a blueprint records every relevant cell (~250 bytes each), so indentation alone
    # would double the size of a million-cell bundle
    parts = {
        "manifest.json": json.dumps(manifest, indent=2, sort_keys=True).encode("utf-8"),
        "blueprint.json": _compact(to_jsonable(bp)),
        manifest["reference_part"]: bundle.reference,
    }
    for v, data in sorted(bundle.history.items()):
        parts[f"history/v{v}.json"] = _compact(data)
    for name, data in parts.items():
        if len(data) > _MAX_BUNDLE_PART:   # never write a bundle that load_bundle would refuse
            raise UnsupportedOperationError(
                f"{name} would be {len(data) / 2**20:.0f} MiB, over the {_MAX_BUNDLE_PART // 2**20} MiB per-part "
                "limit; split the workbook or raise the limit deliberately")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in parts.items():
            zf.writestr(name, data)
    atomic_write(p, buf.getvalue())
    return sha256_bytes(buf.getvalue())


def load_bundle(path: str | Path) -> Bundle:
    p = Path(path)
    if not p.exists():
        raise InvalidInputError(f"blueprint bundle not found: {p}")
    try:
        zf = zipfile.ZipFile(p)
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
        bp = from_dict(Blueprint, json.loads(zf.read("blueprint.json")))
        ref = zf.read(manifest["reference_part"])
        if sha256_bytes(ref) != manifest["reference_sha256"]:
            raise InvalidInputError(f"{p.name}: reference package hash mismatch (bundle corrupted)")
        hist = {}
        for name in zf.namelist():
            if name.startswith("history/v") and name.endswith(".json"):
                hist[int(name[len("history/v"):-5])] = json.loads(zf.read(name))
    return Bundle(bp, ref, manifest.get("reference_name", "workbook.xlsx"), hist)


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
