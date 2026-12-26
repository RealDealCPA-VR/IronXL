"""Guarded OOXML package access.

Every byte that IronXL reads from a workbook passes through :class:`SafePackage`, which defends
against path traversal, decompression bombs, oversized parts, XML entity expansion / external
entities and malformed relationships, and detects formats it cannot handle (legacy .xls,
encrypted/rights-managed OOXML, .xlsb, ODS) so they fail clearly instead of being silently
converted.
"""
from __future__ import annotations

import hashlib
import io
import posixpath
import zipfile
from dataclasses import dataclass
from pathlib import Path

from lxml import etree

from ..errors import InvalidInputError, UnsafeInputError, UnsupportedFormatError
from ..limits import Limits, default_limits

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_MAGIC = b"PK\x03\x04"

NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}

_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False,
                          remove_blank_text=False, load_dtd=False, dtd_validation=False)


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: str | Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def parse_xml(data: bytes, *, part: str = "?") -> etree._Element:
    """Parse untrusted XML (entities are never resolved). DTDs / entity declarations are rejected outright."""
    try:
        root = etree.fromstring(data, parser=_PARSER)
    except etree.XMLSyntaxError as exc:
        if declares_dtd(data):            # an entity bomb or a broken DTD is unsafe, not merely malformed
            raise UnsafeInputError(f"XML part {part} declares a DTD/entities; refusing to parse",
                                   details={"part": part}) from exc
        raise InvalidInputError(f"malformed XML in part {part}: {exc}", details={"part": part}) from exc
    if root.getroottree().docinfo.doctype:
        raise UnsafeInputError(f"XML part {part} declares a DTD/entities; refusing to parse",
                               details={"part": part})
    return root


def declares_dtd(data: bytes) -> bool:
    """True if an XML document has a DOCTYPE (where entities are declared), whatever its encoding or what precedes
    it. Read only up to the root element, entities unresolved."""
    try:
        for _ev, el in etree.iterparse(io.BytesIO(data), events=("start",), resolve_entities=False,
                                       no_network=True, load_dtd=False, huge_tree=False):
            return bool(el.getroottree().docinfo.doctype)
    except etree.XMLSyntaxError:          # no root element: nothing parses it; keep the textual check
        return b"<!doctype" in data.lower() or b"<!entity" in data.lower()
    return False


def serialize_xml(root: etree._Element) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


@dataclass(frozen=True)
class PartInfo:
    name: str
    size: int
    compressed: int
    sha256: str
    content_type: str | None


def sniff_format(path: str | Path) -> str:
    """Return one of: xlsx, xlsm, xltx, xltm, xlsb, ods, xls_or_encrypted, unknown."""
    p = Path(path)
    with open(p, "rb") as fh:
        head = fh.read(8)
    if head.startswith(OLE_MAGIC):
        return "xls_or_encrypted"
    if not head.startswith(ZIP_MAGIC):
        return "unknown"
    try:
        with zipfile.ZipFile(p) as zf:
            names = set(zf.namelist())
            if "mimetype" in names:
                mt = zf.read("mimetype")[:200]
                if b"opendocument" in mt:
                    return "ods"
            if "xl/workbook.bin" in names:
                return "xlsb"
            if "[Content_Types].xml" not in names:
                return "unknown"
            ct = zf.read("[Content_Types].xml")
    except zipfile.BadZipFile:
        return "unknown"
    if b"macroEnabled.main" in ct:
        return "xlsm"
    if b"template.macroEnabled" in ct:
        return "xltm"
    if b"spreadsheetml.template.main" in ct:
        return "xltx"
    if b"spreadsheetml.sheet.main" in ct:
        return "xlsx"
    return "unknown"


SUPPORTED_WORKBOOK_FORMATS = {"xlsx", "xlsm", "xltx", "xltm"}


def require_supported_workbook(path: str | Path) -> str:
    p = Path(path)
    if not p.exists():
        raise InvalidInputError(f"workbook not found: {p}")
    fmt = sniff_format(p)
    if fmt == "xls_or_encrypted":
        raise UnsupportedFormatError(
            "file is an OLE compound document: either legacy .xls or an encrypted / rights-managed "
            "workbook. IronXL does not convert or decrypt silently; supply an unencrypted .xlsx/.xlsm.",
            details={"format": fmt})
    if fmt in {"xlsb", "ods"}:
        raise UnsupportedFormatError(f"{fmt} workbooks require a conversion adapter that is not installed",
                                     details={"format": fmt})
    if fmt not in SUPPORTED_WORKBOOK_FORMATS:
        raise InvalidInputError(f"not a recognisable Excel OOXML workbook: {p.name}", details={"format": fmt})
    return fmt


_CACHE_PART_MAX = 1 << 20


class SafePackage:
    """Read-only, bounded view of an OOXML zip package held fully in memory (bytes are immutable)."""

    def __init__(self, data: bytes, *, name: str = "<memory>", limits: Limits | None = None):
        self.limits = limits or default_limits()
        self.name = name
        if len(data) > self.limits.max_file_bytes:
            raise UnsafeInputError(f"{name}: file exceeds max_file_bytes ({self.limits.max_file_bytes})")
        self.raw = data
        self.sha256 = sha256_bytes(data)
        try:
            self._zf = zipfile.ZipFile(io.BytesIO(data))
        except zipfile.BadZipFile as exc:
            raise InvalidInputError(f"{name}: not a valid zip package") from exc
        infos = self._zf.infolist()
        if len(infos) > self.limits.max_zip_entries:
            raise UnsafeInputError(f"{name}: too many zip entries ({len(infos)})")
        seen: set[str] = set()
        total = 0
        self.order: list[str] = []
        self.infos: dict[str, zipfile.ZipInfo] = {}
        for info in infos:
            n = info.filename
            if info.is_dir():
                continue
            if n.startswith("/") or "\\" in n or ".." in n.split("/") or ":" in n.split("/")[0]:
                raise UnsafeInputError(f"{name}: unsafe part name {n!r} (path traversal)")
            if n.lower() in seen:
                raise UnsafeInputError(f"{name}: duplicate part name {n!r}")
            seen.add(n.lower())
            if info.file_size > self.limits.max_part_bytes:
                raise UnsafeInputError(f"{name}: part {n} too large when decompressed ({info.file_size} bytes)")
            if info.file_size > (1 << 20) and info.compress_size and \
                    info.file_size / max(info.compress_size, 1) > self.limits.max_compression_ratio:
                raise UnsafeInputError(f"{name}: part {n} has a suspicious compression ratio (zip bomb?)")
            total += info.file_size
            if total > self.limits.max_total_uncompressed:
                raise UnsafeInputError(f"{name}: package decompresses beyond max_total_uncompressed")
            self.order.append(n)
            self.infos[n] = info
        self._cache: dict[str, bytes] = {}
        self.content_types = self._read_content_types()

    @classmethod
    def open(cls, path: str | Path, *, limits: Limits | None = None) -> "SafePackage":
        p = Path(path)
        lim = limits or default_limits()
        if p.stat().st_size > lim.max_file_bytes:
            raise UnsafeInputError(f"{p.name}: file exceeds max_file_bytes")
        return cls(p.read_bytes(), name=p.name, limits=lim)

    # -- reading -----------------------------------------------------------------------------
    def has(self, part: str) -> bool:
        return part in self.infos

    def read(self, part: str) -> bytes:
        if part not in self.infos:
            raise InvalidInputError(f"{self.name}: missing part {part}")
        if part not in self._cache:
            info = self.infos[part]
            with self._zf.open(info) as fh:
                data = fh.read(self.limits.max_part_bytes + 1)
            if len(data) > self.limits.max_part_bytes:
                raise UnsafeInputError(f"{self.name}: part {part} exceeds limit while reading")
            if len(data) > _CACHE_PART_MAX:
                return data       # large parts (sheets) are decompressed again when needed, not held for the call
            self._cache[part] = data
        return self._cache[part]

    def xml(self, part: str) -> etree._Element:
        return parse_xml(self.read(part), part=part)

    def _read_content_types(self) -> dict:
        if "[Content_Types].xml" not in self.infos:
            raise InvalidInputError(f"{self.name}: missing [Content_Types].xml")
        root = self.xml("[Content_Types].xml")
        defaults, overrides = {}, {}
        for el in root:
            tag = etree.QName(el).localname
            if tag == "Default":
                defaults[el.get("Extension", "").lower()] = el.get("ContentType")
            elif tag == "Override":
                overrides[el.get("PartName", "").lstrip("/")] = el.get("ContentType")
        return {"defaults": defaults, "overrides": overrides}

    def content_type(self, part: str) -> str | None:
        ov = self.content_types["overrides"].get(part)
        if ov:
            return ov
        ext = part.rsplit(".", 1)[-1].lower() if "." in part else ""
        return self.content_types["defaults"].get(ext)

    def parts(self) -> list[PartInfo]:
        out = []
        for n in self.order:
            info = self.infos[n]
            out.append(PartInfo(n, info.file_size, info.compress_size, sha256_bytes(self.read(n)),
                                self.content_type(n)))
        return out

    # -- relationships ------------------------------------------------------------------------
    @staticmethod
    def rels_part_for(part: str) -> str:
        d, f = posixpath.split(part)
        return posixpath.join(d, "_rels", f + ".rels")

    def rels(self, part: str) -> list[dict]:
        """Relationships of ``part`` (use "" for the package root). Targets resolved to part names."""
        rp = "_rels/.rels" if part == "" else self.rels_part_for(part)
        if rp not in self.infos:
            return []
        base = posixpath.dirname(part)
        out = []
        for el in self.xml(rp):
            if etree.QName(el).localname != "Relationship":
                continue
            target = el.get("Target", "")
            mode = el.get("TargetMode", "Internal")
            resolved = None
            if mode != "External":
                if target.startswith("/"):
                    resolved = target.lstrip("/")
                else:
                    resolved = posixpath.normpath(posixpath.join(base, target)).replace("\\", "/")
                if resolved.startswith("../") or resolved == "..":
                    raise UnsafeInputError(f"{self.name}: relationship in {rp} escapes the package: {target}")
            out.append({"id": el.get("Id"), "type": el.get("Type", ""), "target": target,
                        "mode": mode, "part": resolved})
        return out

    def workbook_part(self) -> str:
        for r in self.rels(""):
            if r["type"].endswith("/officeDocument") and r["part"]:
                return r["part"]
        raise InvalidInputError(f"{self.name}: no workbook officeDocument relationship")

    def sheet_parts(self) -> list[dict]:
        """Ordered sheets: name, sheetId, state, rid, part, kind (worksheet/chartsheet/...)."""
        wb = self.workbook_part()
        rels = {r["id"]: r for r in self.rels(wb)}
        root = self.xml(wb)
        out = []
        sheets = root.find("main:sheets", NS)
        if sheets is None:
            return out
        for i, sh in enumerate(sheets):
            rid = sh.get(f"{{{NS['r']}}}id")
            rel = rels.get(rid)
            kind = rel["type"].rsplit("/", 1)[-1] if rel else "missing"
            out.append({"index": i, "name": sh.get("name"), "sheet_id": sh.get("sheetId"),
                        "state": sh.get("state", "visible"), "rid": rid,
                        "part": rel["part"] if rel else None, "kind": kind})
        return out
