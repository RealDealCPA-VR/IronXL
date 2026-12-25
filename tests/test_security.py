import io
import zipfile

import pytest

import ironxl
from ironxl.adapters.package import SafePackage, sniff_format
from ironxl.errors import InvalidInputError, UnsafeInputError, UnsupportedFormatError
from ironxl.limits import Limits


def _zip(entries: dict, path):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for k, v in entries.items():
            z.writestr(k, v)
    return path


def test_path_traversal_rejected(tmp_path):
    p = _zip({"[Content_Types].xml": "<Types/>", "../evil.txt": "x"}, tmp_path / "t.xlsx")
    with pytest.raises(UnsafeInputError):
        SafePackage.open(p)


def test_zip_bomb_ratio_rejected(tmp_path):
    p = _zip({"[Content_Types].xml": "<Types/>", "xl/big.xml": "A" * (8 * 1024 * 1024)}, tmp_path / "b.xlsx")
    with pytest.raises(UnsafeInputError):
        SafePackage.open(p, limits=Limits(max_compression_ratio=50))


def test_entity_expansion_rejected(tmp_path, reference):
    src = zipfile.ZipFile(reference)
    out = tmp_path / "xxe.xlsx"
    with zipfile.ZipFile(out, "w") as z:
        for i in src.infolist():
            data = src.read(i.filename)
            if i.filename == "xl/workbook.xml":
                body = data.split(b"?>", 1)[1] if data.startswith(b"<?xml") else data
                data = b'<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "aaaa">]>' + body
            z.writestr(i, data)
    with pytest.raises(UnsafeInputError):
        ironxl.learn(out)


def test_ole_and_other_formats_fail_clearly(tmp_path):
    ole = tmp_path / "enc.xlsx"
    ole.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(512))
    assert sniff_format(ole) == "xls_or_encrypted"
    with pytest.raises(UnsupportedFormatError):
        ironxl.learn(ole)
    ods = _zip({"mimetype": "application/vnd.oasis.opendocument.spreadsheet", "content.xml": "<x/>"}, tmp_path / "a.ods")
    with pytest.raises(UnsupportedFormatError):
        ironxl.learn(ods)
    junk = tmp_path / "junk.xlsx"
    junk.write_bytes(b"hello")
    with pytest.raises(InvalidInputError):
        ironxl.learn(junk)


def test_untrusted_text_is_never_a_formula(tmp_path, amended):
    import generator as G
    import openpyxl
    hdr, rows = G.tb_2026_rows(include_insurance=True)
    rows.append([1, "=HYPERLINK(\"http://evil\",\"x\")", "Expense"])
    data = G.write_csv(tmp_path / "inj.csv", hdr, rows)
    mon = G.write_csv(tmp_path / "m.csv", *G.monthly_2026_rows())
    plan = ironxl.plan(amended, [data, mon], period="2026")
    res = ironxl.recreate(plan, tmp_path / "out.xlsx", allow_partial=True)
    wb = openpyxl.load_workbook(res.output_path)
    texts = [c.value for row in wb["TB"].iter_rows() for c in row if isinstance(c.value, str)]
    hit = [t for t in texts if "HYPERLINK" in t]
    assert hit and all(wb["TB"].cell(r, 1).data_type != "f" for r in range(1, 20))
    rep = ironxl.verify(res)
    assert rep.status != "failed", rep.human()
