"""Sanitised blueprint export: no client value survives; the template still works; unsafe inputs refused."""
from __future__ import annotations

import io
import json
import zipfile

import openpyxl
import pytest

import generator as G
import ironxl
from conftest import section10_rules
from ironxl.runtime.export import ExportRefused, export_sanitized


def _all_text(ixl):
    out = []
    with zipfile.ZipFile(ixl) as zb:
        for n in zb.namelist():
            data = zb.read(n)
            if n.startswith("reference/"):
                with zipfile.ZipFile(io.BytesIO(data)) as zr:
                    out += [zr.read(p).decode("utf-8", "replace") for p in zr.namelist()]
            else:
                out.append(data.decode("utf-8", "replace"))
    return "\n".join(out)


@pytest.fixture
def amended_bp(tmp_path):
    ref = G.annual_report(tmp_path / "reference.xlsx")
    bp = tmp_path / "report.ixl"
    ironxl.learn(ref, out=bp)
    (tmp_path / "rules.json").write_text(json.dumps(section10_rules(bp)))
    ironxl.amend(bp, tmp_path / "rules.json")
    return ref, bp


def test_values_export_has_no_client_numbers_and_still_recreates(tmp_path, amended_bp):
    ref, bp = amended_bp
    res = export_sanitized(bp, tmp_path / "template.ixl", level="values")
    assert res["leaks"] == 0 and res["checked_numbers"] > 20
    text = _all_text(tmp_path / "template.ixl")
    for secret in ("950000", "1,000,000", "410000", "240000"):          # reference balances
        assert secret not in text
    # the template keeps labels and approved rules, so another period's data still maps and verifies
    tbf = G.write_csv(tmp_path / "tb.csv", *G.tb_2026_rows(include_insurance=True))
    mon = G.write_csv(tmp_path / "m.csv", *G.monthly_2026_rows())
    p = ironxl.plan(tmp_path / "template.ixl", [tbf, mon], period="2026")
    assert p.bindings, p.exceptions
    out = ironxl.recreate(p, tmp_path / "from_template.xlsx", allow_partial=True)
    assert out.report.status in ("verified", "review_required")
    assert out.report.statuses["structural"] == "verified", out.report.human()
    wb = openpyxl.load_workbook(tmp_path / "from_template.xlsx")
    assert wb["TB"]["C4"].value == 1010000          # the new client's data, not the old one's


def test_labels_export_pseudonymises_text(tmp_path, amended_bp):
    ref, bp = amended_bp
    res = export_sanitized(bp, tmp_path / "t.ixl", level="labels")
    assert res["leaks"] == 0 and res["pseudonyms"] > 5 and res["checked_texts"] > 5
    text = _all_text(tmp_path / "t.ixl")
    for label in ("Sales Revenue", "Cost of Goods Sold", "Salaries", "Office Rent"):
        assert label not in text
    assert "FY2025" in text                          # period tokens kept


def test_export_refuses_unsanitisable_parts(tmp_path, amended_bp):
    ref, bp = amended_bp
    raw = ironxl.runtime.api._bundle(bp)[0].reference
    buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw)) as zin, zipfile.ZipFile(buf, "w") as zout:
        for i in zin.infolist():
            zout.writestr(i, zin.read(i.filename))
        zout.writestr("xl/pivotCache/pivotCacheRecords1.xml", "<pivotCacheRecords/>")
    from ironxl.runtime.export import sanitize_package
    with pytest.raises(ExportRefused, match="pivotCache"):
        sanitize_package(buf.getvalue(), "values")


def test_leak_scan_catches_a_missed_value(tmp_path, amended_bp, monkeypatch):
    """If sanitisation ever misses a value, the independent scan must refuse the export."""
    ref, bp = amended_bp
    import ironxl.runtime.export as X
    real = X._sanitize_part

    def leaky(n, root, labels, pseudo):
        if n.startswith("xl/worksheets/sheet3"):
            return False                              # forget to sanitise one sheet
        return real(n, root, labels, pseudo)
    monkeypatch.setattr(X, "_sanitize_part", leaky)
    with pytest.raises(ExportRefused, match="leak scan"):
        export_sanitized(bp, tmp_path / "x.ixl")
    assert not (tmp_path / "x.ixl").exists()
