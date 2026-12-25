"""Seeded-corruption (mutation) tests for the verifier, and preservation tests for the writer."""
import io
import json
import zipfile

import generator as G
import pytest
from lxml import etree

import ironxl
from ironxl.errors import UnsupportedOperationError


@pytest.fixture
def verified_run(tmp_path, amended, data2026):
    p = ironxl.plan(amended, [data2026["tb_full"], data2026["monthly"]], period="2026")
    res = ironxl.recreate(p, tmp_path / "final.xlsx")
    assert ironxl.verify(res).status == "verified"
    return p, res


def _mutate(src, dst, part, fn):
    zin = zipfile.ZipFile(src)
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for i in zin.infolist():
            data = zin.read(i.filename)
            if i.filename == part:
                data = fn(data)
                if data is None:
                    continue
            z.writestr(i, data)
    return dst


MUTATIONS = {
    "value": ("xl/worksheets/sheet1.xml", lambda d: d.replace(b"<v>252400</v>", b"<v>252401</v>"), "planned_values"),
    "drop_media_part": ("xl/charts/chart1.xml", lambda d: None, "package_parity"),
    "ref_error": ("xl/worksheets/sheet2.xml", lambda d: d.replace(b"<f>SUM(B16:B21)</f>", b"<f>SUM(#REF!)</f>"),
                  "formula_graph"),
    "formula_overwritten": ("xl/worksheets/sheet1.xml",
                            lambda d: d.replace(b"<f>SUM(C4:C12)</f>", b""), "cell_parity"),
    "style": ("xl/worksheets/sheet1.xml", lambda d: __import__("re").sub(rb'r="C5" s="\d+"', b'r="C5" s="0"', d),
              "style_parity"),
    "untouched_label": ("xl/worksheets/sheet4.xml", None, "cell_parity"),
}


@pytest.mark.parametrize("name", sorted(MUTATIONS))
def test_verifier_catches_seeded_corruption(tmp_path, verified_run, name):
    p, res = verified_run
    part, fn, check = MUTATIONS[name]
    if fn is None:  # rewrite an untouched shared-string cell on the hidden Controls sheet
        def fn(d):
            root = etree.fromstring(d)
            ns = {"m": root.nsmap[None]}
            c = root.find(".//m:c[@r='A3']", ns)
            for ch in list(c):
                c.remove(ch)
            c.set("t", "inlineStr")
            is_ = etree.SubElement(c, f"{{{ns['m']}}}is")
            etree.SubElement(is_, f"{{{ns['m']}}}t").text = "tampered"
            return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    bad = _mutate(res.output_path, tmp_path / f"bad_{name}.xlsx", part, fn)
    rep = ironxl.verify(bad, plan=p)
    assert rep.status == "failed", rep.human()
    assert {c.id: c.status for c in rep.checks}[check] == "fail", rep.human()


def test_untouched_parts_are_byte_identical(verified_run, reference):
    _, res = verified_run
    a, b = zipfile.ZipFile(reference), zipfile.ZipFile(res.output_path)
    for name in ("xl/styles.xml", "xl/theme/theme1.xml", "xl/comments/comment1.xml", "docProps/core.xml"):
        if name in a.namelist():
            assert a.read(name) == b.read(name), name


def test_namespace_prefixes_survive(verified_run):
    _, res = verified_run
    xml = zipfile.ZipFile(res.output_path).read("xl/worksheets/sheet1.xml")
    assert b"ns0:" not in xml and b"<worksheet" in xml


def test_macro_workbook_preserved_and_structural_edits_blocked(tmp_path, data2026):
    xlsm = G.macro_workbook(tmp_path / "m.xlsm", tmp_path)
    vba = zipfile.ZipFile(xlsm).read("xl/vbaProject.bin")
    b = ironxl.learn(xlsm, out=tmp_path / "m.ixl")
    assert any(c.feature == "vba" for c in b.blueprint.capabilities)
    from conftest import section10_rules
    ironxl.amend(tmp_path / "m.ixl", section10_rules(tmp_path / "m.ixl"))
    p = ironxl.plan(tmp_path / "m.ixl", [data2026["tb_full"], data2026["monthly"]], period="2026")
    assert p.status == "blocked" and any(e.id == "blocked-vba" for e in p.exceptions)
    with pytest.raises(UnsupportedOperationError):
        ironxl.recreate(p, tmp_path / "out.xlsm")
    # value-only edits are allowed and the macro binary is kept byte-identical
    hdr, rows = G.tb_2026_rows(include_insurance=True)
    rows = [r for r in rows if r[1] != "Software"]
    rows[3][1] = "Rent"
    tb = G.write_csv(tmp_path / "tb.csv", hdr, rows)
    mon = G.write_csv(tmp_path / "mon.csv", ["month", "expenses", "revenue"],
                      [[f"2026-{i:02d}", 1, 2] for i in range(1, 13)])
    p2 = ironxl.plan(tmp_path / "m.ixl", [tb, mon], period="2026")
    assert p2.status == "ready", [e.message for e in p2.exceptions]
    res = ironxl.recreate(p2, tmp_path / "out.xlsm")
    assert zipfile.ZipFile(res.output_path).read("xl/vbaProject.bin") == vba
    assert ironxl.verify(res).status == "verified"


def test_unknown_parts_are_preserved(tmp_path, data2026):
    wb = G.unknown_part_workbook(tmp_path / "u.xlsx", tmp_path)
    b = ironxl.learn(wb, out=tmp_path / "u.ixl")
    assert any(c.feature == "unknown_parts" for c in b.blueprint.capabilities)
    from conftest import section10_rules
    ironxl.amend(tmp_path / "u.ixl", section10_rules(tmp_path / "u.ixl"))
    p = ironxl.plan(tmp_path / "u.ixl", [data2026["tb_full"], data2026["monthly"]], period="2026")
    res = ironxl.recreate(p, tmp_path / "u_out.xlsx")
    z = zipfile.ZipFile(res.output_path)
    assert z.read("xl/vendorExtension/data.bin") == b"opaque vendor payload \x00\x01\x02"
    assert ironxl.verify(res).status == "verified"


def test_table_expands_with_appended_records(tmp_path):
    ref = G.flat_table(tmp_path / "flat.xlsx", n=5)
    ironxl.learn(ref, out=tmp_path / "f.ixl")
    rid = ironxl.inspect(tmp_path / "f.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "f.ixl", {"region_policies": {rid: {"expansion": "authorized"}}})
    rows = [[f"SKU-{i:04d}", i, 10 + i] for i in range(2, 9)]
    data = G.write_csv(tmp_path / "items.csv", ["SKU", "Qty", "Price"], rows)
    p = ironxl.plan(tmp_path / "f.ixl", [data])
    assert p.status == "ready", [e.message for e in p.exceptions]
    res = ironxl.recreate(p, tmp_path / "flat_out.xlsx")
    import openpyxl
    wb = openpyxl.load_workbook(res.output_path)
    ws = wb["Data"]
    assert ws.tables["Items"].ref == "A1:D8"
    assert ws["D8"].value == "=B8*C8" and ws["D9"].value == "=SUM(D2:D8)"
    assert ironxl.verify(res).status == "verified"


def test_amend_versions_and_rollback(tmp_path, bundle_path):
    b1 = ironxl.inspect(bundle_path)
    rid = b1["regions"][0]["id"]
    ironxl.amend(bundle_path, {"region_policies": {rid: {"expansion": "authorized"}}})
    b2 = ironxl.inspect(bundle_path)
    assert b2["version"] == 2 and b2["regions"][0]["expansion"] == "authorized"
    ironxl.rollback(bundle_path, 1)
    b3 = ironxl.inspect(bundle_path)
    assert b3["version"] == 3 and b3["regions"][0]["expansion"] == "proposed"
    assert [h["version"] for h in b3["history"]][-1] == 3
    with pytest.raises(ironxl.InvalidInputError):
        ironxl.amend(bundle_path, {"region_policies": {"nope": {"expansion": "authorized"}}})
    with pytest.raises(ironxl.InvalidInputError):
        ironxl.amend(bundle_path, {"region_policies": {rid: {"absence": "guess"}}})
