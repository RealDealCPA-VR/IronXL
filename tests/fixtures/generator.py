"""Synthetic fixture generator with ground truth.

``annual_report()`` builds the PRD section-10 reference: a trial balance, a classified income
statement linked to it, monthly metrics with a chart, named ranges, a hidden controls sheet,
validation, conditional formatting and standard formats. ``GROUND_TRUTH`` records the roles and
regions a correct compiler must infer. Other builders cover the mandatory fixture families.
"""
from __future__ import annotations

import csv
import io
import json
import zipfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

MONEY = '#,##0.00;(#,##0.00)'
HEAD_FILL = PatternFill("solid", fgColor="FF1F3864")
HEAD_FONT = Font(b=True, color="FFFFFFFF")
TOTAL_BORDER = Border(top=Side(style="thin"), bottom=Side(style="double"))

TB_2025 = [
    ("Sales Revenue", "Revenue", 950000.00),
    ("Service Revenue", "Revenue", 120000.00),
    ("Cost of Goods Sold", "COGS", 410000.00),
    ("Rent", "Expense", 60000.00),
    ("Salaries", "Expense", 240000.00),
    ("Insurance", "Expense", 18000.00),
    ("Utilities", "Expense", 9600.00),
    ("Marketing", "Expense", 35000.00),
]
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

GROUND_TRUTH = {
    "regions": {
        ("TB", "records"): {"first_row": 4, "last_row": 11, "rows": 8, "group": "type"},
        ("Income Statement", "mirror", "Revenue"): {"first_row": 6, "last_row": 7},
        ("Income Statement", "mirror", "Cost of Sales"): {"first_row": 11, "last_row": 11},
        ("Income Statement", "mirror", "Operating Expenses"): {"first_row": 16, "last_row": 20},
        ("Monthly", "records"): {"first_row": 4, "last_row": 15},
    },
    "roles": {
        "TB!C4": "input", "TB!A4": "row_key", "TB!C12": "summary", "Income Statement!B6": "formula",
        "Income Statement!B8": "summary", "Monthly!B4": "input", "Monthly!D4": "formula",
        "Controls!B3": "control", "Income Statement!C6": "historical",
    },
}


def _header(ws, row, labels):
    for i, lab in enumerate(labels, start=1):
        c = ws.cell(row, i, lab)
        c.fill, c.font = HEAD_FILL, HEAD_FONT
        c.alignment = Alignment(horizontal="center")


def annual_report(path: str | Path, *, year: int = 2025) -> Path:
    wb = Workbook()
    tb = wb.active
    tb.title = "TB"
    tb["A1"] = f"Trial Balance — FY{year}"
    tb["A1"].font = Font(b=True, size=14)
    tb["A2"] = "Amounts in USD"
    _header(tb, 3, ["Account", "Type", "Balance"])
    for i, (acct, typ, amt) in enumerate(TB_2025, start=4):
        tb.cell(i, 1, acct)
        tb.cell(i, 2, typ)
        c = tb.cell(i, 3, amt)
        c.number_format = MONEY
    last = 3 + len(TB_2025)
    tb.cell(last + 1, 1, "Total").font = Font(b=True)
    t = tb.cell(last + 1, 3, f"=SUM(C4:C{last})")
    t.number_format, t.font, t.border = MONEY, Font(b=True), TOTAL_BORDER
    tb.column_dimensions["A"].width = 28
    tb.column_dimensions["C"].width = 16
    dv = DataValidation(type="list", formula1='"Revenue,COGS,Expense"', allow_blank=False)
    tb.add_data_validation(dv)
    dv.add(f"B4:B{last}")
    tb.conditional_formatting.add(f"C4:C{last}", CellIsRule(operator="lessThan", formula=["0"],
                                                            font=Font(color="FFC00000")))
    tb["A4"].comment = Comment("Mapped from GL 4000-4099", "IronXL fixture")

    inc = wb.create_sheet("Income Statement")
    inc["A1"] = "Income Statement"
    inc["A1"].font = Font(b=True, size=14)
    inc["A2"] = f"For the year ended December 31, {year}"
    inc.cell(3, 2, f"FY{year}").font = Font(b=True)
    inc.cell(3, 3, f"FY{year - 1}").font = Font(b=True)
    prior = {"Sales Revenue": 880000, "Service Revenue": 101000, "Cost of Goods Sold": 395000, "Rent": 58000,
             "Salaries": 226000, "Insurance": 17000, "Utilities": 9100, "Marketing": 30500}

    def line(row, acct, tb_row):
        inc.cell(row, 1, acct).alignment = Alignment(indent=1)
        c = inc.cell(row, 2, f"=TB!C{tb_row}")
        c.number_format = MONEY
        p = inc.cell(row, 3, prior[acct])
        p.number_format = MONEY

    inc["A5"] = "Revenue"
    inc["A5"].font = Font(b=True)
    line(6, "Sales Revenue", 4)
    line(7, "Service Revenue", 5)
    inc["A8"] = "Total Revenue"
    for col in "BC":
        c = inc[f"{col}8"]
        c.value = f"=SUM({col}6:{col}7)"
        c.number_format, c.font, c.border = MONEY, Font(b=True), TOTAL_BORDER
    inc["A10"] = "Cost of Sales"
    inc["A10"].font = Font(b=True)
    line(11, "Cost of Goods Sold", 6)
    inc["A12"] = "Gross Profit"
    for col in "BC":
        inc[f"{col}12"] = f"={col}8-{col}11"
        inc[f"{col}12"].number_format = MONEY
        inc[f"{col}12"].font = Font(b=True)
    inc["A15"] = "Operating Expenses"
    inc["A15"].font = Font(b=True)
    for i, (acct, tb_row) in enumerate([("Rent", 7), ("Salaries", 8), ("Insurance", 9), ("Utilities", 10),
                                         ("Marketing", 11)]):
        line(16 + i, acct, tb_row)
    inc["A21"] = "Total Operating Expenses"
    for col in "BC":
        c = inc[f"{col}21"]
        c.value = f"=SUM({col}16:{col}20)"
        c.number_format, c.font, c.border = MONEY, Font(b=True), TOTAL_BORDER
    inc["A23"] = "Net Income"
    inc["A23"].font = Font(b=True)
    for col in "BC":
        c = inc[f"{col}23"]
        c.value = f"={col}12-{col}21"
        c.number_format, c.font, c.border = MONEY, Font(b=True), TOTAL_BORDER
    inc.column_dimensions["A"].width = 30
    inc.column_dimensions["B"].width = 16
    inc.column_dimensions["C"].width = 16

    mon = wb.create_sheet("Monthly")
    mon["A1"] = f"Monthly Metrics {year}"
    mon["A1"].font = Font(b=True, size=14)
    _header(mon, 3, ["Month", "Revenue", "Expenses", "Net"])
    for i, m in enumerate(MONTHS, start=4):
        mon.cell(i, 1, m)
        mon.cell(i, 2, 80000 + 1500 * i).number_format = MONEY
        mon.cell(i, 3, 60000 + 900 * i).number_format = MONEY
        mon.cell(i, 4, f"=B{i}-C{i}").number_format = MONEY
    mon["A16"] = "Total"
    mon["A16"].font = Font(b=True)
    for col in "BCD":
        c = mon[f"{col}16"]
        c.value = f"=SUM({col}4:{col}15)"
        c.number_format, c.font, c.border = MONEY, Font(b=True), TOTAL_BORDER
    chart = BarChart()
    chart.title = "Monthly Net"
    chart.add_data(Reference(mon, min_col=4, min_row=3, max_row=15), titles_from_data=True)
    chart.set_categories(Reference(mon, min_col=1, min_row=4, max_row=15))
    mon.add_chart(chart, "F3")

    ctl = wb.create_sheet("Controls")
    ctl.sheet_state = "hidden"
    ctl["A1"] = "Control checks"
    ctl["A3"] = "TB vs IS difference"
    ctl["B3"] = "=TB!C12-('Income Statement'!B8+'Income Statement'!B11+'Income Statement'!B21)"
    ctl["A4"] = "IS total check"
    ctl["B4"] = "=ROUND(NetIncome-('Income Statement'!B12-'Income Statement'!B21),2)"

    wb.defined_names["NetIncome"] = DefinedName("NetIncome", attr_text="'Income Statement'!$B$23")
    wb.defined_names["TB_Balances"] = DefinedName("TB_Balances", attr_text=f"TB!$C$4:$C${last}")
    wb.defined_names["Months"] = DefinedName("Months", attr_text="Monthly!$A$4:$A$15")
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    wb.save(p)
    return p


def write_csv(path: str | Path, header: list[str], rows: list[list]) -> Path:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    with open(p, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(header)
        w.writerows(rows)
    return p


def tb_2026_rows(*, include_insurance: bool = False, alias_rent: bool = True, zero_account: str = "Utilities"):
    """Section-10 dataset: reordered columns, renamed Rent, new Software, absent Insurance, one zero."""
    rows = [
        [1_010_000.00, "Sales Revenue", "Revenue"],
        [131_500.00, "Service Revenue", "Revenue"],
        [433_250.00, "Cost of Goods Sold", "COGS"],
        [63_000.00, "Office Rent" if alias_rent else "Rent", "Expense"],
        [252_400.00, "Salaries", "Expense"],
        [0, zero_account, "Expense"],
        [38_900.00, "Marketing", "Expense"],
        [14_200.00, "Software", "Expense"],
    ]
    if include_insurance:
        rows.insert(5, [19_250.00, "Insurance", "Expense"])
    return ["amount", "account_name", "category"], rows


def monthly_2026_rows(months: int = 9):
    return ["month", "expenses", "revenue"], [
        [f"2026-{i:02d}", 61000 + 800 * i, 84000 + 1700 * i] for i in range(1, months + 1)]


def flat_table(path: str | Path, n: int = 20) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    _header(ws, 1, ["SKU", "Qty", "Price", "Amount"])
    for i in range(2, n + 2):
        ws.cell(i, 1, f"SKU-{i:04d}")
        ws.cell(i, 2, i * 3)
        ws.cell(i, 3, 9.5 + i)
        ws.cell(i, 4, f"=B{i}*C{i}")
    ws.cell(n + 2, 1, "Total")
    ws.cell(n + 2, 4, f"=SUM(D2:D{n + 1})")
    tab = Table(displayName="Items", ref=f"A1:D{n + 1}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tab)
    wb.save(path)
    return Path(path)


def add_part(src: str | Path, dst: str | Path, parts: dict[str, bytes], *, content_types: dict[str, str] | None = None,
             macro: bool = False) -> Path:
    """Copy a package adding raw parts (used for macro, unknown-part and adversarial fixtures)."""
    src, dst = Path(src), Path(dst)
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                txt = data.decode()
                for part, ct in (content_types or {}).items():
                    txt = txt.replace("</Types>", f'<Override PartName="/{part}" ContentType="{ct}"/></Types>')
                if macro:
                    txt = txt.replace("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                                      "application/vnd.ms-excel.sheet.macroEnabled.main+xml")
                    if 'Extension="bin"' not in txt:
                        txt = txt.replace("<Default ", '<Default Extension="bin" ContentType='
                                          '"application/vnd.ms-office.vbaProject"/><Default ', 1)
                data = txt.encode()
            if macro and info.filename == "xl/_rels/workbook.xml.rels":
                data = data.decode().replace(
                    "</Relationships>", '<Relationship Id="rIdVBA1" Type="http://schemas.microsoft.com/office/2006/'
                    'relationships/vbaProject" Target="vbaProject.bin"/></Relationships>').encode()
            zout.writestr(info, data)
        for name, data in parts.items():
            zout.writestr(name, data)
    return dst


def macro_workbook(path: str | Path, tmp: str | Path) -> Path:
    base = annual_report(Path(tmp) / "base_macro.xlsx")
    return add_part(base, path, {"xl/vbaProject.bin": b"\xd0\xcf\x11\xe0FAKE-VBA-PROJECT" + bytes(64)}, macro=True)


def unknown_part_workbook(path: str | Path, tmp: str | Path) -> Path:
    base = annual_report(Path(tmp) / "base_unknown.xlsx")
    return add_part(base, path, {"xl/vendorExtension/data.bin": b"opaque vendor payload \x00\x01\x02",
                                 "customXml/item1.xml": b"<root xmlns='urn:x'><v>keep me</v></root>"},
                    content_types={"xl/vendorExtension/data.bin": "application/vnd.example.vendor-data"})


if __name__ == "__main__":  # pragma: no cover
    import sys
    out = Path(sys.argv[1] if len(sys.argv) > 1 else "fixtures_out")
    out.mkdir(exist_ok=True)
    annual_report(out / "reference.xlsx")
    write_csv(out / "tb_2026.csv", *tb_2026_rows())
    write_csv(out / "monthly_2026.csv", *monthly_2026_rows())
    print(json.dumps({"written": str(out)}))


def side_by_side(path: str | Path, *, side_rows: int = 9, side_below: bool = False) -> Path:
    """Two independent tables sharing worksheet rows: accounts in A:B, a rate table in E:F."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    _header(ws, 1, ["Account", "Amount"])
    accts = [("Cash", 1000), ("Receivables", 2500), ("Inventory", 4200), ("Prepaids", 300), ("Equipment", 9000),
             ("Deposits", 150)]
    for i, (a, v) in enumerate(accts, start=2):
        ws.cell(i, 1, a)
        ws.cell(i, 2, v)
    ws.cell(8, 1, "Total")
    ws.cell(8, 2, "=SUM(B2:B7)")
    top = 12 if side_below else 1
    ws.cell(top, 5, "Code").font = Font(bold=True)
    ws.cell(top, 6, "Rate").font = Font(bold=True)
    for j in range(side_rows):
        ws.cell(top + 1 + j, 5, f"R{j + 1:02d}")
        ws.cell(top + 1 + j, 6, round(0.01 * (j + 1), 2))
    wb.save(path)
    return Path(path)
