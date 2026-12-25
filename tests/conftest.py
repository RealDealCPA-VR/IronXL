import json
import os
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).parent / "fixtures"))

# Microsoft Excel takes part in every verification wherever it is installed. The suite runs without it unless
# asked (IRONXL_EXCEL=1 python -m pytest), so that a plain run does not start Excel a few hundred times.
os.environ.setdefault("IRONXL_EXCEL", "0")

import generator as G  # noqa: E402

import ironxl  # noqa: E402


@pytest.fixture
def ws(tmp_path):
    return tmp_path


@pytest.fixture
def reference(tmp_path):
    return G.annual_report(tmp_path / "reference.xlsx")


@pytest.fixture
def bundle_path(tmp_path, reference):
    out = tmp_path / "report.ixl"
    ironxl.learn(reference, out=out)
    return out


def region_ids(bundle_or_path):
    b = bundle_or_path if not isinstance(bundle_or_path, (str, Path)) else ironxl.runtime.api._bundle(bundle_or_path)[0]
    return {(r.sheet, r.title): r.id for r in b.blueprint.regions}


def section10_rules(bundle_path) -> dict:
    ids = region_ids(bundle_path)
    tb = next(v for (s, _t), v in ids.items() if s == "TB")
    mon = next(v for (s, _t), v in ids.items() if s == "Monthly")
    return {
        "aliases": {tb: {"Office Rent": "Rent"}},
        "region_policies": {tb: {"expansion": "authorized"}, mon: {"absence": "remove"}},
        "historical": {f"{rid}:fy2024": {"policy": "rollforward"} for (s, _t), rid in ids.items()
                       if s == "Income Statement"},
    }


@pytest.fixture
def amended(tmp_path, bundle_path):
    rules = tmp_path / "rules.json"
    rules.write_text(json.dumps(section10_rules(bundle_path)))
    ironxl.amend(bundle_path, rules)
    return bundle_path


@pytest.fixture
def data2026(tmp_path):
    tb = G.write_csv(tmp_path / "tb_2026.csv", *G.tb_2026_rows())
    tbf = G.write_csv(tmp_path / "tb_2026_full.csv", *G.tb_2026_rows(include_insurance=True))
    mon = G.write_csv(tmp_path / "monthly_2026.csv", *G.monthly_2026_rows())
    return {"tb": tb, "tb_full": tbf, "monthly": mon}
