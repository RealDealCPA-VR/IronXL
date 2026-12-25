"""Scale-oriented serialisation must be byte-identical to the plain implementation it replaced.

Oracle: ``json.dumps(to_jsonable(obj), sort_keys=True, separators=(",", ":"), ensure_ascii=False)``, the
previous canonical form. Streaming, hashing, the bundle part and decoding must all agree with it, so
existing blueprints, plan seals and semantic hashes stay valid.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import zipfile

import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

import generator as G
import ironxl
from ironxl.ir import schema as S
from ironxl.ir.bundle import load_bundle


def _oracle(obj, exclude=()):
    data = S.to_jsonable(obj)
    if isinstance(data, dict) and exclude:
        data = {k: v for k, v in data.items() if k not in exclude}
    return json.dumps(data, sort_keys=True, separators=(",", ":"), ensure_ascii=False)


@pytest.fixture(scope="module")
def learned(tmp_path_factory):
    d = tmp_path_factory.mktemp("io")
    ref = G.annual_report(d / "reference.xlsx")
    b = ironxl.learn(ref, out=d / "r.ixl")
    return d, b


@pytest.mark.parametrize("stream_min", [1, 3, 256])
def test_streamed_blueprint_equals_plain_json(learned, monkeypatch, stream_min):
    monkeypatch.setattr(S, "_STREAM_MIN", stream_min)      # force streaming at every depth
    _d, b = learned
    bp = b.blueprint
    assert "".join(S.iter_canonical_json(bp)) == _oracle(bp)
    ex = bp.VOLATILE_FIELDS
    assert "".join(S.iter_canonical_json(bp, exclude=ex)) == _oracle(bp, ex)
    old_hash = hashlib.sha256(_oracle(bp, ex).encode()).hexdigest()
    assert bp.compute_semantic_hash() == old_hash == bp.semantic_hash


def test_bundle_part_is_the_canonical_document_and_round_trips(learned):
    d, b = learned
    with zipfile.ZipFile(d / "r.ixl") as z:
        stored = z.read("blueprint.json").decode("utf-8")
    assert stored == _oracle(b.blueprint)
    again = load_bundle(d / "r.ixl").blueprint
    assert _oracle(again) == _oracle(b.blueprint)
    assert again.compute_semantic_hash() == b.blueprint.semantic_hash


def test_decoded_records_share_repeated_strings(learned):
    d, _b = learned
    cells = load_bundle(d / "r.ixl").blueprint.cells
    from collections import Counter
    rid = Counter(c.region_id for c in cells if c.region_id).most_common(1)[0][0]
    same_region = [c for c in cells if c.region_id == rid]
    assert len(same_region) > 2
    assert all(c.region_id is same_region[0].region_id for c in same_region)
    assert all(c.sheet is same_region[0].sheet for c in same_region)


def test_flat_decoding_ignores_unknown_keys_like_before():
    rec = S.from_dict(S.CellRecord, {"sheet": "A", "ref": "B2", "row": 2, "col": 2, "kind": "n", "future": 1,
                                     "tags": ["x"]})
    assert rec.sheet == "A" and rec.tags == ["x"] and not hasattr(rec, "future")
    ev = S.from_dict(S.Evidence, {"kind": "k", "detail": "d"})
    assert ev.weight == 1.0


_leaf = st.one_of(st.none(), st.booleans(), st.integers(-10**12, 10**12),
                  st.floats(allow_nan=True, allow_infinity=True), st.text(max_size=8),
                  st.decimals(allow_nan=False, allow_infinity=False, places=2),
                  st.dates(min_value=dt.date(1990, 1, 1), max_value=dt.date(2100, 1, 1)))
_tree = st.recursive(_leaf, lambda ch: st.one_of(
    st.lists(ch, max_size=6), st.dictionaries(st.one_of(st.text(max_size=4), st.integers(0, 5)), ch, max_size=5)),
    max_leaves=40)


@settings(max_examples=300, deadline=None)
@given(_tree, st.integers(1, 4))
def test_streaming_matches_plain_json_on_arbitrary_trees(monkeypatch_tree, stream_min):
    old = S._STREAM_MIN
    S._STREAM_MIN = stream_min
    try:
        got = "".join(S.iter_canonical_json(monkeypatch_tree))
    finally:
        S._STREAM_MIN = old
    assert got == _oracle(monkeypatch_tree)


def _rules(bp):
    return {"region_policies": {bp.regions[0].id: {"expansion": "authorized"}}}


def test_history_is_stored_exactly_and_rollback_restores_it(learned, tmp_path):
    import shutil
    from ironxl.ir.bundle import HistoryEntry
    d, b = learned
    p = tmp_path / "a.ixl"
    shutil.copyfile(d / "r.ixl", p)
    v1 = load_bundle(p).blueprint
    v1_doc, v1_hash = _oracle(v1), v1.semantic_hash
    ironxl.amend(p, _rules(v1))
    loaded = load_bundle(p)
    assert loaded.blueprint.version == 2 and loaded.blueprint.semantic_hash != v1_hash
    assert isinstance(loaded.history[1], HistoryEntry)               # not decoded on load
    with zipfile.ZipFile(p) as z:
        assert z.read("history/v1.json").decode("utf-8") == v1_doc     # the exact previous document
    rb = ironxl.rollback(p, 1)
    assert rb.blueprint.version == 3
    skip = v1.VOLATILE_FIELDS + ("version", "parent_version")          # rollback renumbers: v1 becomes v3
    assert _oracle(rb.blueprint, skip) == _oracle(v1, skip)            # content of v1, restored exactly
    with zipfile.ZipFile(p) as z:
        assert {n for n in z.namelist() if n.startswith("history/")} == {"history/v1.json", "history/v2.json"}
        assert z.read("history/v1.json").decode("utf-8") == v1_doc     # copied through unchanged


def test_amend_never_modifies_a_callers_bundle(learned, tmp_path):
    d, _b = learned
    mine = load_bundle(d / "r.ixl")
    before = _oracle(mine.blueprint)
    out = ironxl.amend(mine, _rules(mine.blueprint), out=tmp_path / "x.ixl")
    assert out.blueprint is not mine.blueprint
    assert _oracle(mine.blueprint) == before


def test_decoding_never_aliases_the_callers_lists():
    data = {"sheet": "A", "ref": "B2", "row": 2, "col": 2, "kind": "n", "tags": []}
    rec = S.from_dict(S.CellRecord, data)
    rec.tags.append("changed")
    assert data["tags"] == []


_scalar = st.one_of(st.none(), st.booleans(), st.integers(-10**30, 10**30), st.floats(allow_nan=True, allow_infinity=True),
                    st.text(max_size=12), st.decimals(allow_nan=False, allow_infinity=False),
                    st.dates(), st.datetimes())
_record = st.builds(
    S.CellRecord, sheet=st.text(max_size=6), ref=st.text(max_size=6), row=st.integers(1, 10**6),
    col=st.integers(1, 16384), kind=st.sampled_from(["n", "s", "f", "b", "e", "blank"]),
    tags=st.lists(st.text(max_size=5), max_size=3), confidence=st.floats(allow_nan=True, allow_infinity=True),
    formula=st.one_of(st.none(), st.text(max_size=10)), value=st.one_of(_scalar, st.lists(_scalar, max_size=3),
                                                                     st.dictionaries(st.text(max_size=3), _scalar,
                                                                                     max_size=2)),
    cached=_scalar)


@settings(max_examples=400, deadline=None)
@given(st.lists(_record, max_size=6), st.integers(1, 3))
def test_record_encoder_matches_plain_json(records, stream_min):
    old = S._STREAM_MIN
    S._STREAM_MIN = stream_min
    try:
        assert "".join(S.iter_canonical_json(records)) == _oracle(records)
        for r in records:
            assert S._encode_record(r) == _oracle(r)
    finally:
        S._STREAM_MIN = old
