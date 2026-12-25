"""The scoped garbage-collector freeze used during bulk work must leave the host process as it found it."""
from __future__ import annotations

import gc
import weakref

import generator as G
import ironxl
from ironxl.runtime import resources as R


class _Node:
    pass


def test_nothing_stays_frozen_after_api_calls(tmp_path):
    assert gc.get_freeze_count() == 0
    ref = G.annual_report(tmp_path / "reference.xlsx")
    b = ironxl.learn(ref, out=tmp_path / "r.ixl")
    assert gc.get_freeze_count() == 0
    ironxl.inspect(tmp_path / "r.ixl")
    assert gc.get_freeze_count() == 0 and gc.isenabled()
    assert b.blueprint.cells


def test_cyclic_garbage_frozen_mid_call_is_collected_afterwards():
    probe = {}

    @R.bulk
    def call():
        a, c = _Node(), _Node()
        a.other, c.other = c, a                 # a reference cycle: only the cyclic collector frees it
        probe["ref"] = weakref.ref(a)
        del a, c
        R.retain()                              # frozen while it is garbage
        assert gc.get_freeze_count() > 0

    call()
    assert gc.get_freeze_count() == 0
    gc.collect()
    assert probe["ref"]() is None


def test_nested_calls_unfreeze_only_at_the_outermost():
    @R.bulk
    def inner():
        R.retain()

    @R.bulk
    def outer():
        R.retain()
        inner()
        assert gc.get_freeze_count() > 0        # the inner call did not unfreeze the outer one's objects

    outer()
    assert gc.get_freeze_count() == 0


def test_a_host_that_freezes_or_disables_gc_is_left_alone():
    keep = [_Node() for _ in range(10)]
    gc.freeze()
    try:
        before = gc.get_freeze_count()
        R.bulk(R.retain)()
        assert gc.get_freeze_count() == before  # neither extended nor unfrozen
    finally:
        gc.unfreeze()
    gc.disable()
    try:
        R.bulk(R.retain)()
        assert not gc.isenabled() and gc.get_freeze_count() == 0
    finally:
        gc.enable()
    assert keep


def test_building_pauses_collection_and_restores_it():
    @R.bulk
    def call():
        with R.building():
            assert not gc.isenabled()
        assert gc.isenabled() and gc.get_freeze_count() > 0

    call()
    assert gc.isenabled() and gc.get_freeze_count() == 0
    with R.building():                          # outside an API call: no effect at all
        assert gc.isenabled()
    assert gc.get_freeze_count() == 0


def test_a_failing_build_restores_collection():
    @R.bulk
    def call():
        try:
            with R.building():
                raise ValueError("boom")
        except ValueError:
            pass
        assert gc.isenabled()

    call()
    assert gc.isenabled() and gc.get_freeze_count() == 0
