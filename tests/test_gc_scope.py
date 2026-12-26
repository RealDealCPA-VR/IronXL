"""The scoped garbage-collector freeze used during bulk work must leave the host process as it found it.

The scope's decisions are checked against a stub collector on every version. The tests against the real collector
need a permanent generation that only gc.freeze() fills; CPython 3.12 fills it itself (a few hundred objects at
start-up and after every full collection), so they are skipped there and the scope stands aside on 3.12."""
from __future__ import annotations

import gc
import sys
import weakref

import pytest

import generator as G
import ironxl
from ironxl.runtime import resources as R


_PY312 = sys.version_info[:2] == (3, 12)
real_gc = pytest.mark.skipif(_PY312, reason="CPython 3.12 puts objects in the permanent generation itself")


@pytest.fixture
def empty_permanent_generation():
    gc.unfreeze()
    assert gc.get_freeze_count() == 0


class _StubGC:
    def __init__(self, frozen: int, enabled: bool):
        self.frozen, self.enabled, self.log = frozen, enabled, []

    def isenabled(self):
        return self.enabled

    def get_freeze_count(self):
        return self.frozen

    def freeze(self):
        self.log.append("freeze")
        self.frozen += 10

    def unfreeze(self):
        self.log.append("unfreeze")
        self.frozen = 0

    def disable(self):
        self.log.append("disable")
        self.enabled = False

    def enable(self):
        self.log.append("enable")
        self.enabled = True


@pytest.mark.parametrize("frozen,enabled,expected", [
    (0, True, ["disable", "enable", "freeze", "freeze", "freeze", "unfreeze"]),   # owns: pause, freeze, release once
    (377, True, []),          # permanent generation not empty (a host's gc.freeze(), or CPython 3.12): hands off
    (0, False, []),           # collector disabled by the host: hands off
])
def test_scope_decisions(monkeypatch, frozen, enabled, expected):
    stub = _StubGC(frozen, enabled)
    monkeypatch.setattr(R, "_gc", stub)

    @R.bulk
    def call():
        with R.building():
            assert stub.enabled is (False if expected else enabled)
        R.retain()
        R.bulk(R.retain)()                      # nested call: no release until the outermost returns
        assert "unfreeze" not in stub.log

    call()
    assert stub.log == expected
    assert stub.enabled is enabled
    with R.building():                          # outside any API call: no effect
        R.retain()
    assert stub.log == expected


class _Node:
    pass


@real_gc
def test_api_calls_leave_the_permanent_generation_as_found(tmp_path):
    before = gc.get_freeze_count()               # 0 on most versions, a few hundred on CPython 3.12
    ref = G.annual_report(tmp_path / "reference.xlsx")
    b = ironxl.learn(ref, out=tmp_path / "r.ixl")
    assert gc.get_freeze_count() == before
    ironxl.inspect(tmp_path / "r.ixl")
    assert gc.get_freeze_count() == before and gc.isenabled()
    assert b.blueprint.cells


@real_gc
def test_nothing_stays_frozen_after_api_calls(tmp_path, empty_permanent_generation):
    ref = G.annual_report(tmp_path / "reference.xlsx")
    b = ironxl.learn(ref, out=tmp_path / "r.ixl")
    assert gc.get_freeze_count() == 0
    ironxl.inspect(tmp_path / "r.ixl")
    assert gc.get_freeze_count() == 0 and gc.isenabled()
    assert b.blueprint.cells


@real_gc
def test_cyclic_garbage_frozen_mid_call_is_collected_afterwards(empty_permanent_generation):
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


@real_gc
def test_nested_calls_unfreeze_only_at_the_outermost(empty_permanent_generation):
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


@real_gc
def test_a_host_that_freezes_or_disables_gc_is_left_alone():
    keep = [_Node() for _ in range(10)]
    gc.freeze()
    try:
        before = gc.get_freeze_count()
        R.bulk(R.retain)()
        after = gc.get_freeze_count()     # frozen objects freed meanwhile may lower it, never raise it
        assert 0 < after <= before        # neither extended nor unfrozen
    finally:
        gc.unfreeze()
    gc.disable()
    try:
        R.bulk(R.retain)()
        assert not gc.isenabled() and gc.get_freeze_count() == 0
    finally:
        gc.enable()
    assert keep


@real_gc
def test_building_pauses_collection_and_restores_it(empty_permanent_generation):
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


@real_gc
def test_a_failing_build_restores_collection(empty_permanent_generation):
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
