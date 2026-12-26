"""Directed dependency graph over cells and ranges.

Nodes are formula cells; edges point from a formula cell to every reference it reads (cells or
ranges, across sheets and through defined names). Range containment is answered with a per-column
sorted index so that dependents of a cell can be found without enumerating ranges cell by cell.
"""
from __future__ import annotations

import bisect
from collections import defaultdict
from dataclasses import dataclass, field

from . import tokenizer as T
from .references import parse_ref, sheet_key

CellKey = tuple[str, int, int]  # (sheet, row, col)


@dataclass
class FormulaInfo:
    key: CellKey
    formula: str
    refs: list[tuple[str, int, int, int, int]] = field(default_factory=list)  # sheet,r1,c1,r2,c2
    names: list[str] = field(default_factory=list)
    functions: list[str] = field(default_factory=list)
    external: bool = False
    dynamic: bool = False          # INDIRECT/OFFSET or a computed range end — dependencies not statically known
    three_d: bool = False
    unresolved: bool = False       # reads cells the graph cannot place: a table reference (Table1[Col], a bare
                                   # table name), an unknown name, or a defined name with relative references
    ref_errors: int = 0
    parse_error: str | None = None

    @property
    def opaque(self) -> bool:
        """Reads cells not statically known: the graph makes it a dependent of every cell."""
        return self.dynamic or self.three_d or self.unresolved or self.parse_error is not None


DYNAMIC_FUNCS = {"INDIRECT", "OFFSET"}      # build references at run time
VOLATILE_FUNCS = {"NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY", "OFFSET", "INDIRECT", "INFO", "CELL"}
# results that depend on when, where or by whom the workbook is calculated, not only on its cells: a stored
# result is a snapshot, never evidence (two correct calculations at different times or paths differ)
UNREPEATABLE_FUNCS = {"NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY", "INFO", "CELL"}


def analyse_formula(key: CellKey, formula: str, resolve_name=None) -> FormulaInfo:
    info = FormulaInfo(key, formula)
    try:
        _scan(info, formula, key[0], resolve_name, set(), top=True)
    except T.TokenizeError as exc:
        info.parse_error = str(exc)
    return info


def relative_refs(text: str) -> bool:
    """Whether ``text`` (a defined name's formula) has a relative reference; False if it does not tokenize."""
    try:
        return any(t.sub == "ref" and parse_ref(t.text).relative for t in T.tokenize(text.lstrip("=")))
    except T.TokenizeError:
        return False


def _scan(info: FormulaInfo, text: str, sheet: str, resolve_name, seen: set, top: bool) -> None:
    """Record what ``text`` reads; defined names are followed (recursively, each once)."""
    for t in T.tokenize(text):
        if t.kind == T.FUNC:
            fname = T.function_name(t.text)
            if top:
                info.functions.append(fname)
            info.dynamic |= fname in DYNAMIC_FUNCS
        elif t.kind == T.INFIX and t.text == ":":       # a range end computed at run time (A1:INDEX(...))
            info.dynamic = True
        elif t.kind == T.ERROR and t.text.upper() == "#REF!":
            info.ref_errors += top
        elif t.kind == T.OPERAND and t.sub == "ref":
            ref = parse_ref(t.text)
            if ref.is_error:
                info.ref_errors += top
            elif ref.is_external:
                info.external = True
            elif ref.is_3d:
                info.three_d = True
            else:
                info.refs.append((ref.resolved_sheet(sheet), *ref.bounds()))
        elif t.kind == T.OPERAND and t.sub == "structured":
            info.unresolved = True
            if top:
                info.names.append(t.text.split("[", 1)[0])
        elif t.kind == T.OPERAND and t.text[:6].lower() != "_xlpm.":    # LET/LAMBDA parameters are local
            if top:
                info.names.append(t.text)
            target = resolve_name(t.text, sheet) if resolve_name is not None else None
            if resolve_name is not None and target is None:
                info.unresolved = True          # not a defined name: a table name (=SUM(Tb)) reads its table
            elif target and t.text.lower() not in seen:
                seen.add(t.text.lower())
                info.unresolved |= relative_refs(target)    # read relative to the cell using the name
                try:
                    _scan(info, target.lstrip("="), sheet, resolve_name, seen, False)
                except T.TokenizeError:
                    info.dynamic = True


class DependencyGraph:
    def __init__(self):
        self.formulas: dict[CellKey, FormulaInfo] = {}
        # sheet -> col -> sorted rows of formula cells (for range -> formula-cells lookup)
        self._fcols: dict[str, dict[int, list[int]]] = defaultdict(lambda: defaultdict(list))
        self._dirty = True

    def add(self, info: FormulaInfo) -> None:
        self.formulas[info.key] = info
        self._dirty = True

    def _index(self):
        if not self._dirty:
            return
        self._fcols = defaultdict(lambda: defaultdict(list))
        self._sheet = {}                 # sheet names are matched caselessly, as Excel does
        for (s, r, c) in self.formulas:
            self._sheet[sheet_key(s)] = s
            self._fcols[sheet_key(s)][c].append(r)
        for s in self._fcols:
            for c in self._fcols[s]:
                self._fcols[s][c].sort()
        # reverse index: single cells by exact key; ranges bucketed per column (wide ranges kept apart)
        self._cell_readers: dict[CellKey, list[CellKey]] = defaultdict(list)
        self._col_readers: dict[tuple[str, int], list[tuple[int, int, CellKey]]] = defaultdict(list)
        self._wide_readers: dict[str, list[tuple[int, int, int, int, CellKey]]] = defaultdict(list)
        self._opaque = [key for key, info in self.formulas.items() if info.opaque]
        for key, info in self.formulas.items():
            for (s, r1, c1, r2, c2) in info.refs:
                s = sheet_key(s)
                if r1 == r2 and c1 == c2:
                    self._cell_readers[(s, r1, c1)].append(key)
                elif c2 - c1 < 64:
                    for c in range(c1, c2 + 1):
                        self._col_readers[(s, c)].append((r1, r2, key))
                else:
                    self._wide_readers[s].append((r1, c1, r2, c2, key))
        self._dirty = False

    def formula_cells_in(self, sheet: str, r1: int, c1: int, r2: int, c2: int) -> list[CellKey]:
        self._index()
        out = []
        s = sheet_key(sheet)
        for c, rows in self._fcols.get(s, {}).items():
            if c1 <= c <= c2:
                lo = bisect.bisect_left(rows, r1)
                hi = bisect.bisect_right(rows, r2)
                out.extend((self._sheet[s], r, c) for r in rows[lo:hi])
        return out

    def precedents(self, key: CellKey) -> list[CellKey]:
        """Formula cells ``key`` reads through its static references (opaque formulas add none)."""
        info = self.formulas.get(key)
        if not info:
            return []
        out = []
        for (s, r1, c1, r2, c2) in info.refs:
            out.extend(self.formula_cells_in(s, r1, c1, r2, c2))
        return out

    def dependents_of_cell(self, key: CellKey) -> list[CellKey]:
        """Formula cells statically reading ``key``; opaque formulas (INDIRECT, OFFSET, ...) are reached only
        through ``downstream``."""
        self._index()
        s, r, c = sheet_key(key[0]), key[1], key[2]
        out = list(self._cell_readers.get((s, r, c), ()))
        out += [dep for (r1, r2, dep) in self._col_readers.get((s, c), ()) if r1 <= r <= r2]
        out += [dep for (r1, c1, r2, c2, dep) in self._wide_readers.get(s, ()) if r1 <= r <= r2 and c1 <= c <= c2]
        return out

    def downstream(self, seeds: set[CellKey]) -> set[CellKey]:
        """All formula cells that (transitively) read any of ``seeds``; any change reaches every opaque formula."""
        self._index()
        seen = {k for k in self._opaque if len(seeds) > 1 or k not in seeds} if seeds else set()
        frontier = list(seeds) + list(seen)
        while frontier:
            for dep in self.dependents_of_cell(frontier.pop()):
                if dep not in seen:
                    seen.add(dep)
                    frontier.append(dep)
        return seen

    def cycles(self) -> list[list[CellKey]]:
        """Strongly connected components with >1 node or a self-loop (Tarjan, iterative)."""
        index: dict[CellKey, int] = {}
        low: dict[CellKey, int] = {}
        on: set[CellKey] = set()
        stack: list[CellKey] = []
        out: list[list[CellKey]] = []
        counter = 0
        succ_cache: dict[CellKey, list[CellKey]] = {}

        def succ(k):
            if k not in succ_cache:
                succ_cache[k] = self.precedents(k)
            return succ_cache[k]

        for root in self.formulas:
            if root in index:
                continue
            work = [(root, 0)]
            while work:
                node, i = work.pop()
                if i == 0:
                    index[node] = low[node] = counter
                    counter += 1
                    stack.append(node)
                    on.add(node)
                nxt = succ(node)
                recurse = False
                while i < len(nxt):
                    w = nxt[i]
                    i += 1
                    if w not in index:
                        work.append((node, i))
                        work.append((w, 0))
                        recurse = True
                        break
                    if w in on:
                        low[node] = min(low[node], index[w])
                if recurse:
                    continue
                if low[node] == index[node]:
                    comp = []
                    while True:
                        w = stack.pop()
                        on.discard(w)
                        comp.append(w)
                        if w == node:
                            break
                    if len(comp) > 1 or node in succ(node):
                        out.append(sorted(comp))
                if work:
                    parent = work[-1][0]
                    low[parent] = min(low[parent], low[node])
        return out
