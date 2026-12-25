"""Typed expression tree for Excel formulas (Pratt parser over the lossless token stream)."""
from __future__ import annotations

from dataclasses import dataclass, field

from . import tokenizer as T
from .references import Ref, parse_ref


class ParseError(ValueError):
    pass


@dataclass
class Node:
    pass


@dataclass
class Num(Node):
    value: float


@dataclass
class Str(Node):
    value: str


@dataclass
class Bool(Node):
    value: bool


@dataclass
class Err(Node):
    code: str


@dataclass
class RefNode(Node):
    ref: Ref
    text: str


@dataclass
class Name(Node):
    name: str


@dataclass
class Structured(Node):
    text: str


@dataclass
class Func(Node):
    name: str
    args: list[Node] = field(default_factory=list)


@dataclass
class Unary(Node):
    op: str
    operand: Node


@dataclass
class Binary(Node):
    op: str
    left: Node
    right: Node


@dataclass
class Percent(Node):
    operand: Node


@dataclass
class ArrayLit(Node):
    text: str


@dataclass
class Missing(Node):
    pass


@dataclass
class Union(Node):
    items: list[Node]


# binding powers (higher binds tighter)
_INFIX_BP = {
    "=": 10, "<>": 10, "<": 10, ">": 10, "<=": 10, ">=": 10,
    "&": 20,
    "+": 30, "-": 30,
    "*": 40, "/": 40,
    "^": 50,
    " ": 80,   # intersection
    ":": 90,
}
_PREFIX_BP = 60
_POSTFIX_BP = 55


class _Parser:
    def __init__(self, tokens: list[T.Token]):
        toks = [t for t in tokens if t.kind != T.EQ]
        # whitespace between two operand-ish tokens is the intersection operator
        out: list[T.Token] = []
        for idx, t in enumerate(toks):
            if t.kind == T.WS:
                prev = out[-1] if out else None
                nxt = next((x for x in toks[idx + 1:] if x.kind != T.WS), None)
                if prev is not None and nxt is not None and prev.kind in (T.OPERAND, T.CLOSE) and \
                        nxt.kind in (T.OPERAND, T.OPEN, T.FUNC):
                    out.append(T.Token(T.INFIX, " "))
                continue
            out.append(t)
        self.toks = out
        self.i = 0

    def peek(self) -> T.Token | None:
        return self.toks[self.i] if self.i < len(self.toks) else None

    def next(self) -> T.Token:
        t = self.peek()
        if t is None:
            raise ParseError("unexpected end of formula")
        self.i += 1
        return t

    def parse(self) -> Node:
        if not self.toks:
            raise ParseError("empty formula")
        node = self.expr(0)
        if self.peek() is not None:
            raise ParseError(f"unexpected token {self.peek().text!r}")
        return node

    def expr(self, min_bp: int) -> Node:
        left = self.nud()
        while True:
            t = self.peek()
            if t is None:
                break
            if t.kind == T.POSTFIX:
                if _POSTFIX_BP < min_bp:
                    break
                self.next()
                left = Percent(left)
                continue
            if t.kind != T.INFIX:
                break
            bp = _INFIX_BP[t.text]
            if bp <= min_bp:      # all Excel binary operators are left-associative
                break
            self.next()
            right = self.expr(bp)
            left = Binary(t.text, left, right)
        return left

    def nud(self) -> Node:
        t = self.next()
        k = t.kind
        if k == T.NUMBER:
            return Num(float(t.text))
        if k == T.TEXT:
            return Str(t.text[1:-1].replace('""', '"'))
        if k == T.BOOL:
            return Bool(t.text.upper() == "TRUE")
        if k == T.ERROR:
            return Err(t.text.upper())
        if k == T.ARRAY:
            return ArrayLit(t.text)
        if k == T.OPERAND:
            if t.sub == "ref":
                return RefNode(parse_ref(t.text), t.text)
            if t.sub == "structured":
                return Structured(t.text)
            return Name(t.text)
        if k == T.PREFIX:
            return Unary(t.text, self.expr(_PREFIX_BP))
        if k == T.OPEN:
            items = [self.expr(0)]
            while self.peek() is not None and self.peek().kind == T.SEP:
                self.next()
                items.append(self.expr(0))
            c = self.next()
            if c.kind != T.CLOSE:
                raise ParseError("expected ')'")
            return items[0] if len(items) == 1 else Union(items)
        if k == T.FUNC:
            name = t.text[:-1].upper()
            for p in ("_XLFN._XLWS.", "_XLFN.", "_XLWS."):
                if name.startswith(p):
                    name = name[len(p):]
            args: list[Node] = []
            if self.peek() is not None and self.peek().kind == T.CLOSE:
                self.next()
                return Func(name, args)
            while True:
                p = self.peek()
                if p is not None and p.kind in (T.SEP, T.CLOSE):
                    args.append(Missing())
                else:
                    args.append(self.expr(0))
                c = self.next()
                if c.kind == T.CLOSE:
                    break
                if c.kind != T.SEP:
                    raise ParseError(f"expected ',' or ')' in {name}")
            return Func(name, args)
        raise ParseError(f"unexpected token {t.text!r}")


def parse(formula: str) -> Node:
    return _Parser(T.tokenize(formula)).parse()


def walk(node: Node):
    yield node
    for child in _children(node):
        yield from walk(child)


def _children(node: Node):
    if isinstance(node, Func):
        return node.args
    if isinstance(node, Unary):
        return [node.operand]
    if isinstance(node, Percent):
        return [node.operand]
    if isinstance(node, Binary):
        return [node.left, node.right]
    if isinstance(node, Union):
        return node.items
    return []
