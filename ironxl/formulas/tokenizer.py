"""Lossless Excel formula tokenizer.

``"".join(t.text for t in tokenize(f)) == f`` holds for every input, so reference rewriting can
change exactly the reference tokens and nothing else (no regex substitution over formula text).
Formulas are handled in their OOXML storage form (no leading ``=``); a leading ``=`` is accepted
and emitted as a token of kind ``EQ``.
"""
from __future__ import annotations

import re
from dataclasses import dataclass

from .references import parse_ref

OPERAND = "OPERAND"      # reference, name, structured ref (subkind tells which)
NUMBER = "NUMBER"
TEXT = "TEXT"
BOOL = "BOOL"
ERROR = "ERROR"
FUNC = "FUNC"            # "SUM(" — name plus opening paren
OPEN = "OPEN"            # "("
CLOSE = "CLOSE"          # ")"
SEP = "SEP"              # "," argument separator or union operator
ARRAY = "ARRAY"          # "{...}" literal, opaque
PREFIX = "PREFIX"        # unary + / -
INFIX = "INFIX"
POSTFIX = "POSTFIX"      # %
WS = "WS"
EQ = "EQ"

# every Excel error literal: the one list (the writer and backends use it too)
ERRORS = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA",
          "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#UNKNOWN!", "#CONNECT!", "#BUSY!")

_NUM_RE = re.compile(r"^\d+(\.\d*)?([eE][+-]?\d+)?$|^\.\d+([eE][+-]?\d+)?$")
_WORD_CHARS = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_.$!:\\?")
_INFIX_TWO = ("<=", ">=", "<>")
_INFIX_ONE = "+-*/^&=<>:"


class TokenizeError(ValueError):
    pass


@dataclass
class Token:
    kind: str
    text: str
    sub: str = ""          # OPERAND: "ref" | "name" | "structured" ; SEP: "arg" | "union"


def _read_bracket(s: str, i: int) -> int:
    """s[i] == '['; return index just past the matching ']' (nesting aware, ' escapes ')."""
    depth = 0
    while i < len(s):
        ch = s[i]
        if ch == "'" and depth > 0 and i + 1 < len(s):
            i += 2
            continue
        if ch == "[":
            depth += 1
        elif ch == "]":
            depth -= 1
            if depth == 0:
                return i + 1
        i += 1
    raise TokenizeError("unterminated '[' in formula")


def _read_quoted(s: str, i: int, q: str) -> int:
    """s[i] == q; return index past closing quote (doubled quote escapes)."""
    i += 1
    while i < len(s):
        if s[i] == q:
            if i + 1 < len(s) and s[i + 1] == q:
                i += 2
                continue
            return i + 1
        i += 1
    raise TokenizeError(f"unterminated {q} in formula")


def _classify_operand(text: str) -> str:
    if "[" in text and not text.startswith("[") and not text.startswith("'["):
        return "structured"
    if parse_ref(text) is not None:
        return "ref"
    return "name"


def tokenize(formula: str) -> list[Token]:
    s = formula
    toks: list[Token] = []
    i = 0
    n = len(s)
    # stack of contexts: "func" or "paren"
    stack: list[str] = []

    def prev_significant() -> Token | None:
        for t in reversed(toks):
            if t.kind != WS:
                return t
        return None

    def operand_expected() -> bool:
        p = prev_significant()
        return p is None or p.kind in (INFIX, PREFIX, OPEN, FUNC, SEP, EQ)

    if s.startswith("="):
        toks.append(Token(EQ, "="))
        i = 1

    while i < n:
        ch = s[i]
        if ch in " \t\r\n":
            j = i
            while j < n and s[j] in " \t\r\n":
                j += 1
            toks.append(Token(WS, s[i:j]))
            i = j
            continue
        if ch == '"':
            j = _read_quoted(s, i, '"')
            toks.append(Token(TEXT, s[i:j]))
            i = j
            continue
        if ch == "{":
            j = i + 1
            while j < n and s[j] != "}":
                j = _read_quoted(s, j, '"') if s[j] == '"' else j + 1
            if j >= n:
                raise TokenizeError("unterminated array constant")
            toks.append(Token(ARRAY, s[i:j + 1]))
            i = j + 1
            continue
        if ch == "#":
            up = s[i:].upper()
            for e in ERRORS:
                if up.startswith(e):
                    toks.append(Token(ERROR, s[i:i + len(e)]))
                    i += len(e)
                    break
            else:
                raise TokenizeError(f"unknown error literal at {i}")
            continue
        if ch == "(":
            toks.append(Token(OPEN, ch))
            stack.append("paren")
            i += 1
            continue
        if ch == ")":
            if not stack:
                raise TokenizeError("unbalanced ')'")
            kind = stack.pop()
            toks.append(Token(CLOSE, ch, "func" if kind == "func" else "paren"))
            i += 1
            continue
        if ch in ",;":
            sub = "arg" if stack and stack[-1] == "func" else "union"
            toks.append(Token(SEP, ch, sub))
            i += 1
            continue
        if ch == "%":
            toks.append(Token(POSTFIX, ch))
            i += 1
            continue
        two = s[i:i + 2]
        if two in _INFIX_TWO:
            toks.append(Token(INFIX, two))
            i += 2
            continue
        if ch in "+-" and operand_expected():
            toks.append(Token(PREFIX, ch))
            i += 1
            continue
        if ch in _INFIX_ONE and not (ch == ":" and operand_expected()):
            toks.append(Token(INFIX, ch))
            i += 1
            continue
        # operand / function word
        j = i
        if ch == "'":
            j = _read_quoted(s, i, "'")
        elif ch == "[":
            j = _read_bracket(s, i)
        while j < n:
            c = s[j]
            if c in _WORD_CHARS or c > "\x7f":    # unquoted sheet and defined names may be non-ASCII
                j += 1
            elif c == "[":
                j = _read_bracket(s, j)
            elif c == "#" and j > i and s[j - 1] == "!":
                up = s[j:].upper()
                if up.startswith("#REF!"):
                    j += 5
                else:
                    break
            elif c in "+-" and j > i and s[j - 1] in "eE" and _NUM_RE.match(s[i:j] + "0") \
                    and s[i:j - 1].replace(".", "").isdigit():
                j += 1
            else:
                break
        word = s[i:j]
        if not word:
            raise TokenizeError(f"unexpected character {ch!r} at {i}")
        # a word may have swallowed a trailing ':' range operator (e.g. "A1:" before OFFSET())
        if j < n and s[j] == "(":
            if ":" in word or "!" in word:
                # e.g. "A1:INDEX(" -> operand "A1", infix ":", func "INDEX("
                k = word.rfind(":")
                if k > 0:
                    left = word[:k]
                    toks.append(Token(OPERAND, left, _classify_operand(left)))
                    toks.append(Token(INFIX, ":"))
                    word = word[k + 1:]
            toks.append(Token(FUNC, word + "("))
            stack.append("func")
            i = j + 1
            continue
        if word.endswith(":") and len(word) > 1:
            left = word[:-1]
            toks.append(Token(OPERAND, left, _classify_operand(left)))
            toks.append(Token(INFIX, ":"))
            i = j
            continue
        up = word.upper()
        if up in ("TRUE", "FALSE"):
            toks.append(Token(BOOL, word))
        elif _NUM_RE.match(word):
            toks.append(Token(NUMBER, word))
        else:
            toks.append(Token(OPERAND, word, _classify_operand(word)))
        i = j
    if stack:
        raise TokenizeError("unbalanced '('")
    return toks


def render(tokens: list[Token]) -> str:
    return "".join(t.text for t in tokens)


def function_name(func_text: str) -> str:
    """Upper-case name of a FUNC token ("_xlfn.XLOOKUP(" -> "XLOOKUP")."""
    return func_text[:-1].upper().removeprefix("_XLFN.").removeprefix("_XLWS.")
