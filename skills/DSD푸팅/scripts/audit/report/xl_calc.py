"""정산표 엑셀의 수식을 엑셀 없이 계산한다(2026-11-28).

엔진이 openpyxl 로 만든 정산표(표준조서 8100B · WTB정산표 스킬)는 수식만 있고 계산된 값이 저장돼 있지 않다. 교육생 PC 에는
엑셀이 없을 수 있어(엑셀 COM 을 쓰지 않는다) 값이 비어 있는 수식 칸만 여기서 계산해 data_only 통합문서에 채운다.
저장된 값이 있는 칸은 그 값을 그대로 쓴다.

계산하는 것: 사칙연산 · 비교 · & · 셀 · 범위 · 열 전체(A:A) 참조(다른 시트 포함), SUM · SUMIF · SUMIFS · COUNTIF · IF · IFERROR ·
AND · OR · NOT · ABS · ROUND · MIN · MAX · INDEX · MATCH(정확히 일치). 계산하지 못한 칸은 비워 두고 개수와 까닭을 돌려준다.
(법인세 스킬 ctax.wp.formula 의 작은 계산기를 이 스킬 안에 옮겨 열 전체 참조 · 저장값 · 오류값을 더했다. 다른 스킬을 불러오지 않는다)
"""
from __future__ import annotations

import math
import re

from openpyxl.utils import column_index_from_string, get_column_letter

_SHEET = r"(?:'(?:[^']|'')+'!|[A-Za-z0-9_가-힣.]+!)?"
_TOKEN = re.compile(rf"""
    (?P<ws>\s+)
  | (?P<str>"(?:[^"]|"")*")
  | (?P<cols>{_SHEET}\$?[A-Z]{{1,3}}:\$?[A-Z]{{1,3}}(?![0-9A-Za-z(]))
  | (?P<ref>{_SHEET}\$?[A-Z]{{1,3}}\$?\d+(?::\$?[A-Z]{{1,3}}\$?\d+)?)
  | (?P<num>\d+(?:\.\d+)?(?:[eE][+-]?\d+)?%?)
  | (?P<func>[A-Z][A-Z0-9.]*)\(
  | (?P<bool>TRUE|FALSE)
  | (?P<op><>|<=|>=|[-+*/^&=<>(),])
""", re.X)


class FormulaError(Exception):
    pass


class XlError:
    """엑셀 오류값(#N/A · #DIV/0! 등). IFERROR 가 받고, 그 밖에서는 칸을 비운다."""

    def __init__(self, code: str):
        self.code = code

    def __repr__(self):
        return self.code


class Range:
    def __init__(self, values: list, cols: int = 1):
        self.values = values
        self.cols = cols


def _tokens(text: str):
    pos, out = 0, []
    while pos < len(text):
        m = _TOKEN.match(text, pos)
        if not m:
            raise FormulaError(f"읽지 못한 수식 조각: {text[pos:pos + 20]!r}")
        pos = m.end()
        kind = m.lastgroup
        if kind != "ws":
            out.append((kind, m.group(kind)))
    return out


def _num(v):
    if isinstance(v, XlError):
        raise _Err(v)
    if v is None or v == "":
        return 0
    if isinstance(v, bool):
        return 1 if v else 0
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, Range):
        raise FormulaError("범위를 숫자로 쓸 수 없습니다")
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        raise _Err(XlError("#VALUE!")) from None


class _Err(Exception):
    """계산 중 오류값을 위로 올린다(IFERROR 가 잡는다)."""

    def __init__(self, err: XlError):
        self.err = err


def _as_number(v):
    """조건 비교용 숫자. 숫자 꼴 글자(「10300」)도 숫자로 본다(엑셀 SUMIF 조건과 같다)."""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v
    try:
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return None


def _match(value, criterion) -> bool:
    if isinstance(criterion, str):
        m = re.match(r"^(<>|<=|>=|=|<|>)(.*)$", criterion)
        if m:
            op, rhs = m.groups()
            a, b = _as_number(value), _as_number(rhs)
            if a is None or b is None:
                a, b = str(value if value is not None else "").lower(), rhs.lower()
            return {"=": a == b, "<>": a != b, "<": a < b, ">": a > b, "<=": a <= b, ">=": a >= b}[op]
        a, b = _as_number(value), _as_number(criterion)
        if a is not None and b is not None and criterion.strip():
            return a == b
        return str(value if value is not None else "").strip().lower() == criterion.strip().lower()
    if criterion is None or criterion == "":
        return value is None or value == ""
    a, b = _as_number(value), _as_number(criterion)
    return a is not None and b is not None and a == b


class Book:
    """수식 통합문서(wf)와 저장값 통합문서(wv)를 함께 본다. 저장값이 있으면 그 값, 없으면 수식을 계산한다."""

    def __init__(self, wf, wv):
        self.wf, self.wv = wf, wv
        self.cache: dict[tuple[str, int, int], object] = {}
        self.stack: set[tuple[str, int, int]] = set()

    def cell(self, sheet: str, r: int, c: int):
        key = (sheet, r, c)
        if key in self.cache:
            return self.cache[key]
        if sheet not in self.wf.sheetnames:
            raise FormulaError(f"없는 시트: {sheet}")
        raw = self.wf[sheet].cell(r, c).value
        if not (isinstance(raw, str) and raw.startswith("=")):
            v = raw
        else:
            saved = self.wv[sheet].cell(r, c).value
            if saved is not None:
                v = saved
            else:
                if key in self.stack:
                    raise FormulaError(f"순환 참조: {sheet}!{get_column_letter(c)}{r}")
                self.stack.add(key)
                try:
                    v = _Parser(self, sheet, _tokens(raw[1:])).parse()
                except _Err as e:
                    v = e.err
                finally:
                    self.stack.discard(key)
                if isinstance(v, Range):
                    v = v.values[0] if len(v.values) == 1 else XlError("#VALUE!")
        self.cache[key] = v
        return v

    def ref(self, sheet: str, text: str, whole_cols: bool = False):
        if "!" in text:
            sname, text = text.rsplit("!", 1)
            sheet = sname[1:-1].replace("''", "'") if sname.startswith("'") else sname
        text = text.replace("$", "")
        if whole_cols:
            a, b = text.split(":")
            c0, c1 = column_index_from_string(a), column_index_from_string(b)
            last = self.wf[sheet].max_row if sheet in self.wf.sheetnames else 0
            return Range([self.cell(sheet, r, c) for r in range(1, last + 1) for c in range(c0, c1 + 1)], c1 - c0 + 1)
        if ":" in text:
            a, b = text.split(":")
            ca, ra = re.match(r"([A-Z]+)(\d+)", a).groups()
            cb, rb = re.match(r"([A-Z]+)(\d+)", b).groups()
            c0, c1 = column_index_from_string(ca), column_index_from_string(cb)
            return Range([self.cell(sheet, r, c) for r in range(int(ra), int(rb) + 1) for c in range(c0, c1 + 1)], c1 - c0 + 1)
        ca, ra = re.match(r"([A-Z]+)(\d+)", text).groups()
        return self.cell(sheet, int(ra), column_index_from_string(ca))


class _Parser:
    PREC = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}

    def __init__(self, book: Book, sheet: str, toks):
        self.book, self.sheet, self.toks, self.i = book, sheet, toks, 0

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else (None, None)

    def take(self):
        t = self.peek()
        self.i += 1
        return t

    def parse(self):
        v = self.expr(0)
        if self.i != len(self.toks):
            raise FormulaError(f"수식 끝이 남았습니다: {self.toks[self.i:]}")
        return v

    def expr(self, min_prec):
        left = self.unary()
        while True:
            kind, op = self.peek()
            if kind != "op" or op not in self.PREC or self.PREC[op] < min_prec:
                return left
            self.take()
            right = self.expr(self.PREC[op] + (0 if op == "^" else 1))
            left = self.apply(op, left, right)

    def apply(self, op, a, b):
        for x in (a, b):
            if isinstance(x, XlError):
                raise _Err(x)
        if op == "&":
            return f"{'' if a is None else a}{'' if b is None else b}"
        if op in ("=", "<>", "<", ">", "<=", ">="):
            if isinstance(a, str) or isinstance(b, str):
                a, b = str("" if a is None else a).lower(), str("" if b is None else b).lower()
            else:
                a, b = _num(a), _num(b)
            return {"=": a == b, "<>": a != b, "<": a < b, ">": a > b, "<=": a <= b, ">=": a >= b}[op]
        a, b = _num(a), _num(b)
        if op == "+":
            return a + b
        if op == "-":
            return a - b
        if op == "*":
            return a * b
        if op == "/":
            if b == 0:
                raise _Err(XlError("#DIV/0!"))
            return a / b
        return a ** b

    def unary(self):
        kind, tok = self.peek()
        if kind == "op" and tok in ("-", "+"):
            self.take()
            v = self.expr(4)
            return -_num(v) if tok == "-" else _num(v)
        return self.atom()

    def atom(self):
        kind, tok = self.take()
        if kind == "num":
            return float(tok[:-1]) / 100 if tok.endswith("%") else (float(tok) if "." in tok or "e" in tok.lower() else int(tok))
        if kind == "str":
            return tok[1:-1].replace('""', '"')
        if kind == "bool":
            return tok == "TRUE"
        if kind == "ref":
            return self.book.ref(self.sheet, tok)
        if kind == "cols":
            return self.book.ref(self.sheet, tok, whole_cols=True)
        if kind == "op" and tok == "(":
            v = self.expr(0)
            self.expect(")")
            return v
        if kind == "func":
            name = tok.upper().replace("_XLFN.", "")
            if name == "IFERROR":                    # 첫 인자의 오류를 잡아야 해서 따로 계산한다
                start = self.i
                try:
                    v = self.expr(0)
                    if isinstance(v, XlError):
                        raise _Err(v)
                    self.expect(",")
                    self.skip_arg()
                except _Err:
                    self.i = start
                    self.skip_arg()
                    self.expect(",")
                    v = self.expr(0)
                self.expect(")")
                return v
            if name == "IF":                         # 고르지 않은 쪽은 계산하지 않는다(엑셀처럼 그쪽의 #DIV/0! 이 결과에 오지 않게)
                cond = self.expr(0)
                if isinstance(cond, XlError):
                    raise _Err(cond)
                if isinstance(cond, str):
                    cond = cond != ""
                yes = bool(_num(cond))
                v = False
                if self.peek() == ("op", ","):
                    self.take()
                    if yes:
                        v = self.expr(0)
                    else:
                        self.skip_arg()
                    if self.peek() == ("op", ","):
                        self.take()
                        if yes:
                            self.skip_arg()
                        else:
                            v = self.expr(0)
                self.expect(")")
                return v
            args = []
            if self.peek() != ("op", ")"):
                while True:
                    args.append(self.expr(0))
                    if self.peek() == ("op", ","):
                        self.take()
                        continue
                    break
            self.expect(")")
            return self.call(name, args)
        raise FormulaError(f"뜻밖의 조각: {tok!r}")

    def skip_arg(self):
        """다음 인자 하나를 계산하지 않고 건너뛴다(괄호 깊이를 센다)."""
        depth = 0
        while self.i < len(self.toks):
            kind, tok = self.peek()
            if kind == "func" or (kind == "op" and tok == "("):
                depth += 1
            elif kind == "op" and tok == ")":
                if depth == 0:
                    return
                depth -= 1
            elif kind == "op" and tok == "," and depth == 0:
                return
            self.take()

    def expect(self, tok):
        k, t = self.take()
        if t != tok:
            raise FormulaError(f"{tok} 가 있어야 합니다(받은 것 {t!r})")

    @staticmethod
    def flat(args):
        out = []
        for a in args:
            if isinstance(a, Range):
                for v in a.values:
                    if isinstance(v, XlError):
                        raise _Err(v)
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        out.append(v)
            else:
                out.append(_num(a))
        return out

    def call(self, name, args):
        if name == "SUM":
            return sum(self.flat(args))
        if name == "MIN":
            vals = self.flat(args)
            return min(vals) if vals else 0
        if name == "MAX":
            vals = self.flat(args)
            return max(vals) if vals else 0
        if name == "ABS":
            return abs(_num(args[0]))
        if name == "ROUND":
            x, d = _num(args[0]), int(_num(args[1])) if len(args) > 1 else 0
            f = 10 ** d
            return math.floor(abs(x) * f + 0.5) / f * (1 if x >= 0 else -1)
        if name == "AND":
            return all(_num(a) for a in args)
        if name == "OR":
            return any(_num(a) for a in args)
        if name == "NOT":
            return not _num(args[0])
        if name == "SUMIF":
            rng, crit = args[0], args[1]
            srng = args[2] if len(args) > 2 else rng
            return sum(_num(s) for v, s in zip(rng.values, srng.values) if _match(v, crit) and isinstance(s, (int, float)))
        if name == "SUMIFS":
            srng, pairs = args[0], list(zip(args[1::2], args[2::2]))
            total = 0
            for idx, s in enumerate(srng.values):
                if all(idx < len(r.values) and _match(r.values[idx], c) for r, c in pairs) and isinstance(s, (int, float)):
                    total += _num(s)
            return total
        if name == "COUNTIF":
            return sum(1 for v in args[0].values if _match(v, args[1]))
        if name == "MATCH":
            key, rng = args[0], args[1]
            if len(args) > 2 and _num(args[2]) != 0:
                raise FormulaError("MATCH 는 정확히 일치(0)만 계산합니다")
            for i, v in enumerate(rng.values, 1):
                if v is not None and _match(v, key):
                    return i
            raise _Err(XlError("#N/A"))
        if name == "INDEX":
            rng = args[0]
            r = int(_num(args[1])) if len(args) > 1 else 1
            c = int(_num(args[2])) if len(args) > 2 else 1
            if rng.cols == 1 and len(args) == 2:
                c = 1
            k = (r - 1) * rng.cols + (c - 1)
            if r < 1 or c < 1 or k >= len(rng.values):
                raise _Err(XlError("#REF!"))
            return rng.values[k]
        raise FormulaError(f"모르는 함수: {name}")


def fill(wf, wv) -> dict:
    """저장값이 비어 있는 수식 칸을 계산해 wv(data_only 로 연 통합문서)에 채운다.
    돌려주는 것: {"계산": 채운 칸 수, "못함": 계산하지 못한 칸 수, "까닭": 첫 까닭 몇 개}."""
    book = Book(wf, wv)
    done, failed, why = 0, 0, []
    for ws in wf.worksheets:
        if ws.title not in wv.sheetnames:
            continue
        out = wv[ws.title]
        for row in ws.iter_rows():
            for c in row:
                raw = c.value
                if not (isinstance(raw, str) and raw.startswith("=")):
                    continue
                if out.cell(c.row, c.column).value is not None:
                    continue
                try:
                    v = book.cell(ws.title, c.row, c.column)
                except (FormulaError, RecursionError, ValueError, AttributeError, IndexError, TypeError) as e:
                    failed += 1
                    if len(why) < 3:
                        why.append(f"{ws.title}!{c.coordinate} {e}")
                    continue
                if isinstance(v, XlError) or v == "":
                    continue                          # 오류값이거나 빈 글자다. 저장값이 없는 것과 같으니 칸을 비워 둔다
                if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
                    v = int(v)
                if v is None:
                    v = 0                              # 빈 칸만 가리키는 수식은 엑셀에서 0 이다
                out.cell(c.row, c.column).value = v
                done += 1
    return {"계산": done, "못함": failed, "까닭": why}
