"""DSD 푸팅: 정산표(8100B)와 회사 제시 dsd 본표의 대사(2026-10-13).

dsd 안에서 숫자가 서로 맞아도 감사한 숫자와 다르면 소용이 없다. 정산표의 「공시 재무제표」 시트(회사 재무제표 양식)와
「재무제표」 시트(표시과목)에서 과목 · 당기(최종) · 전기를 읽어 dsd 의 재무상태표 · 손익계산서 과목과 이름으로 짝짓는다.
엑셀에 계산된 값이 저장돼 있지 않은 수식 칸은 엑셀 없이 계산한다(2026-11-28, xl_calc. 엔진이 방금 만든 8100B · WTB정산표 파일).

WTB정산표 스킬 양식(2026-11-28): 감사 플러그인 WTB정산표 스킬(wtb.py)이 만든 파일은 시트 검산 · TB · AJE · 재무상태표 · 손익계산서 · 분개장 대사다.
재무상태표 · 손익계산서(표시과목 | 구분 | 회사제시 | 최종 | 전기 최종)를 읽고, 마감 전 시산표라 당기순이익을 결손금 · 자본 합계에 더한다.

감사 법인 양식(2026-10-18, 실제 회사 자료 전체 테스트 B-1): 감사인이 쓰는 WTB 는 시트 BS · IS(공시 과목의 수정 후 당기 · 전기),
WBS · WIS(계정별 최초 회사제시 · 수정 차변 · 대변 · 수정후), AJE(감사 수정분개 목록)로 되어 있다. 과목의 수정 후 금액은 BS · IS 에서 읽고,
그 과목에 드는 계정의 수정(수정후 - 최초 회사제시)을 WBS · WIS 에서 모아 과목의 회사제시 금액을 거꾸로 구한다. 계정을 과목에 잇는 순서는
이름, 금액, 이웃 계정 금액의 합이다. AJE 의 수정분개 번호는 그 계정이 든 과목에 붙는다. 어느 양식으로도 읽지 못하면 WtbFormatError 한 줄로 끝낸다.
"""
from __future__ import annotations

import re
from pathlib import Path

from .base import norm
from .dsd_grid import Doc, Part, Table
from .dsd_links import Check, _isnum, _labels, _ref, period_col

WTB_ID = "조서:"                              # 정산표 표 id 앞머리(검증의 terms 와 엑셀 주소에서 dsd 표와 가른다)
SHEETS = ("공시 재무제표", "재무제표", "공시용BS", "공시용PL")   # 8100B 의 회사 양식 과목 · 표시과목, WTB 양식(wtbform)의 공시용 시트
# WTB 양식(2026-10-17): 8100A 수정분개는 8100B 가 아니라 WTB 양식 · 8800 에 들어간다. 감사한 최종 숫자와 견주려면 WTB 양식을 준다.
# 공시용BS · 공시용PL 은 과목이 B 열이고 머리 이름이 「회사 제시 · Final · 전기」 다
STATEMENTS = ("재무상태표", "손익계산서")
FIRM_FS = ("BS", "IS", "PL", "재무상태표", "손익계산서")      # 감사 법인 양식의 공시 과목 시트
FIRM_ACC = {"BS": "WBS", "IS": "WIS", "PL": "WPL", "재무상태표": "WBS", "손익계산서": "WIS"}   # 같은 재무제표의 계정별 시트
AJE_SHEET = re.compile(r"^\s*(AJE|RJE|수정분개)", re.I)
FIRM_HEAD = ["과목", "당기(최종)", "전기", "당기(회사제시)", "수정", "감사 수정분개"]
ADJ = "수정분개"                               # 수정분개 목록 표의 kind. 과목 대사에는 쓰지 않는다
MIN_AMOUNT = 1000                              # 금액만으로 계정을 과목에 이을 때 이보다 작은 금액은 쓰지 않는다


class WtbFormatError(ValueError):
    """정산표 엑셀을 어느 양식으로도 읽지 못했다. 명령줄은 역추적 없이 이 글 한 줄로 끝낸다."""


def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _fmt(v) -> str:
    return "" if v is None else f"{v:,.0f}"


def read_wtb(path: Path) -> Doc:
    """정산표 엑셀에서 과목 · 당기 · 전기를 읽는다. 시트마다 표 하나(머리줄: 과목, 당기, 전기).
    8100B · WTB 양식 시트가 없으면 감사 법인 양식(BS · IS · WBS · WIS · AJE)으로 읽는다."""
    from openpyxl import load_workbook

    try:
        wb = load_workbook(path, data_only=True)
        wf = load_workbook(path)
    except Exception as e:                       # 엑셀이 아니거나 깨진 파일
        raise WtbFormatError(f"엑셀로 열지 못함({type(e).__name__}): {Path(path).name}") from None
    calc = _fill_formulas(wf, wb)
    parts = _read_wtb_skill(wb)
    stats = {"양식": "WTB정산표 스킬(재무상태표 · 손익계산서 · TB · AJE)"} if parts else {}
    if not parts:
        parts = _read_8100b(wb, path)
        stats = {"양식": "8100B · WTB 양식"} if parts else {}
    if not parts:
        parts, stats = _read_firm(wb)
    if not parts:
        raise WtbFormatError(_why_not(wb, path) + (f" (엑셀 없이 계산하지 못한 수식 {calc['못함']}칸: {'; '.join(calc['까닭'])})" if calc["못함"] else ""))
    if calc["계산"]:
        stats["수식 계산"] = calc["계산"]
    if calc["못함"]:
        stats["계산 못 한 수식"] = calc["못함"]
    return Doc(Path(path).name, "", parts, stats)


def _fill_formulas(wf, wb) -> dict:
    """엑셀에 저장된 값이 없는 수식 칸을 엑셀 없이 계산해 채운다(2026-11-28). 엔진이 만든 8100B · WTB정산표 파일은
    엑셀로 한 번 열어 저장하기 전에는 수식만 있다. 교육생 PC 에 엑셀이 없을 수 있어 엑셀 COM 을 쓰지 않는다."""
    from . import xl_calc

    return xl_calc.fill(wf, wb)


def _why_not(wb, path) -> str:
    """읽지 못한 까닭 한 줄: 시트 이름과 첫 시트의 머리줄."""
    names = wb.sheetnames
    ws = wb[names[0]]
    head = ""
    for r in range(1, min(ws.max_row, 10) + 1):
        vals = [str(ws.cell(r, j).value).strip() for j in range(1, min(ws.max_column, 10) + 1) if ws.cell(r, j).value not in (None, "")]
        if vals:
            head = " | ".join(vals)[:80]
            break
    more = f" 외 {len(names) - 8}개" if len(names) > 8 else ""
    return (f"시트 {' · '.join(names[:8])}{more} · 머리줄 「{head}」. 읽는 양식은 8100B(「공시 재무제표」 · 「재무제표」), WTB 양식(「공시용BS」 · 「공시용PL」), "
            f"감사 법인 양식(BS · IS 와 WBS · WIS, AJE)이다: {Path(path).name}")


def _read_8100b(wb, path) -> list[Part]:
    parts = []
    for name in SHEETS:
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        found = next(((r, j) for r in range(1, min(ws.max_row, 30) + 1) for j in range(1, min(ws.max_column, 4) + 1)
                      if norm(ws.cell(r, j).value) == "과목"), None)
        if found is None:
            continue
        head, lc = found
        cols = {j: norm(ws.cell(head, j).value) for j in range(lc + 1, ws.max_column + 1)}
        cur = (next((j for j, h in cols.items() if h.startswith("당기") and "최종" in h), None)
               or next((j for j, h in cols.items() if h.lower() == "final" or h == "최종"), None)
               or next((j for j, h in cols.items() if h.startswith("당기")), None))
        pri = next((j for j, h in cols.items() if h.startswith("전기")), None)
        sub = next((j for j, h in cols.items() if "회사제시" in h and not h.startswith("증감")), None)      # 수정분개 반영 전 금액
        if cur is None:
            continue
        rows, nums = [], []
        for r in range(head + 1, ws.max_row + 1):
            # 과목 앞 번호(「Ⅰ. 유동자산」 · 「(1) 당좌자산」)와 「(주석 …)」 를 뗀다. dsd 쪽 과목도 이렇게 읽는다. 떼지 않으면 번호가 붙은
            # 소계 · 합계 줄(매출액 · 당기순손실 · 자본금)이 정산표 과목을 찾지 못해 대사에서 빠졌다(2026-10-26 한 회사 WTB 양식)
            label = _clean(ws.cell(r, lc).value)
            if not label:
                continue
            a, b, c = _num(ws.cell(r, cur).value), (_num(ws.cell(r, pri).value) if pri else None), (_num(ws.cell(r, sub).value) if sub else None)
            rows.append([label, _fmt(a), _fmt(b), _fmt(c)])
            nums.append([None, a, b, c])
        if not any(_isnum(n[1]) for n in nums):
            raise WtbFormatError(f"정산표 「{name}」 시트에 계산된 값이 없고 엑셀 없이도 계산하지 못했습니다. 엑셀로 열어 저장한 뒤 다시 주십시오: {Path(path).name}")
        if name == "공시용BS":                       # WTB 양식은 마감 전 시산표라 당기순손익을 이익잉여금 바로 아래 줄에 따로 둔다(wtbform). 공시 과목은 둘의 합이다
            for k in range(1, len(rows)):            # (2026-10-20 시나리오 B: 이익잉여금 430,100,000 + 당기순손익 171,980,000 = dsd 602,080,000)
                if norm(rows[k][0]).startswith("당기순손익") and re.search(r"잉여금|결손금", rows[k - 1][0]):
                    for j in (1, 2, 3):
                        if _isnum(nums[k][j]):
                            nums[k - 1][j] = (nums[k - 1][j] or 0) + nums[k][j]
                            rows[k - 1][j] = _fmt(nums[k - 1][j])
        _close_8100b(rows, nums)
        key = f"정산표 {name}"
        parts.append(Part(key, key, [("t", Table(key, "", 1, ["과목", "당기(최종)", "전기", "당기(회사제시)"], rows, nums))]))
    return parts


NI_NAMES = ("당기순이익", "당기순손익", "당기순손실")


def _retained(labels: list[str]) -> list[int]:
    """이익잉여금 · 결손금 줄(자본잉여금 · 주식발행초과금은 뺀다)."""
    return [k for k, x in enumerate(labels) if re.search(r"잉여금|결손금", x) and not re.search(r"자본잉여금|주식발행|자본총계|자본합계", norm(x))]


def _close_8100b(rows: list, nums: list) -> None:
    """표준조서 8100B 「재무제표」 시트(2026-11-28): 마감 전 시산표를 묶어 「이익잉여금」 줄에 당기순이익이 없고, 자본총계는
    「자본총계(당기순이익 포함)」 줄에 따로 있다. 그 줄이 있을 때만 이익잉여금(결손금) 줄에 「당기순이익」 줄을 더하고
    그 줄 이름을 「자본총계」 로 둔다. dsd 의 이익잉여금(결손금)은 마감 뒤 금액이다. 전기 열은 받은 전기 재무제표 값(마감 뒤)이라 더하지 않는다."""
    mark = next((k for k in range(len(rows)) if norm(rows[k][0]).startswith("자본총계") and "당기순이익포함" in norm(rows[k][0])), None)
    if mark is None:
        return
    ni = next((k for k in range(len(rows)) if norm(rows[k][0]) in NI_NAMES), None)
    ret = _retained([r[0] for r in rows])
    if ni is not None and ret:
        k = ret[-1]
        for j in (1, 3):
            if _isnum(nums[k][j]) and _isnum(nums[ni][j]):
                nums[k][j] = nums[k][j] + nums[ni][j]
                rows[k][j] = _fmt(nums[k][j])
    rows[mark][0] = "자본총계"


# ---------------------------------------------------------------- WTB정산표 스킬 양식
SKILL_FS = ("재무상태표", "손익계산서")


def _skill_head(ws):
    """WTB정산표 스킬의 재무상태표 · 손익계산서 시트: 머리줄 「표시과목 | 구분 | 회사제시 | 최종 | 전기 최종」."""
    for r in range(1, min(ws.max_row, 10) + 1):
        heads = {norm(ws.cell(r, j).value): j for j in range(1, min(ws.max_column, 12) + 1) if ws.cell(r, j).value not in (None, "")}
        if "표시과목" in heads and "회사제시" in heads and "최종" in heads:
            pri = next((j for h, j in heads.items() if h.startswith("전기")), None)
            return r, heads["표시과목"], heads.get("구분"), heads["회사제시"], heads["최종"], pri
    return None


def _skill_refs(wb) -> dict[str, list]:
    """표시과목 → 감사 수정분개 번호. TB(계정코드 → 표시과목)와 AJE(번호 · 계정코드 · 차변 · 대변)로 잇는다."""
    if "TB" not in wb.sheetnames or "AJE" not in wb.sheetnames:
        return {}
    tb, aj, disp, refs = wb["TB"], wb["AJE"], {}, {}
    th = next((r for r in range(1, min(tb.max_row, 10) + 1) if norm(tb.cell(r, 1).value) == "계정코드"), None)
    ah = next((r for r in range(1, min(aj.max_row, 10) + 1) if norm(aj.cell(r, 1).value) == "번호"), None)
    if th is None or ah is None:
        return {}
    tcol = {norm(tb.cell(th, j).value): j for j in range(1, tb.max_column + 1) if tb.cell(th, j).value}
    acol = {norm(aj.cell(ah, j).value): j for j in range(1, aj.max_column + 1) if aj.cell(ah, j).value}
    if "표시과목" not in tcol or "계정코드" not in acol:
        return {}
    for r in range(th + 1, tb.max_row + 1):
        code = tb.cell(r, 1).value
        if code not in (None, ""):
            disp[str(code).strip()] = norm(tb.cell(r, tcol["표시과목"]).value)
    for r in range(ah + 1, aj.max_row + 1):
        code, no = aj.cell(r, acol["계정코드"]).value, aj.cell(r, 1).value
        if code in (None, "") or no in (None, "") or not any(_num(aj.cell(r, acol[k]).value) for k in ("차변", "대변") if k in acol):
            continue
        d = disp.get(str(code).strip())
        no = int(no) if isinstance(no, float) and no.is_integer() else no
        if d is not None and no not in refs.setdefault(d, []):
            refs[d].append(no)
    return refs


def _read_wtb_skill(wb) -> list[Part]:
    """감사 플러그인 WTB정산표 스킬(wtb.py)이 만든 정산표(2026-11-28). 시트 검산 · TB · AJE · 재무상태표 · 손익계산서 · 분개장 대사.
    재무상태표 · 손익계산서는 TB 를 표시과목으로 묶은 표(회사제시 · 최종 · 전기 최종)다. 시산표가 마감 전이라 손익계산서의
    당기순이익이 결손금 · 이익잉여금 줄과 자본 합계에 들어 있지 않다. dsd 의 공시 과목과 맞추려고 그 둘에 당기순이익을 더하고
    「부채와자본총계」 줄을 더한다. 과목마다 감사 수정분개 번호를 붙인다."""
    if not all(n in wb.sheetnames for n in SKILL_FS):
        return []
    heads = {n: _skill_head(wb[n]) for n in SKILL_FS}
    if not all(heads.values()):
        return []
    tables = {}
    for n in SKILL_FS:
        ws = wb[n]
        r0, lc, kc, gc, fc, pc = heads[n]
        lines = []
        for r in range(r0 + 1, ws.max_row + 1):
            label = str(ws.cell(r, lc).value or "").strip()
            if not label:
                continue
            f, p, g = _num(ws.cell(r, fc).value), (_num(ws.cell(r, pc).value) if pc else None), _num(ws.cell(r, gc).value)
            lines.append([label, f, p, g, str(ws.cell(r, kc).value or "").strip() if kc else ""])
        tables[n] = lines
    if not any(_isnum(x[1]) for t in tables.values() for x in t):
        return []
    bs = tables["재무상태표"]
    ni = next((x for x in tables["손익계산서"] if norm(x[0]) in NI_NAMES), None)
    if ni is not None:
        ret = [bs[k] for k in _retained([x[0] for x in bs]) if bs[k][4] in ("자본", "")]
        for x in ret[-1:] + [x for x in bs if norm(x[0]) == "자본합계"]:
            for j in (1, 2, 3):
                if _isnum(ni[j]) and _isnum(x[j]):
                    x[j] = x[j] + ni[j]
    eq = next((x for x in bs if norm(x[0]) == "자본합계"), None)
    li = next((x for x in bs if norm(x[0]) == "부채합계"), None)
    if eq is not None and li is not None:
        bs.append(["부채와자본총계"] + [(eq[j] + li[j]) if _isnum(eq[j]) and _isnum(li[j]) else None for j in (1, 2, 3)] + [""])
    refs = _skill_refs(wb)
    total = {"자산합계": "자산총계", "부채합계": "부채총계", "자본합계": "자본총계"}
    parts = []
    for n in SKILL_FS:
        rows, nums = [], []
        for label, f, p, g, _ in tables[n]:
            name = total.get(norm(label)) or _clean(label)
            d = (f - g) if _isnum(f) and _isnum(g) else None
            rows.append([name, _fmt(f), _fmt(p), _fmt(g), _fmt(d) if d else ("" if d is None else "-"), _refs(refs.get(norm(label), []))])
            nums.append([None, f, p, g, d, None])
        key = f"정산표 {n}"
        parts.append(Part(key, key, [("t", Table(key, f"WTB정산표 스킬 {n} 시트(표시과목별, 마감 전 당기순이익을 결손금 · 자본총계에 더함)", 1,
                                                 list(FIRM_HEAD), rows, nums))]))
    return parts


# ---------------------------------------------------------------- 감사 법인 양식
def _clean(v) -> str:
    from . import dsd

    return dsd._label(str(v or "").strip()) if str(v or "").strip() else ""


def _find_head(ws, words, rows: int = 15, cols: int = 8):
    for r in range(1, min(ws.max_row, rows) + 1):
        for j in range(1, min(ws.max_column, cols) + 1):
            if norm(ws.cell(r, j).value).lower() in words:
                return r, j
    return None


def _firm_fs(ws) -> list[dict] | None:
    """BS · IS 시트: 과목 | 당기(내역 · 합계 두 칸) | 전기(두 칸). 합계 칸에 금액이 있는 줄은 합계 줄이다."""
    h = _find_head(ws, ("과목",))
    if h is None:
        return None
    r0, lc = h
    cols = {j: norm(ws.cell(r0, j).value) for j in range(lc + 1, ws.max_column + 1)}
    cur = next((j for j, x in cols.items() if x.startswith("당기") or "(당)" in x), None)
    pri = next((j for j, x in cols.items() if x.startswith("전기") or "(전)" in x), None)
    if cur is None or pri is None or pri <= cur:
        return None
    width = pri - cur
    out = []
    for r in range(r0 + 1, ws.max_row + 1):
        label = _clean(ws.cell(r, lc).value)
        if not label:
            continue
        a = next(((v, j - cur) for j in range(cur, pri) if (v := _num(ws.cell(r, j).value)) is not None), (None, 0))
        b = next((v for j in range(pri, pri + width) if (v := _num(ws.cell(r, j).value)) is not None), None)
        out.append({"name": label, "final": a[0], "prior": b, "sub": a[1] > 0})
    return out


def _firm_acc(ws) -> list[dict] | None:
    """WBS · WIS 시트: 계정과목 | 최초 회사제시 | 수정(차변 · 대변) | 수정후. 차변 · 대변 칸이 있는 줄이 계정 줄이다."""
    h = _find_head(ws, ("계정과목", "과목"))
    if h is None:
        return None
    r0, lc = h
    col, last = {}, r0
    for r in range(r0, min(r0 + 3, ws.max_row) + 1):
        for j in range(lc + 1, ws.max_column + 1):
            x = norm(ws.cell(r, j).value).lower()
            if not x:
                continue
            k = ("given" if "회사제시" in x else "final" if ("수정후" in x or x in ("final", "최종")) else
                 "dr" if x in ("차변", "dr", "dr.") else "cr" if x in ("대변", "cr", "cr.") else None)
            if k and k not in col:
                col[k], last = j, max(last, r)
    if "given" not in col or "final" not in col:
        return None
    out = []
    for r in range(last + 1, ws.max_row + 1):
        label = _clean(ws.cell(r, lc).value)
        if not label:
            continue
        g, f = _num(ws.cell(r, col["given"]).value), _num(ws.cell(r, col["final"]).value)
        leaf = any(ws.cell(r, col[k]).value is not None for k in ("dr", "cr") if k in col)
        out.append({"name": label, "given": g, "final": f, "delta": (f or 0) - (g or 0), "leaf": leaf, "line": None, "aje": []})
    return out


def _firm_aje(ws) -> list[dict]:
    """AJE 시트: No. | 내역 | 차변(계정 · 금액) | 대변(계정 · 금액). 번호 칸에 숫자가 있는 줄에서 수정분개 하나가 시작한다."""
    h = _find_head(ws, ("no.", "no", "번호"), cols=6)
    if h is None:
        return []
    r0, nc = h
    col = {}
    for j in range(nc + 1, ws.max_column + 1):
        x = norm(ws.cell(r0, j).value)
        k = "desc" if x in ("내역", "적요", "내용") else "dr" if x == "차변" else "cr" if x == "대변" else None
        if k and k not in col:
            col[k] = j
    if "dr" not in col or "cr" not in col:
        return []
    out, cur = [], None
    for r in range(r0 + 1, ws.max_row + 1):
        no = ws.cell(r, nc).value
        if _num(no) is not None:
            cur = {"no": int(no) if float(no).is_integer() else no, "desc": str(ws.cell(r, col["desc"]).value or "").strip() if "desc" in col else "",
                   "lines": []}
            out.append(cur)
        elif isinstance(no, str) and no.strip() and cur is not None:
            break                                    # 수정분개 아래의 대사 표(「당기순이익 대사」)
        if cur is None:
            continue
        for side, j in (("차변", col["dr"]), ("대변", col["cr"])):
            acc, amt = ws.cell(r, j).value, _num(ws.cell(r, j + 1).value)
            if isinstance(acc, str) and acc.strip() and amt:
                cur["lines"].append((side, _clean(acc), amt))
    return out


def _keys(s: str) -> set[str]:
    """이름 견줄 열쇠: 이름, 괄호 말을 뗀 것, 괄호 안 말(「대손충당금(외상매출금)」 · 「미처분이익잉여금(미처리결손금)」)."""
    n = norm(s)
    out = {n, norm(_alias(n))}
    m = re.match(r"^(.+?)\((.+)\)$", n)
    if m:
        out |= {m.group(1), m.group(2), norm(_alias(m.group(1))), norm(_alias(m.group(2)))}
    return {x for x in out if x}


def _same(a, b) -> bool:
    return a is not None and b is not None and abs(abs(a) - abs(b)) < 0.5


def _targets(lines: list[dict]) -> list[int]:
    """계정을 이을 수 있는 과목 줄: 내역 줄과, 바로 아래 내역 줄이 없는 합계 줄(「II. 이익잉여금」 한 줄로 적은 과목)."""
    out = []
    for i, x in enumerate(lines):
        if x["final"] is None:
            continue
        if not x["sub"]:
            out.append(i)
            continue
        nxt = next((y for y in lines[i + 1:] if y["final"] is not None), None)
        if nxt is None or nxt["sub"]:
            out.append(i)
    return out


def _link(lines: list[dict], accs: list[dict]) -> None:
    """계정 줄을 공시 과목(내역 줄)에 잇는다(acc["line"] = 과목 번호). 이름 → 금액 → 이웃 계정 금액의 합 순서.
    이웃 계정 합은 수정이 있는 계정에만 쓴다(그 계정이 든 과목을 알아야 과목의 회사제시 금액을 구한다)."""
    leaf = [i for i in _targets(lines)]
    used: dict[int, list[int]] = {}
    for k, a in enumerate(accs):                      # 1 이름
        if not a["leaf"]:
            continue
        hit = [i for i in leaf if _keys(lines[i]["name"]) & _keys(a["name"])]
        if len(hit) > 1:
            hit = [i for i in hit if _same(lines[i]["final"], a["final"])] or [i for i in hit if i not in used] or hit
        if hit:
            a["line"] = hit[0]
            used.setdefault(hit[0], []).append(k)
    for k, a in enumerate(accs):                      # 2 금액(과목 하나와만 같을 때)
        if not a["leaf"] or a["line"] is not None or a["final"] is None or abs(a["final"]) < MIN_AMOUNT:
            continue
        hit = [i for i in leaf if i not in used and _same(lines[i]["final"], a["final"])]
        if len(hit) == 1:
            a["line"] = hit[0]
            used[hit[0]] = [k]
    runs, run = [], []                                # 3 이웃 계정의 합. 합계 줄에서 끊긴 계정 묶음 안에서만 본다
    for k, a in enumerate(accs):
        if a["leaf"]:
            run.append(k)
        elif run:
            runs.append(run)
            run = []
    if run:
        runs.append(run)
    for run in runs:
        for k in run:
            if accs[k]["line"] is not None or not accs[k]["delta"]:
                continue
            p = run.index(k)
            done = False
            for size in range(2, min(len(run), 12) + 1):
                for s in range(max(0, p - size + 1), min(p, len(run) - size) + 1):
                    win = run[s:s + size]
                    if any(accs[x]["line"] is not None for x in win):
                        continue
                    tot = sum(accs[x]["final"] or 0 for x in win)
                    hit = [i for i in leaf if i not in used and abs(tot) >= MIN_AMOUNT and _same(lines[i]["final"], tot)]
                    if len(hit) == 1:
                        for x in win:
                            accs[x]["line"] = hit[0]
                        used[hit[0]] = list(win)
                        done = True
                        break
                if done:
                    break


def _refs(nos) -> str:
    return " · ".join(f"No.{v}" for v in nos)


def _read_firm(wb) -> tuple[list[Part], dict]:
    names = {norm(n).upper(): n for n in wb.sheetnames}
    aje_name = next((n for n in wb.sheetnames if AJE_SHEET.match(n)), None)
    entries = _firm_aje(wb[aje_name]) if aje_name else []
    fs, accs = [], {}
    for want in FIRM_FS:
        n = names.get(norm(want).upper())
        if n is None:
            continue
        lines = _firm_fs(wb[n])
        if lines is None or not any(x["final"] is not None for x in lines):
            continue
        an = names.get(FIRM_ACC[want])
        acc = accs.get(an) or (_firm_acc(wb[an]) if an else None)
        fs.append((n, lines, an if acc else None, acc))
        if acc:
            accs[an] = acc
    for want in sorted(set(FIRM_ACC.values())):        # 공시 과목 시트 없이 계정별 시트만 있는 양식
        n = names.get(want)
        if n and n not in accs and (acc := _firm_acc(wb[n])):
            accs[n] = acc
    if not fs and not accs:
        return [], {}
    by_name: dict[str, dict] = {}                    # 수정분개 번호를 계정에 붙인다(계정 이름으로 찾는다)
    for acc in accs.values():
        for a in acc:
            if a["leaf"]:
                by_name.setdefault(norm(a["name"]), a)
    lost_aje = set()
    for e in entries:
        for _, acc_name, _ in e["lines"]:
            a = by_name.get(norm(acc_name))
            if a is None:
                lost_aje.add(acc_name)
            elif e["no"] not in a["aje"]:
                a["aje"].append(e["no"])
    parts, unlinked, n_adj = [], [], 0
    for n, lines, an, acc in fs:
        delta = [0.0] * len(lines)
        linked = [0] * len(lines)
        aje: list[list] = [[] for _ in lines]
        if acc:
            _link(lines, acc)
            for a in acc:
                if a["line"] is None:
                    if a["leaf"] and a["delta"]:
                        unlinked.append(f"{an} {a['name']}")
                    continue
                delta[a["line"]] += a["delta"]
                linked[a["line"]] += 1
                aje[a["line"]] += [x for x in a["aje"] if x not in aje[a["line"]]]
        given = [None] * len(lines)
        for i, x in enumerate(lines):                      # 내역 줄: 수정 후 금액 - 그 줄에 든 계정의 수정
            if acc and x["final"] is not None and not x["sub"]:
                given[i] = x["final"] - delta[i]
        for i, x in enumerate(lines):                      # 합계 줄: 계정별 시트의 같은 이름(없으면 같은 금액) 합계 줄, 그것도 없으면 바로 아래 내역 줄의 합
            if not acc or x["final"] is None or not x["sub"]:
                continue
            subs = [a for a in acc if not a["leaf"] and a["given"] is not None and _same(a["final"], x["final"])]
            y = next((a for a in subs if _keys(a["name"]) & _keys(x["name"])), None) or (subs[0] if len(subs) == 1 and abs(x["final"]) >= MIN_AMOUNT else None)
            if y is not None:
                given[i] = (-1 if (y["final"] or 0) * x["final"] < 0 else 1) * y["given"]
                continue
            if linked[i]:                                  # 내역 줄 없이 계정을 이은 합계 줄
                given[i] = x["final"] - delta[i]
                continue
            block = []
            for j in range(i + 1, len(lines)):
                if lines[j]["sub"]:
                    break
                if lines[j]["final"] is not None:
                    block.append(j)
            if block and all(given[j] is not None for j in block) and _same(sum(lines[j]["final"] for j in block), x["final"]):
                given[i] = (-1 if sum(lines[j]["final"] for j in block) * x["final"] < 0 else 1) * sum(given[j] for j in block)
        rows, nums = [], []
        for i, x in enumerate(lines):
            d = None if given[i] is None else x["final"] - given[i]
            n_adj += 1 if d else 0
            rows.append([x["name"], _fmt(x["final"]), _fmt(x["prior"]), _fmt(given[i]), _fmt(d) if d else ("" if d is None else "-"), _refs(aje[i])])
            nums.append([None, x["final"], x["prior"], given[i], d, None])
        key = f"정산표 {n}"
        cap = f"감사 법인 WTB {n} 시트" + (f"(회사제시 · 수정은 {an} 시트에서 구함)" if an else "")
        parts.append(Part(key, key, [("t", Table(key, cap, 1, list(FIRM_HEAD), rows, nums))]))
    for an, acc in accs.items():                       # 계정별 시트: 과목 시트에 없는 이름을 찾을 때와 보기용
        rows = [[a["name"], _fmt(a["final"]), "", _fmt(a["given"]), _fmt(a["delta"]) if a["delta"] else "", _refs(a["aje"])] for a in acc]
        nums = [[None, a["final"], None, a["given"], a["delta"] or None, None] for a in acc]
        key = f"정산표 {an}"
        parts.append(Part(key, key, [("t", Table(key, f"감사 법인 WTB {an} 시트(계정별)", 1, list(FIRM_HEAD), rows, nums))]))
    if entries:
        rows, nums = [], []
        for e in entries:
            for side, acc_name, amt in e["lines"] or [("", "", None)]:
                rows.append([f"No.{e['no']}", e["desc"], side, acc_name, _fmt(amt)])
                nums.append([None, None, None, None, amt])
        key = f"정산표 {aje_name}"
        parts.append(Part(key, key, [("t", Table(key, f"감사 수정분개({aje_name} 시트)", 1, ["번호", "내역", "차대", "계정", "금액"], rows, nums, kind=ADJ))]))
    stats = {"양식": "감사 법인 WTB", "시트": [n for n, *_ in fs] + [a for a in accs] + ([aje_name] if aje_name else []),
             "수정분개": sum(1 for e in entries if e["lines"]), "금액 없는 수정분개": sum(1 for e in entries if not e["lines"]),
             "수정한 과목": n_adj, "과목에 잇지 못한 수정 계정": unlinked, "계정을 찾지 못한 수정분개 계정": sorted(lost_aje)}
    return parts, stats


def describe(wdoc: Doc) -> str:
    """정산표를 어떻게 읽었는지 한 줄."""
    s = wdoc.stats or {}
    calc = (f" · 엑셀에 저장된 값이 없어 수식 {s['수식 계산']}칸을 엑셀 없이 계산함" if s.get("수식 계산") else "") +         (f" · 계산하지 못한 수식 {s['계산 못 한 수식']}칸" if s.get("계산 못 한 수식") else "")
    if s.get("양식") != "감사 법인 WTB":
        return f"정산표 {wdoc.source}: {s.get('양식', '8100B · WTB 양식')}{calc}"
    out = (f"정산표 {wdoc.source}: 감사 법인 WTB(시트 {' · '.join(s['시트'])}) · 감사 수정분개 {s['수정분개']}건"
           + (f"(금액 없는 것 {s['금액 없는 수정분개']}건 뺌)" if s["금액 없는 수정분개"] else "") + f" · 수정이 든 과목 줄 {s['수정한 과목']}곳")
    if s["과목에 잇지 못한 수정 계정"]:
        out += f" · 과목에 잇지 못한 수정 계정 {len(s['과목에 잇지 못한 수정 계정'])}개({', '.join(s['과목에 잇지 못한 수정 계정'][:5])})"
    if s["계정을 찾지 못한 수정분개 계정"]:
        out += f" · 계정별 시트에 없는 수정분개 계정 {len(s['계정을 찾지 못한 수정분개 계정'])}개({', '.join(s['계정을 찾지 못한 수정분개 계정'][:5])})"
    return out + calc


def no_adjustments(wdoc: Doc) -> bool:
    """정산표의 당기(회사제시)와 당기(최종)이 모든 과목에서 같으면 수정분개가 없는 정산표다. 회사제시 열이 없으면 알 수 없어 False.
    10단계 재평가: 수정분개를 넣기 전의 정산표와 대사하면 정산표 대사가 회사 장부와의 대사일 뿐인데 그 사실이 엑셀에 보이지 않았다."""
    seen = False
    for t in wdoc.tables():
        if t.kind:
            continue
        for n in t.nums:
            a, c = n[1], n[3] if len(n) > 3 else None
            if c is None or a is None:
                continue
            seen = True
            if abs(a - c) > 0.5:
                return False
    return seen


ALIAS = (("미처리결손금", "미처분이익잉여금"), ("결손금", "이익잉여금"), ("순손실", "순이익"), ("영업손실", "영업이익"), ("총손실", "총이익"))
MIN_HINT = 1000                                # 이보다 작은 금액은 우연히 같을 수 있어 같은 금액의 줄을 찾지 않는다
NAME_ONLY = "과목 이름 차이"                    # 정산표의 다른 줄이 같은 금액일 때 붙이는 유형 이름


def _alias(name: str) -> str:
    """손실 · 결손금으로 적은 과목을 정산표의 이익 · 잉여금 줄과 짝짓기 위한 이름. 금액의 부호는 절댓값 비교가 받는다."""
    for a, b in ALIAS:
        if a in name:
            return name.replace(a, b)
    return name


def _same_amount(wtb: Doc, v: float, b: int, name: str) -> str:
    """정산표에서 같은 금액(절댓값)인 다른 이름의 줄(셋까지). 과목 이름만 다른 경우를 알려 주는 참고다."""
    if abs(v) < MIN_HINT:
        return ""
    hits = []
    for q in wtb.tables():
        if q.kind:
            continue
        for k in range(len(q.rows)):
            x = q.rows[k][0].strip()
            if x != name.strip() and x not in hits and _isnum(q.nums[k][b]) and abs(abs(q.nums[k][b]) - abs(v)) < 0.5:
                hits.append(x)
    return " · ".join(f"「{x}」" for x in hits[:3])


# 재무상태표에서 두 곳의 부호 표기가 다를 수 있는 과목(차감 과목 · 잉여금). 이 밖의 과목은 부호가 다르면 실제 잔액이 반대다
CONTRA = re.compile(r"누계액|충당금|할인차금|할인발행차금|현재가치|자기주식|결손금|잉여금|손실|정부보조금|국고보조금|차감")


def _sign(statement: str, label: str, v: float, w: float) -> int:
    """dsd 금액 v 와 정산표 금액 w 를 견줄 부호. 손익계산서는 비용 · 손실 표기가 양식마다 달라 부호가 반대이고 절댓값이 더 가까우면 뒤집는다.
    재무상태표는 절댓값이 같거나 차감 과목 · 잉여금일 때만 뒤집는다. 0.4.3 까지는 재무상태표도 부호가 반대면 늘 뒤집어, 정산표에 차변 잔액으로 남은
    예수금(-184,791,060)을 dsd 200,934,130 과 16,143,070 차이로 냈다. 실제 차이는 385,725,190 이다(2026-11-29 도담 시험)."""
    if not (v and w) or (v > 0) == (w > 0):
        return 1
    if statement != "재무상태표" or abs(abs(v) - abs(w)) < 0.5 or CONTRA.search(norm(label)):
        return -1 if abs(v + w) < abs(v - w) else 1
    return 1


def checks(doc: Doc, wtb: Doc, totals: set | None = None) -> tuple[list[Check], list[dict]]:
    """dsd 본표 과목 = 정산표 금액. (검증, 정산표에서 찾지 못한 과목과 금액).
    `totals` 는 세로 합계 검증이 걸린 줄 (표 id, 줄). 정산표에 없는 소계 줄(유동자산 · 비유동부채)은 아래 과목의 합으로 이미 검증되니 찾지 못함으로 알리지 않는다
    (2026-10-20, 10-17 시나리오 B 에서 소계 여섯 줄이 알림으로 나왔다).
    과목은 이름으로 짝짓는다(회사 양식 과목 시트 먼저, 없으면 표시과목 시트). 부호 표기가 서로 달라 절댓값이 같으면 같은 금액으로 본다.
    금액이 다른데 정산표의 다른 줄 하나가 같은 금액이면 FALSE 로 두지 않고 「확인」 으로 내리고 그 줄 이름을 적는다."""
    from .dsd_compare import _pairs

    out, lost = [], []
    for name in STATEMENTS:
        t = doc.table(name)
        if t is None:
            continue
        labels = _labels(t)
        cols = [(a, b, word) for a, b, word in ((period_col(t, "당기"), 1, "당기(최종)"), (period_col(t, "전기"), 2, "전기")) if a is not None]
        done, met = set(), set()
        for names in (labels, [_alias(x) for x in labels]):
            for q in [x for x in wtb.tables() if not x.kind]:
                open_rows = {i for i in range(len(labels)) if any((i, a) not in done for a, _, _ in cols)}
                pairs = _pairs([names[i] if i in open_rows else f"\x00{i}" for i in range(len(labels))], [r[0] for r in q.rows])
                for i, k in sorted(pairs.items()):
                    if i not in open_rows:
                        continue
                    met.add(i)
                    for a, b, word in cols:
                        if (i, a) in done or not _isnum(t.nums[i][a]) or not _isnum(q.nums[k][b]):
                            continue
                        v, w = t.nums[i][a] * t.unit, q.nums[k][b]
                        sign = _sign(name, labels[i], v, w)
                        other = _same_amount(wtb, v, b, q.rows[k][0]) if abs(abs(v) - abs(w)) >= 0.5 else ""
                        c = Check(f"조서|{t.id}|{labels[i]}#{_ref(labels, i)[1]}|{word}", "조서-재무제표", "레퍼", t.id, i, a, [(WTB_ID + q.id, k, b, sign)], None,
                                  f"{q.id} {q.rows[k][0]} · {word}" + (" (부호 반대)" if sign < 0 else ""), "조서",
                                  "감사한 금액(8100B 정산표)과 같아야 한다" + (" (부호 표기는 서로 다르다)" if sign < 0 else ""),
                                  when=f"정산표의 {other} 줄이 같은 금액이다. 과목 이름만 다르면 차이가 없다" if other else "", usual=NAME_ONLY if other else "")
                        given = q.nums[k][3] if b == 1 and len(q.nums[k]) > 3 else None      # 수정분개 반영 확인: dsd 가 회사제시 금액 그대로인가
                        refs = q.rows[k][5] if b == 1 and len(q.rows[k]) > 5 else ""        # 감사 법인 WTB: 그 과목에 든 감사 수정분개 번호
                        if abs(abs(v) - abs(w)) >= 0.5 and _isnum(given) and abs(abs(v) - abs(given)) < 0.5 * max(t.unit, 1):
                            c.finding = (f"숫자 오류: dsd 금액 {v:,.0f}원이 정산표의 회사제시 금액과 같고 최종 금액 {w:,.0f}원과 다르다. "
                                         f"수정분개 {w - given:,.0f}원이 dsd 에 반영되지 않았다." + (f" 감사 수정분개 {refs}." if refs else ""))
                            c.finding_by = "엔진"
                            c.when, c.usual = "", ""
                        elif abs(abs(v) - abs(w)) >= 0.5 and refs:
                            c.label += f" · 감사 수정분개 {refs}"
                        out.append(c)
                        done.add((i, a))
        for i in range(len(labels)):
            for a, b, word in cols:
                if (i, a) in done or not _isnum(t.nums[i][a]) or not t.nums[i][a]:
                    continue
                if i not in met and (a != cols[0][0] or (t.id, i) in (totals or ())):
                    continue                                 # 과목을 통째로 못 찾은 줄은 당기에서 한 번만 알린다. 합계 검증이 걸린 소계 줄은 알리지 않는다
                why = f"조서: 정산표에서 「{labels[i]}」 과목을 찾지 못함" if i not in met else f"조서: 정산표의 「{labels[i]}」 과목에 {word} 금액이 없음"
                other = _same_amount(wtb, t.nums[i][a] * t.unit, b, labels[i]) if i not in met else ""
                if other:                                    # 시나리오 B: dsd 「금융원가」 한 줄 = 정산표 「이자비용」(2026-10-20)
                    why += f". 정산표의 {other} 줄이 같은 금액이다"
                lost.append({"table": t.id, "kind": "조서", "why": why})
    return out, lost
