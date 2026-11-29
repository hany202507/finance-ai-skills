"""법제처 서식 PDF 원본 위에 중소기업특별세액감면 값을 얹는다. → 2 조서/중소감면_법정서식.pdf

서식 쪽은 법제처 국가법령정보센터 파일을 그대로 쓴다(법령 서식은 저작권 보호 대상이 아니다, 저작권법 제7조).

1. 세액감면(면제)신청서(조특법 시행규칙 별지 제2호서식, forms/168822705.pdf · coords.json): 1쪽(신청인 · 과세연도 · 112 줄),
   3쪽(1A4 합계 줄), 4쪽(❺ 감면한도 계산의 ㉖ 해당 · ㉗ 직전 상시근로자 수, ㉘ 감소인원, ㉙ 감면한도). 다른 감면 줄 · 2쪽 · 5쪽,
   ❺ 의 매월 인원 칸은 넣지 않는다.
2. 세무 프로그램 없이 신고하는 사람이 함께 내는 서식(forms/more.json, 2026-11-29). 엔진 값으로 이 감면 · 같은 해 통합고용세액공제
   줄만 채운다.
   - 공제감면세액계산서(2)(법인세법 시행규칙 별지 제8호서식 부표 2): 112 줄 ③ 감면대상세액 · ④ 배제금액 · ⑤ 감면세액, 합계
   - 최저한세조정계산서(별지 제4호서식): (118) 과세표준부터 (125) 차감세액까지. (101) ~ (117) 소득 줄은 이 입력에 없어 비운다
   - 공제감면세액합계표(갑)(별지 제8호서식(갑)): (162) 112 줄, (191) 소계, 통합고용 (227) 18S 줄, (260) 소계, (261) 합계, (262) 총계
   - 세액공제조정명세서(3)(별지 제8호서식 부표 3): 통합고용세액공제가 있을 때 18S 당기분 · 최저한세 미공제 · 이월액
   ④ 배제금액 · 4호 조정감은 엔진 값이다(8부표2 ④ = ⑦ - 112 감면세액, ctax 서식 단계 fill_8b2 와 같다. 4호 (123) 조정감은
   감면한도까지의 금액 중 최저한세로 못 받은 금액 mt_cut). 다른 감면 · 공제가 있는 회사는 그 줄을 사람이 더하고 소계를 고친다.
사업자등록번호 · 대표자 · 생년월일 · 주소 · 날짜 · 서명은 사람이 적는다. 값은 엔진 결과(calc.compute)다.
"""
from __future__ import annotations

import json
from pathlib import Path

import pymupdf as fitz

from ..formkit import put     # 폭을 잰 글꼴로 칸 안에 넣는다(넘치면 가로로 줄인다)

HERE = Path(__file__).resolve().parent
FORMS = HERE / "forms"
OUT_PDF = "중소감면_법정서식.pdf"
TITLES = {"8부표2": "공제감면세액계산서(2)", "4": "최저한세조정계산서", "8갑": "공제감면세액합계표(갑)",
          "8부표3": "세액공제조정명세서(3)"}
MORE_SIZE = 8.5            # 함께 내는 서식 글자 크기(8호 부표3 2절 칸이 두 줄 높이라 기본 9pt 보다 줄인다)
EMP_CODE = "18S"            # 8호(갑) · 부표3 통합고용세액공제 코드


def coords() -> dict:
    return json.loads((FORMS / "coords.json").read_text(encoding="utf-8"))


def more_coords() -> dict:
    return json.loads((FORMS / "more.json").read_text(encoding="utf-8"))


def _g(x) -> str:
    return f"{float(x):g}"


def values(inp, r: dict, company: str) -> dict:
    v = inp.values
    fs, fe = v["과세연도 시작일"], v["과세연도 종료일"]
    out = {"company": company, "fy_s_y": fs.year, "fy_s_m": fs.month, "fy_s_d": fs.day,
           "fy_e_y": fe.year, "fy_e_m": fe.month, "fy_e_d": fe.day}
    if not r["chosen"] or not r["a7"]:
        return out
    out.update({"rate": f"{float(r['rate']) * 100:g}%", "a7": r["a7"], "a8": r["a8"], "a9": r["a9"],
                "sum_7": r["a7"], "sum_8": r["a8"], "sum_9": r["total"]})
    if r["staff_cur"] is not None and r["staff_prev"] is not None:
        out.update({"staff_cur": _g(r["staff_cur"]), "staff_prev": _g(r["staff_prev"]), "staff_dec": _g(r["staff_dec"])})
    out["limit"] = r["limit"]
    return out


def more_values(inp, r: dict, company: str) -> tuple[dict, list, list]:
    """함께 내는 서식 값. ({서식: {칸: 값}}, 대조 [(이름, 왼쪽, 오른쪽)], 확인 줄)."""
    v = inp.values
    fs, fe = v["과세연도 시작일"], v["과세연도 종료일"]
    head = {"h_법인명": company, "h_사업연도": (f"{fs:%Y.%m.%d}", f"{fe:%Y.%m.%d}")}
    red = r["total"] if r["chosen"] else 0
    target = r["a7"] if r["chosen"] else 0
    emp, emp_now, emp_carry = v["통합고용 세액공제"], r["emp_now"], r["emp_carry"]
    first = v["먼저 적용할 다른 최저한세 대상 감면 · 공제"]
    out: dict = {}
    notes: list = []
    ties: list = []
    if not (target or emp):
        return out, ties, notes
    if target:
        ratio = f"{v['산출세액']:,} × {r['reduced_income']:,} / {v['과세표준']:,} × {float(r['rate']) * 100:g}%"
        out["8부표2"] = {**head, "1": "중소기업특별세액감면", "2": "조특법 제7조", "3": ratio, "4": target,
                        "5": target - red, "6": red, "합계_4": target, "합계_5": target - red, "합계_6": red}
        ties.append(("공제감면세액계산서(2) ⑤ 감면세액 = 신청서 112 ⑨", red, r["a9"]))
    # 4호 최저한세조정계산서: ② 감면후세액 · ③ 최저한세 · ④ 조정감 · ⑤ 조정후세액
    tax, base, mt_base, min_tax = v["산출세액"], v["과세표준"], r["mt_base"], r["min_tax"]
    red_in = min(target, r["limit"]) if target else 0                 # 감면한도까지(한도 초과분은 최저한세 조정 대상이 아니다)
    red_cut = r["mt_cut"] if target else 0
    cred_in, cred_cut = emp + first, emp_carry
    after = tax - red_in - cred_in
    f4 = {**head, "18": base, "18_3": mt_base, "25": base, "25_3": mt_base, "19_3": f"{float(v['최저한세율']) * 100:g}%",
          "20": tax, "20_3": min_tax, "21": red_in, "21_4": red_cut, "22": cred_in, "22_4": cred_cut, "23": after,
          "23_3": min_tax}
    # ⑤ 조정 후 세액 = ② - ④. 조정이 없어도 채운다(세무 프로그램 없이 이 PDF 를 그대로 내는 사람이 빈칸을 보지 않게).
    # 오류점검은 (125) ② ≥ ③ 이면 ④ · ⑤ 를 검사하지 않고, ctax 본 엔진(forms/defs/4.json)은 그때 ⑤ 를 0 으로 둔다
    f4.update({"18_5": base, "25_5": base, "20_5": tax, "21_5": red_in - red_cut, "22_5": cred_in - cred_cut,
               "23_5": tax - (red_in - red_cut) - (cred_in - cred_cut)})
    if after < min_tax:
        ties.append(("최저한세조정계산서 (125) ⑤ 차감세액 ≥ ③ 최저한세", f4["23_5"], min_tax))
    out["4"] = f4
    if first:
        notes.append(f"최저한세조정계산서 (124) 세액공제 ② 에 「먼저 적용할 다른 최저한세 대상 감면 · 공제」 {first:,}원을 더했습니다. "
                     "그 감면 · 공제 줄은 공제감면세액합계표에 넣지 않았으니 사람이 더하고, 감면이면 (123) 으로 옮기십시오")
    if target and r["limit_over"]:
        notes.append(f"감면한도를 넘은 {r['limit_over']:,}원은 최저한세 조정 대상이 아니라 최저한세조정계산서 (123) 감면세액에서 뺐습니다")
    # 8호(갑) 공제감면세액합계표
    g = {**head}
    if target:
        g.update({"112_3": target, "112": red, "130_3": target, "130": red})
        ties.append(("공제감면세액합계표 (162) ④ = 신청서 112 ⑨", red, r["a9"]))
    if emp:
        g.update({"18S_6": emp, "18S": emp_now, "149_6": emp, "149": emp_now})
    g.update({"150_6": target + emp, "150": red + emp_now, "151": red + emp_now})
    out["8갑"] = g
    if emp:
        out["8부표3"] = {**head, "18S": emp, "105": EMP_CODE, "106": f"{fe:%Y.%m}", "107": emp, "109": emp, "120": emp,
                         "121": emp_carry, "123": emp_now, "125": emp_carry, "합계_107": emp, "합계_109": emp,
                         "합계_120": emp, "합계_121": emp_carry, "합계_123": emp_now, "합계_125": emp_carry}
        ties.append(("세액공제조정명세서(3) 합계 (121) = 최저한세조정계산서 (124) ④", emp_carry, cred_cut))
        ties.append(("공제감면세액합계표 (227) ⑦ = 세액공제조정명세서(3) (123)", emp_now, emp - emp_carry))
        notes.append("통합고용세액공제 공제세액계산서(조특 별지 제10호의9서식)와 상시근로자 명세서는 이 스킬이 만들지 않습니다"
                     "(법인세-통합고용 스킬). 이월된 통합고용 공제가 있으면 세액공제조정명세서(3)에 줄을 더하십시오")
    notes.append("함께 낸 서식은 이 감면과 같은 해 통합고용세액공제 줄만 채웠습니다. 다른 감면 · 공제가 있으면 그 줄을 더하고 소계 · "
                 "합계를 고치십시오. 최저한세조정계산서 (101) ~ (117) 소득 줄은 세무조정계산서에서 옮겨 적습니다")
    return out, ties, notes


def _text(val) -> str:
    if isinstance(val, int) and not isinstance(val, bool):
        return f"△{abs(val):,}" if val < 0 else f"{val:,}"
    return str(val)


def _put_more(page, name: str, box, val) -> bool:
    if name == "h_사업연도":                                            # 「. . ~ . .」 세 줄 칸: 위 1/3 시작, 아래 1/3 종료
        x0, y0, x1, y1 = box
        h = (y1 - y0) / 3
        put(page, [x0, y0, x1, y0 + h], val[0], "c", size=8)
        put(page, [x0, y1 - h, x1, y1], val[1], "c", size=8)
        return True
    if val in (None, "") or (isinstance(val, int) and val == 0):
        return False
    put(page, box, _text(val), "l" if name in ("h_법인명", "1", "2", "3") else ("c" if name in ("105", "106") else "r"),
        size=MORE_SIZE)
    return True


def write(path: Path, inp, r: dict, company: str) -> dict:
    spec = coords()
    src = FORMS / spec["pdf"]["file"]
    if not src.exists():
        return {"written": False, "why": f"법제처 서식 PDF 가 없습니다: {src}"}
    vals = values(inp, r, company)
    base = fitz.open(src)
    doc = fitz.open()
    pages = spec["pages"]
    for n in pages:
        doc.insert_pdf(base, from_page=n - 1, to_page=n - 1)
    cells = 0
    for name, f in spec["fields"].items():
        if name not in vals or vals[name] in (None, ""):
            continue
        val = vals[name]
        text = f"{val:,}" if isinstance(val, int) and name not in ("fy_s_y", "fy_e_y") and val >= 1000 else str(val)
        page = doc[pages.index(f["page"])]
        put(page, f["box"], text, {"left": "l", "center": "c"}.get(f["align"], "r"))
        cells += 1
    # 함께 내는 서식
    more, ties, notes = more_values(inp, r, company)
    mspec = more_coords()
    made, more_cells = [], 0
    for code in mspec["order"]:
        if code not in more:
            continue
        fm = mspec["forms"][code]
        fsrc = FORMS / fm["file"]
        if not fsrc.exists():
            notes.append(f"{TITLES[code]} 서식 PDF 가 없어 넣지 않았습니다: {fsrc}")
            continue
        fdoc = fitz.open(fsrc)
        start = len(doc)
        for n in fm["pages"]:
            doc.insert_pdf(fdoc, from_page=n, to_page=n)
        for name, val in more[code].items():
            f = fm["fields"].get(name)
            if f is not None and _put_more(doc[start + fm["pages"].index(f["page"])], name, f["box"], val):
                more_cells += 1
        made.append(code)
    doc.save(path)
    checks = [{"check": n, "left": a, "right": b, "ok": (a >= b) if "≥" in n else a == b} for n, a, b in ties]
    return {"written": True, "pages": len(doc), "cells": cells, "more_cells": more_cells,
            "forms": [TITLES[c] for c in made], "checks": checks, "notes": notes}
