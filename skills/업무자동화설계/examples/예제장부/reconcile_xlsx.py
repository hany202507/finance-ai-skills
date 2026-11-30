"""재현으로 받은 전표 JSON 을 원본 시산표와 대사하는 엑셀을 만든다.

사용법: python reconcile_xlsx.py 전표_C001_2025.json  → 같은 폴더에 대사_C001_2025.xlsx

- 원천 입력값(전표 줄, 원본 시산표)은 입력 시트에 한 번만 둔다.
- 대사 시트의 모든 금액은 입력 시트를 참조하는 수식이다. 차이 셀이 0 이면 OK.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.formatting.rule import CellIsRule

NUM = "#,##0;[Red]-#,##0;0"
HEAD = PatternFill("solid", fgColor="EEF3F6")
INPUT = PatternFill("solid", fgColor="FFF8E1")


def build(src: Path) -> Path:
    data = json.loads(src.read_text(encoding="utf-8"))
    journal, tb = data["journal"], data["trial_balance"]
    wb = Workbook()

    # ---- 1. 전표(입력) ----
    ws = wb.active
    ws.title = "전표(입력)"
    ws["A1"] = f"입력값 — 출처: {data['source']} 재현 수집 ({data['collected_at']}), 회사 {data['company_id']}"
    ws["A1"].font = Font(bold=True)
    cols = ["date", "voucher_no", "line_no", "account_code", "account_name", "partner", "memo", "debit", "credit"]
    heads = ["일자", "전표번호", "줄", "계정코드", "계정과목", "거래처", "적요", "차변", "대변", "전표첫줄"]
    ws.append(heads)
    for c in ws[2]:
        c.fill, c.font = HEAD, Font(bold=True)
    for i, r in enumerate(journal, start=3):
        ws.append([r[k] for k in cols] + [f"=IF(C{i}=1,1,0)"])
        ws[f"H{i}"].number_format = ws[f"I{i}"].number_format = NUM
    last = 2 + len(journal)
    for col, w in zip("ABCDEFGHIJ", [11, 15, 5, 9, 12, 12, 14, 14, 14, 9]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A3"

    # ---- 2. 원본시산표(입력) ----
    wt = wb.create_sheet("원본시산표(입력)")
    wt["A1"] = "입력값 — 출처: 예제 장부 화면 [합계잔액시산표] (같은 조회 조건)"
    wt["A1"].font = Font(bold=True)
    summary = [("전표 건수", tb["voucher_count"]), ("분개 줄 수", tb["line_count"]),
               ("차변 합계", tb["debit_total"]), ("대변 합계", tb["credit_total"])]
    for r, (k, v) in enumerate(summary, start=3):
        wt[f"A{r}"], wt[f"B{r}"] = k, v
        wt[f"B{r}"].fill, wt[f"B{r}"].number_format = INPUT, NUM
    wt["A8"], wt["B8"], wt["C8"], wt["D8"] = "계정코드", "계정과목", "차변 합계", "대변 합계"
    for c in wt[8]:
        c.fill, c.font = HEAD, Font(bold=True)
    for r, a in enumerate(tb["accounts"], start=9):
        wt.append([a["account_code"], a["account_name"], a["debit"], a["credit"]])
        for col in "CD":
            wt[f"{col}{r}"].fill, wt[f"{col}{r}"].number_format = INPUT, NUM
    acct_last = 8 + len(tb["accounts"])
    for col, w in zip("ABCD", [12, 14, 16, 16]):
        wt.column_dimensions[col].width = w

    # ---- 3. 대사 ----
    wr = wb.create_sheet("대사", 0)
    J, T = "'전표(입력)'", "'원본시산표(입력)'"
    wr["A1"] = "재현 수집 전표 ↔ 원본 시산표 대사"
    wr["A1"].font = Font(bold=True, size=13)
    wr.append([])
    wr.append(["항목", "재현 결과", "원본 시산표", "차이", "판정"])
    rows = [
        ("전표 건수", f"=SUM({J}!J3:J{last})", f"={T}!B3"),
        ("분개 줄 수", f"=COUNTA({J}!B3:B{last})", f"={T}!B4"),
        ("차변 합계", f"=SUM({J}!H3:H{last})", f"={T}!B5"),
        ("대변 합계", f"=SUM({J}!I3:I{last})", f"={T}!B6"),
    ]
    for r, (k, mine, orig) in enumerate(rows, start=4):
        wr.append([k, mine, orig, f"=B{r}-C{r}", f'=IF(D{r}=0,"OK","확인필요")'])
    wr.append(["차대 일치(재현)", "=B6", "=B7", "=B8-C8", '=IF(D8=0,"OK","확인필요")'])

    wr["A10"] = "계정별 대사"
    wr["A10"].font = Font(bold=True)
    wr.append(["계정코드", "계정과목", "재현 차변", "원본 차변", "차변 차이", "재현 대변", "원본 대변", "대변 차이", "판정"])
    first_acct = 12
    for i in range(len(tb["accounts"])):
        r, s = first_acct + i, 9 + i
        wr.append([
            f"={T}!A{s}", f"={T}!B{s}",
            f"=SUMIF({J}!$D$3:$D${last},A{r},{J}!$H$3:$H${last})", f"={T}!C{s}", f"=C{r}-D{r}",
            f"=SUMIF({J}!$D$3:$D${last},A{r},{J}!$I$3:$I${last})", f"={T}!D{s}", f"=F{r}-G{r}",
            f'=IF(AND(E{r}=0,H{r}=0),"OK","확인필요")',
        ])
    end_acct = first_acct + len(tb["accounts"]) - 1
    tot = end_acct + 1
    wr.append(["합계", "", f"=SUM(C{first_acct}:C{end_acct})", f"=SUM(D{first_acct}:D{end_acct})", f"=C{tot}-D{tot}",
               f"=SUM(F{first_acct}:F{end_acct})", f"=SUM(G{first_acct}:G{end_acct})", f"=F{tot}-G{tot}",
               f'=IF(AND(E{tot}=0,H{tot}=0,C{tot}=B6),"OK","확인필요")'])
    wr[f"A{tot+2}"] = "전체 판정"
    wr[f"B{tot+2}"] = f'=IF(COUNTIF(E4:E8,"OK")+COUNTIF(I{first_acct}:I{tot},"OK")={5 + tot - first_acct + 1},"모두 OK","확인필요")'
    wr[f"A{tot+2}"].font = wr[f"B{tot+2}"].font = Font(bold=True, size=12)

    for row in (3, 11):
        for c in wr[row]:
            c.fill, c.font = HEAD, Font(bold=True)
    for row in wr.iter_rows(min_row=4, max_row=tot):
        for c in row:
            if c.column_letter in "BCDEFGH" and c.row != 10:
                c.number_format = NUM
            if c.column_letter in "EI":
                c.alignment = Alignment(horizontal="center")
    red = PatternFill("solid", fgColor="FDE2E1")
    green = PatternFill("solid", fgColor="E3F4EA")
    for rng in (f"E4:E8", f"I{first_acct}:I{tot}", f"B{tot+2}"):
        wr.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"확인필요"'], fill=red))
        wr.conditional_formatting.add(rng, CellIsRule(operator="notEqual", formula=['"확인필요"'], fill=green))
    for col, w in zip("ABCDEFGHI", [16, 16, 16, 16, 12, 16, 16, 12, 10]):
        wr.column_dimensions[col].width = w

    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    out = src.with_name(src.stem.replace("전표_", "대사_") + ".xlsx")
    wb.save(out)
    return out


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("사용법: python reconcile_xlsx.py 전표_C001_2025.json")
    print("만들었습니다:", build(Path(sys.argv[1])))
