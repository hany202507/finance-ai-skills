"""표준조서: 표준 구조 회사 감사 폴더에 바로 쓰기 · 시산표 판 고르기 · 세로 꼴 연령분석표(2026-11-28).

감사매니저가 회사 감사 폴더(00 받은자료 · 4000 계정별 · 8000 감사완결 · _색인 …)에서 이 스킬을 돌리면
- 자료는 「00 받은자료」 에서 읽기만 하고(복사 · 수정 없음, 따로 「표준조서_*」 폴더를 만들지 않음)
- 표준조서는 그 폴더의 「4000 계정별/표준조서/」, 정산표는 「8000 감사완결/8100B/8100B_정산표_표준조서.xlsx」 에 쓴다.
- 같은 8100B 폴더에 다른 스킬이 만든 정산표가 있어도 건드리지 않고, 표준조서 이름 자리에 남의 파일이 있으면 덮지 않는다.
- 회사제시 시산표 판이 둘이면 판이 높은 것을 쓰고 출력에 밝힌다. --tb 로 다른 판을 고른다.
- 연령분석표가 거래처마다 「연령 구간」 열 하나인 세로 꼴이어도 4000C .04 연령 구간 표를 채운다.

자료는 examples/모의자료 의 가상 회사 가온정밀(가상) 파일이고, 세로 꼴 연령표는 그 가로 꼴 연령분석표에서 만든다(가상 숫자).
"""
from __future__ import annotations

import hashlib
import shutil
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

HERE = Path(__file__).resolve().parent
SCRIPTS = HERE.parent / "scripts"
EXAMPLE = HERE.parent / "examples" / "모의자료"
sys.path.insert(0, str(SCRIPTS))

import run  # noqa: E402  (공개판 갈림 stdmode.STANDALONE 을 켠다)
from audit import folder  # noqa: E402
from audit.workpapers import substantive  # noqa: E402

CO, FY = "가온정밀(가상)", "2025-12-31"
REC = "00 받은자료"
HORIZONTAL = "매출채권 연령분석표_2025.xlsx"


def _vertical_from_example(dst: Path) -> list[tuple[str, int]]:
    """예시 가로 꼴 연령분석표를 세로 꼴(거래처코드 · 거래처 · 연령 구간 · 잔액)로 바꿔 쓴다. 구간별 합계를 돌려준다."""
    wb = load_workbook(EXAMPLE / HORIZONTAL, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    hi = next(i for i, r in enumerate(rows) if r and r[1] == "거래처")
    head = rows[hi]
    buckets = [i for i, h in enumerate(head) if isinstance(h, str) and ("일" in h) and h not in ("최초 거래일",)]
    out = Workbook()
    o = out.active
    o.title = "연령표"
    o.append([f"{CO} 대손충당금 설정 명세(연령표) (기준일 {FY})"])
    o.append(["거래처코드", "거래처", "연령 구간", "잔액", "설정률", "충당금"])
    sums: dict[str, int] = {}
    total = 0
    for r in rows[hi + 1:]:
        if not r or not r[1] or str(r[0] or "").strip() in ("합계", "계") or str(r[1]).strip() in ("합계", "계"):
            continue
        for i in buckets:
            v = r[i] or 0
            if not v:
                continue
            o.append([r[0], r[1], head[i], v, 0, 0])
            sums[head[i]] = sums.get(head[i], 0) + int(v)
            total += int(v)
    o.append(["합계", None, None, total, None, 0])
    out.save(dst)
    return [(h, sums[h]) for h in (head[i] for i in buckets) if h in sums]


def _hashes(p: Path) -> dict[str, str]:
    return {x.relative_to(p).as_posix(): hashlib.sha256(x.read_bytes()).hexdigest() for x in sorted(p.rglob("*")) if x.is_file()}


def _company(root: Path) -> tuple[Path, list[tuple[str, int]]]:
    """표준 구조 회사 감사 폴더. 받은자료는 바로 아래 둔다(3판). 시산표 두 판(v1.1 · v1.2), 세로 꼴 대손충당금 연령표,
    다른 스킬이 만든 정산표 자리(8000 감사완결/8100B/WTB_…)를 둔다."""
    d = root / CO / "2025 기말감사"
    folder.scaffold(d, CO, FY, "계속감사")
    rec = d / REC
    for f in EXAMPLE.iterdir():
        if f.name == HORIZONTAL or f.name.startswith("표준조서_") or not f.is_file():
            continue
        if f.name.startswith("재무제표_시산표"):
            for v in ("v1.1", "v1.2"):
                shutil.copy2(f, rec / f"{f.stem}_{v}{f.suffix}")
        else:
            shutil.copy2(f, rec / f.name)
    want = _vertical_from_example(rec / "대손충당금 연령표_2025.xlsx")
    other = d / "8000 감사완결" / "8100B"
    other.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.active.title = "WTB"
    wb.active["A1"] = "다른 스킬이 만든 정산표(가상)"
    wb.save(other / "WTB_가온정밀(가상)_20251231.xlsx")
    return d, want


def _aging_rows(path: Path) -> list[tuple[str, int]]:
    wb = load_workbook(path)
    try:
        ws = next(wb[n] for n in wb.sheetnames if n.startswith(".04"))
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    hi, col = next((i, r.index("연령 구간")) for i, r in enumerate(rows) if r and "연령 구간" in r)
    out = []
    for r in rows[hi + 1:]:
        if not isinstance(r[col], str) or not isinstance(r[col + 1], (int, float)):
            break
        out.append((r[col], int(r[col + 1])))
    return out


def _a4(wtb: Path) -> str:
    wb = load_workbook(wtb, read_only=True)
    try:
        return str(wb["계정별"]["A4"].value or "")
    finally:
        wb.close()


@pytest.fixture(scope="module")
def made(tmp_path_factory):
    root = tmp_path_factory.mktemp("company")
    d, want = _company(root)
    before = _hashes(d / REC)
    other = _hashes(d / "8000 감사완결" / "8100B")
    code = run.main(["make", str(d), "--pm", "60000000", "--risk", "보통"])
    return {"root": root, "d": d, "want": want, "before": before, "other": other, "code": code}


def test_make_writes_into_company_folder(made):
    d = made["d"]
    assert made["code"] == 0
    std = d / "4000 계정별" / "표준조서"
    assert (std / "4000C_매출채권_표준.xlsx").is_file()
    assert len(list(std.glob("4000*_표준.xlsx"))) >= 10
    assert (d / run.WTB_CO).is_file()
    assert not (d / "8000 감사완결" / "8100B_정산표.xlsx").exists()
    assert not [p for p in made["root"].rglob("표준조서_*") if p.is_dir()], "따로 감사 폴더를 만들면 안 된다"


def test_received_untouched_and_other_wtb_kept(made):
    d = made["d"]
    assert _hashes(d / REC) == made["before"], "받은자료는 읽기만 한다"
    now = _hashes(d / "8000 감사완결" / "8100B")
    for k, v in made["other"].items():
        assert now.get(k) == v, f"다른 스킬 정산표가 바뀌었다: {k}"


def test_highest_tb_version_used(made, capsys):
    note = _a4(made["d"] / run.WTB_CO)
    assert "재무제표_시산표_2025_v1.2.xlsx" in note, note


def test_vertical_aging_filled(made):
    got = _aging_rows(made["d"] / "4000 계정별" / "표준조서" / "4000C_매출채권_표준.xlsx")
    assert got == made["want"], (got, made["want"])
    assert len(got) >= 2


def test_check_refresh_tb_pick(made, tmp_path, capsys):
    d = tmp_path / CO / "2025 기말감사"
    shutil.copytree(made["d"], d)
    assert run.main(["check", str(d)]) == 0
    capsys.readouterr()
    assert run.main(["refresh", str(d), "--tb", "재무제표_시산표_2025_v1.1.xlsx", "--area", "4000C"]) == 0
    out = capsys.readouterr().out
    assert "v1.1" in out and "--tb 로 고른" in out, out
    assert "재무제표_시산표_2025_v1.1.xlsx" in _a4(d / run.WTB_CO)
    assert run.main(["refresh", str(d), "--tb", "auto", "--area", "4000C"]) == 0
    out = capsys.readouterr().out
    assert "가장 높은" in out, out
    assert "재무제표_시산표_2025_v1.2.xlsx" in _a4(d / run.WTB_CO)
    # 영역 없이 다시 씌우면 금액 표 없는 조서(4000CL)까지 씌운 시각이 새로 적혀 check 가 깨끗하다
    assert run.main(["refresh", str(d)]) == 0
    capsys.readouterr()
    assert run.main(["check", str(d)]) == 0, capsys.readouterr().out


def test_refuses_foreign_file_and_wrong_year(made, tmp_path, capsys):
    d = tmp_path / CO / "2025 기말감사"
    shutil.copytree(made["d"], d)
    assert run.main(["make", str(d), "--fy-end", "2024-12-31"]) == 1
    assert run.main(["make", str(d), "--tb", "없는파일_v9.xlsx"]) == 1
    wtb = d / run.WTB_CO
    wb = Workbook()
    wb.active.title = "남의 정산표"
    wb.save(wtb)
    keep = hashlib.sha256(wtb.read_bytes()).hexdigest()
    assert run.main(["make", str(d), "--force", "--area", "4000A"]) == 1
    assert "덮지 않았습니다" in capsys.readouterr().out
    assert hashlib.sha256(wtb.read_bytes()).hexdigest() == keep


def test_data_folder_mode_still_needs_company(tmp_path):
    src = tmp_path / "자료"
    shutil.copytree(EXAMPLE, src, ignore=shutil.ignore_patterns("표준조서_*"))
    assert run.main(["make", str(src)]) == 1
    assert not [p for p in src.iterdir() if p.name.startswith("표준조서_")]


@pytest.mark.parametrize("name,key", [("미도래", -1.0), ("30일 이내", 30.0), ("31~60일", 31.0), ("91~180일", 91.0),
                                      ("6개월 초과", 180.5), ("1년 초과", 365.5)])
def test_bucket_order(name, key):
    assert substantive._bucket_order(name) == key


def test_vertical_aging_in_data_folder_mode(tmp_path):
    """자료 폴더 모드에서 「연령분석표」 이름의 세로 꼴 표. 거래처가 구간마다 여러 줄이어도 .01 거래처별 잔액은 거래처당 한 줄이다."""
    src = tmp_path / "자료"
    shutil.copytree(EXAMPLE, src, ignore=shutil.ignore_patterns("표준조서_*", HORIZONTAL))
    want = _vertical_from_example(src / HORIZONTAL)
    assert run.main(["make", str(src), "--company", CO, "--fy-end", FY, "--area", "4000C"]) == 0
    path = run._find(src) / "4000 계정별" / "표준조서" / "4000C_매출채권_표준.xlsx"
    assert _aging_rows(path) == want
    wb = load_workbook(path)
    try:
        ws = next(wb[n] for n in wb.sheetnames if n.startswith(".01"))
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    hi, col = next((i, r.index("거래처")) for i, r in enumerate(rows) if r and "거래처" in r)
    parties = [r[col] for r in rows[hi + 1:] if isinstance(r[col], str) and r[col].strip() and r[col] not in ("합계", "계")]
    assert parties and len(parties) == len(set(parties)), parties
