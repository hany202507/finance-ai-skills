"""예제 장부: 데이터가 고정 시드로 같게 나오고, 서버 API 가 쪽을 나눠 주며, 대사 엑셀이 수식으로 맞는지 본다."""
import importlib.util
import json
import sys
import threading
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

import pytest
from openpyxl import load_workbook

EX = Path(__file__).resolve().parents[1] / "examples" / "예제장부"


def _load(name, file):
    spec = importlib.util.spec_from_file_location(name, EX / file)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


server = _load("예제장부_server", "server.py")
reconcile = _load("예제장부_reconcile", "reconcile_xlsx.py")


def test_고정_시드_정답값():
    rows = server.LEDGERS["C001"]
    assert len(rows) == 1059
    assert len({r["voucher_no"] for r in rows}) == 416
    assert sum(r["debit"] for r in rows) == sum(r["credit"] for r in rows) == 923_562_000


def test_전표마다_차대_일치():
    by = {}
    for r in server.LEDGERS["C002"]:
        d = by.setdefault(r["voucher_no"], [0, 0])
        d[0] += r["debit"]; d[1] += r["credit"]
    assert by and all(a == b for a, b in by.values())


@pytest.fixture()
def running():
    httpd = ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
    t = threading.Thread(target=httpd.serve_forever, daemon=True)
    t.start()
    yield f"http://127.0.0.1:{httpd.server_address[1]}"
    httpd.shutdown()


def _get(url, cookie=None):
    req = urllib.request.Request(url, headers={"Cookie": cookie} if cookie else {})
    try:
        with urllib.request.urlopen(req) as r:
            return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e:
        return e.code, None


def test_로그인_없으면_401_있으면_쪽나눔(running):
    q = "company_id=C001&from=2025-01-01&to=2025-12-31"
    assert _get(f"{running}/api/journal?{q}&page=1")[0] == 401
    with urllib.request.urlopen(urllib.request.Request(f"{running}/api/login", method="POST")) as r:
        cookie = r.headers["Set-Cookie"].split(";")[0]
        assert "HttpOnly" in r.headers["Set-Cookie"]
    status, first = _get(f"{running}/api/journal?{q}&page=1", cookie)
    assert status == 200 and first["total_pages"] == 11 and len(first["items"]) == 100
    lines = []
    for p in range(1, first["total_pages"] + 1):
        lines += _get(f"{running}/api/journal?{q}&page={p}", cookie)[1]["items"]
    _, tb = _get(f"{running}/api/trial-balance?{q}", cookie)
    assert len(lines) == tb["line_count"] == 1059
    assert sum(r["debit"] for r in lines) == tb["debit_total"]


def _json(tmp_path, rows):
    accts = {}
    for r in rows:
        a = accts.setdefault(r["account_code"], {"account_code": r["account_code"], "account_name": r["account_name"], "debit": 0, "credit": 0})
        a["debit"] += r["debit"]; a["credit"] += r["credit"]
    tb = {"line_count": len(rows), "voucher_count": len({r["voucher_no"] for r in rows}),
          "debit_total": sum(r["debit"] for r in rows), "credit_total": sum(r["credit"] for r in rows),
          "accounts": sorted(accts.values(), key=lambda a: a["account_code"])}
    p = tmp_path / "전표_C001_2025.json"
    p.write_text(json.dumps({"source": "예제 장부", "company_id": "C001", "period": {}, "collected_at": "test",
                             "journal": [dict(company_id="C001", fiscal_year=2025, **r) for r in rows],
                             "trial_balance": tb}, ensure_ascii=False), encoding="utf-8")
    return p


def test_대사_엑셀은_수식으로_입력을_참조(tmp_path):
    out = reconcile.build(_json(tmp_path, server.LEDGERS["C001"]))
    wb = load_workbook(out)
    assert wb.sheetnames[0] == "대사"
    ws = wb["대사"]
    for r in range(4, 9):
        for c in "BCDE":
            v = ws[f"{c}{r}"].value
            assert isinstance(v, str) and v.startswith("="), (c, r, v)
    assert "'전표(입력)'" in ws["B4"].value and "'원본시산표(입력)'" in ws["C4"].value


def test_업데이트된_판은_금액필드와_쪽크기가_바뀐다(monkeypatch):
    monkeypatch.setattr(server, "UPDATED", True)
    monkeypatch.setattr(server, "PAGE_SIZE", 50)
    httpd = ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{httpd.server_address[1]}"
    try:
        with urllib.request.urlopen(urllib.request.Request(f"{base}/api/login", method="POST")) as r:
            cookie = r.headers["Set-Cookie"].split(";")[0]
        q = "company_id=C001&from=2025-01-01&to=2025-01-31"
        _, first = _get(f"{base}/api/journal?{q}&page=1", cookie)
        assert first["page_size"] == 50 and first["total_pages"] == 3
        row = first["items"][0]
        assert "debit" not in row and "credit" not in row and {"amount_dr", "amount_cr"} <= set(row)
        lines = []
        for p in range(1, first["total_pages"] + 1):
            lines += _get(f"{base}/api/journal?{q}&page={p}", cookie)[1]["items"]
        assert len(lines) == 101  # 줄 수는 그대로라 건수만 보면 놓친다
        _, tb = _get(f"{base}/api/trial-balance?{q}", cookie)
        assert sum(r["amount_dr"] for r in lines) == tb["debit_total"] == 90_717_300
    finally:
        httpd.shutdown()


def test_정기점검_기준값은_예제장부_1월과_같다():
    import re
    src = (EX / "aside_정기점검.js").read_text(encoding="utf-8")
    num = lambda k: int(re.search(rf"{k}:\s*(\d+)", src).group(1))
    jan = [r for r in server.LEDGERS["C001"] if r["date"] <= "2025-01-31"]
    assert num("분개줄수") == len(jan) == 101
    assert num("전표건수") == len({r["voucher_no"] for r in jan}) == 39
    assert num("차변합계") == num("대변합계") == sum(r["debit"] for r in jan) == 90_717_300
    fields = re.search(r"필드:\s*\[([^\]]*)\]", src).group(1)
    assert [f.strip().strip('"') for f in fields.split(",")] == list(jan[0].keys())


def test_aside_스크립트는_읽기만_한다():
    for f in ["aside_재현.js", "aside_정기점검.js", "aside_쿠키확인.js", "aside_화면확인.js"]:
        src = (EX / f).read_text(encoding="utf-8")
        assert "method" not in src, f          # fetch 는 기본 GET 만
        assert "Authorization" not in src and "localStorage" not in src, f
