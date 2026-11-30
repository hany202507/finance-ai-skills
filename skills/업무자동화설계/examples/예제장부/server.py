"""예제 장부 서버 — 화면 뒤 요청 관찰 연습용 (가상 회사 · 가상 데이터).

- 표준 라이브러리만 쓴다. 실행: python server.py  → http://localhost:8765
- 화면(index.html)은 전표를 100줄씩 나눠 받아 보여 준다.
  DevTools Network 탭에서 이 요청을 관찰하는 연습을 한다.
- 로그인은 비밀번호 없는 데모 로그인이다. 세션 쿠키가 없으면 API 가 401 을 돌려준다.
- python server.py --updated : 프로그램이 업데이트된 상황을 흉내 낸다.
  화면은 그대로 동작하지만 전표 응답의 금액 필드 이름(debit → amount_dr, credit → amount_cr)과
  쪽 크기(100 → 50)가 바뀐다. 정기점검(aside_정기점검.js)이 이 변화를 잡아내는지 보는 연습용이다.
"""
from __future__ import annotations

import json
import random
import secrets
import sys
from datetime import date, timedelta
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

PORT = 8765
UPDATED = "--updated" in sys.argv
PAGE_SIZE = 50 if UPDATED else 100
STATIC = Path(__file__).parent / "static"

ACCOUNTS = {
    "103": "보통예금", "108": "외상매출금", "135": "부가세대급금", "146": "상품",
    "251": "외상매입금", "255": "부가세예수금", "401": "상품매출", "801": "급여",
    "811": "복리후생비", "819": "지급임차료", "830": "소모품비",
}
COMPANIES = [
    {"company_id": "C001", "name": "(주)예제상사", "biz_no": "000-00-00001", "fiscal_year": 2025},
    {"company_id": "C002", "name": "예제푸드(주)", "biz_no": "000-00-00002", "fiscal_year": 2025},
]
CUSTOMERS = ["가나유통", "다라마트", "바사상회", "아자커머스"]
VENDORS = ["한빛물산", "누리도매", "새봄산업"]


def _won(rng: random.Random, lo: int, hi: int) -> int:
    return rng.randint(lo, hi) * 1000


def build_ledger(company_id: str, seed: int) -> list[dict]:
    """1년치 분개 줄을 만든다. 전표마다 차변 합계 = 대변 합계."""
    rng = random.Random(seed)
    lines: list[dict] = []
    vno = 0

    def voucher(d: date, memo: str, partner: str, rows: list[tuple[str, int, int]]):
        nonlocal vno
        vno += 1
        assert sum(r[1] for r in rows) == sum(r[2] for r in rows)
        for i, (acct, dr, cr) in enumerate(rows, 1):
            lines.append({
                "voucher_no": f"{d:%Y%m%d}-{vno:04d}", "line_no": i, "date": d.isoformat(),
                "account_code": acct, "account_name": ACCOUNTS[acct], "partner": partner,
                "memo": memo, "debit": dr, "credit": cr,
            })

    d = date(2025, 1, 2)
    while d.year == 2025:
        if d.weekday() < 5:
            if rng.random() < 0.45:  # 매출
                amt = _won(rng, 300, 4000)
                voucher(d, "상품 매출", rng.choice(CUSTOMERS),
                        [("108", amt + amt // 10, 0), ("401", 0, amt), ("255", 0, amt // 10)])
            if rng.random() < 0.30:  # 매입
                amt = _won(rng, 200, 2500)
                voucher(d, "상품 매입", rng.choice(VENDORS),
                        [("146", amt, 0), ("135", amt // 10, 0), ("251", 0, amt + amt // 10)])
            if rng.random() < 0.25:  # 수금
                amt = _won(rng, 500, 3000)
                voucher(d, "외상대 회수", rng.choice(CUSTOMERS), [("103", amt, 0), ("108", 0, amt)])
            if rng.random() < 0.20:  # 지급
                amt = _won(rng, 400, 2500)
                voucher(d, "외상대 지급", rng.choice(VENDORS), [("251", amt, 0), ("103", 0, amt)])
            if rng.random() < 0.15:  # 경비
                acct = rng.choice(["811", "830"])
                amt = _won(rng, 20, 400)
                voucher(d, ACCOUNTS[acct], "", [(acct, amt, 0), ("103", 0, amt)])
        if d.day == 25:
            voucher(d, f"{d.month}월 급여", "", [("801", 18_500_000, 0), ("103", 0, 18_500_000)])
            voucher(d, f"{d.month}월 임차료", "예제빌딩", [("819", 2_200_000, 0), ("103", 0, 2_200_000)])
        d += timedelta(days=1)
    return lines


LEDGERS = {c["company_id"]: build_ledger(c["company_id"], i + 7) for i, c in enumerate(COMPANIES)}
SESSIONS: set[str] = set()


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *a, **kw):
        super().__init__(*a, directory=str(STATIC), **kw)

    # ---- 공통 ----
    def _json(self, code: int, body, extra_headers: dict | None = None):
        data = json.dumps(body, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        for k, v in (extra_headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def _session(self) -> str | None:
        for part in (self.headers.get("Cookie") or "").split(";"):
            k, _, v = part.strip().partition("=")
            if k == "demo_sid" and v in SESSIONS:
                return v
        return None

    def log_message(self, fmt, *args):  # 터미널 로그를 짧게
        print("[%s] %s" % (self.log_date_time_string(), fmt % args))

    # ---- 라우팅 ----
    def do_POST(self):
        path = urlparse(self.path).path
        if path == "/api/login":
            sid = secrets.token_hex(16)
            SESSIONS.add(sid)
            return self._json(200, {"user": "데모 사용자"},
                              {"Set-Cookie": f"demo_sid={sid}; Path=/; HttpOnly; SameSite=Strict"})
        if path == "/api/logout":
            sid = self._session()
            SESSIONS.discard(sid or "")
            return self._json(200, {"ok": True}, {"Set-Cookie": "demo_sid=; Path=/; Max-Age=0"})
        return self._json(404, {"error": "not found"})

    def do_GET(self):
        url = urlparse(self.path)
        if not url.path.startswith("/api/"):
            return super().do_GET()
        if not self._session():
            return self._json(401, {"error": "로그인이 필요합니다"})
        q = {k: v[0] for k, v in parse_qs(url.query).items()}

        if url.path == "/api/me":
            return self._json(200, {"user": "데모 사용자"})
        if url.path == "/api/companies":
            return self._json(200, {"companies": COMPANIES})

        ledger = LEDGERS.get(q.get("company_id", ""))
        if ledger is None:
            return self._json(400, {"error": "company_id 가 올바르지 않습니다"})
        date_from, date_to = q.get("from", "2025-01-01"), q.get("to", "2025-12-31")
        rows = [r for r in ledger if date_from <= r["date"] <= date_to]

        if url.path == "/api/journal":
            page = max(1, int(q.get("page", "1")))
            total_pages = max(1, -(-len(rows) // PAGE_SIZE))
            start = (page - 1) * PAGE_SIZE
            items = rows[start:start + PAGE_SIZE]
            if UPDATED:
                items = [{**{k: v for k, v in r.items() if k not in ("debit", "credit")},
                          "amount_dr": r["debit"], "amount_cr": r["credit"]} for r in items]
            return self._json(200, {
                "page": page, "page_size": PAGE_SIZE, "total_pages": total_pages,
                "total_count": len(rows), "items": items,
            })
        if url.path == "/api/trial-balance":
            accts: dict[str, dict] = {}
            for r in rows:
                a = accts.setdefault(r["account_code"], {"account_code": r["account_code"],
                                                         "account_name": r["account_name"],
                                                         "debit": 0, "credit": 0})
                a["debit"] += r["debit"]
                a["credit"] += r["credit"]
            return self._json(200, {
                "line_count": len(rows),
                "voucher_count": len({r["voucher_no"] for r in rows}),
                "debit_total": sum(r["debit"] for r in rows),
                "credit_total": sum(r["credit"] for r in rows),
                "accounts": sorted(accts.values(), key=lambda a: a["account_code"]),
            })
        return self._json(404, {"error": "not found"})


if __name__ == "__main__":
    print(f"예제 장부 서버: http://localhost:{PORT}  (Ctrl+C 로 종료)" + ("  [업데이트된 판]" if UPDATED else ""))
    ThreadingHTTPServer(("127.0.0.1", PORT), Handler).serve_forever()
