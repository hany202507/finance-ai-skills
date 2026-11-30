// 예제 장부 1년치 수집 — Aside 브라우저 안에서 확정된 재현 절차를 실행한다.
// 실행: aside repl --file aside_재현.js
// 읽기 전용(GET), 쪽마다 0.2초 쉼, 쪽 수 상한 20. 로그인 쿠키는 읽지 않고 같은 탭의 세션 그대로 요청한다.

const 조건 = "company_id=C001&from=2025-01-01&to=2025-12-31";
const 쪽상한 = 20;

// 사람이 로그인해 둔 탭이 열려 있으면 그 탭에 붙고, 없으면 새로 연다.
const 탭목록 = (await listBrowserTabs()).filter((t) => t.url.startsWith("http://localhost:8765/"));
const 열린탭 = 탭목록.find((t) => t.active) || 탭목록[0];
if (열린탭) await attachBrowserTab(열린탭.targetId); else await openTab("http://localhost:8765/");
// 예제 장부는 비밀번호 없는 데모 로그인이라 스크립트가 누른다.
// 실제 프로그램이면 여기서 멈추고 사람에게 로그인을 요청한다.
if ((await page.evaluate(async () => (await fetch("/api/me")).status)) === 401) {
  await page.reload();
  const 로그인화면 = await snapshot(page, { interactive: true });
  const 로그인 = 로그인화면.tree.match(/데모 사용자로 로그인" \[ref=(\w+)\]/);
  if (로그인) await page.locator(로그인[1]).click();
  for (let i = 0; i < 20 && (await page.evaluate(async () => (await fetch("/api/me")).status)) !== 200; i++) await sleep(250);
}

const 받기 = (경로) => page.evaluate(async (u) => {
  const r = await fetch(u);
  return { status: r.status, body: r.ok ? await r.json() : null };
}, 경로);

const 시작 = Date.now();
const 첫쪽 = await 받기(`/api/journal?${조건}&page=1`);
if (첫쪽.status !== 200) throw new Error(`응답 ${첫쪽.status} — 멈춤. 권한 · 세션을 사람이 확인`);
const 쪽수 = Math.min(첫쪽.body.total_pages, 쪽상한);
const 줄 = [...첫쪽.body.items];
for (let p = 2; p <= 쪽수; p++) {
  await sleep(200);
  const r = await 받기(`/api/journal?${조건}&page=${p}`);
  if (r.status !== 200) throw new Error(`${p}쪽 응답 ${r.status} — 멈춤`);
  줄.push(...r.body.items);
}
const 시산표 = (await 받기(`/api/trial-balance?${조건}`)).body;

const 합 = (k) => 줄.reduce((a, r) => a + r[k], 0);
const 표 = [
  ["전표 건수", new Set(줄.map((r) => r.voucher_no)).size, 시산표.voucher_count],
  ["분개 줄 수", 줄.length, 시산표.line_count],
  ["차변 합계", 합("debit"), 시산표.debit_total],
  ["대변 합계", 합("credit"), 시산표.credit_total],
].map(([항목, 수집, 원본]) => `${항목.padEnd(6)} 수집 ${수집.toLocaleString().padStart(12)}  원본 ${원본.toLocaleString().padStart(12)}  ${수집 === 원본 ? "OK" : "확인필요"}`);

console.log(`${쪽수}쪽 수집, ${((Date.now() - 시작) / 1000).toFixed(1)}초`);
console.log(표.join("\n"));
