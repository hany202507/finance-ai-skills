// 예제 장부 정기점검 — Aside 브라우저 안에서 고정된 재현 절차를 돌리고 기준값과 대사한다.
// 실행: aside repl --file aside_정기점검.js
//
// AI 가 매번 요청을 새로 짜지 않는다. 이 파일이 확정된 절차이고, Aside 는 실행만 한다.
// 읽기 전용(GET), 쪽마다 0.2초 쉼, 쪽 수 상한 20. 401 · 403 · 429 면 우회하지 않고 멈춘다.
// 로그인 쿠키는 HttpOnly 라 스크립트가 읽지 않는다. 같은 탭의 세션 그대로 요청한다.

// ---- 확정할 때 한 번 적어 두는 기준값 (지난번에 원본과 대사해 맞춘 값) ----
const 기준 = {
  url: "http://localhost:8765/",
  조건: "company_id=C001&from=2025-01-01&to=2025-01-31",
  필드: ["voucher_no", "line_no", "date", "account_code", "account_name", "partner", "memo", "debit", "credit"],
  쪽크기: 100,
  분개줄수: 101,
  전표건수: 39,
  차변합계: 90717300,
  대변합계: 90717300,
};
const 쪽상한 = 20;

// ---- 1. 로그인된 탭 준비 ----
// 사람이 로그인해 둔 탭이 열려 있으면 그 탭에 붙고, 없으면 새로 연다.
const 탭목록 = (await listBrowserTabs()).filter((t) => t.url.startsWith(기준.url));
const 열린탭 = 탭목록.find((t) => t.active) || 탭목록[0];
if (열린탭) await attachBrowserTab(열린탭.targetId); else await openTab(기준.url);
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

// ---- 2. 고정된 재현: 전표를 쪽마다 받는다 ----
const 문제 = [];
const 첫쪽 = await 받기(`/api/journal?${기준.조건}&page=1`);
if (첫쪽.status !== 200) {
  console.log(JSON.stringify({ 판정: "멈춤", 까닭: `응답 ${첫쪽.status} — 권한 · 세션을 사람이 확인` }));
} else {
  const 쪽수 = Math.min(첫쪽.body.total_pages, 쪽상한);
  let 줄 = [...첫쪽.body.items];
  for (let p = 2; p <= 쪽수; p++) {
    await sleep(200);
    const r = await 받기(`/api/journal?${기준.조건}&page=${p}`);
    if (r.status !== 200) { 문제.push(`${p}쪽 응답 ${r.status}`); break; }
    줄.push(...r.body.items);
  }
  const 시산표 = (await 받기(`/api/trial-balance?${기준.조건}`)).body;

  // ---- 3. 응답 모양 점검 ----
  const 지금필드 = Object.keys(줄[0] ?? {});
  const 없어진 = 기준.필드.filter((f) => !지금필드.includes(f));
  const 새로생긴 = 지금필드.filter((f) => !기준.필드.includes(f));
  if (없어진.length || 새로생긴.length) 문제.push(`필드 변경: 없어짐 [${없어진}] · 새로 생김 [${새로생긴}]`);
  if (첫쪽.body.page_size !== 기준.쪽크기) 문제.push(`쪽 크기 ${기준.쪽크기} → ${첫쪽.body.page_size}`);

  // ---- 4. 숫자 대사: 기준값, 그리고 같은 날 시산표 ----
  const 합 = (k) => 줄.reduce((a, r) => a + (Number(r[k]) || 0), 0);
  const 지금 = {
    분개줄수: 줄.length,
    전표건수: new Set(줄.map((r) => r.voucher_no)).size,
    차변합계: 합("debit"),
    대변합계: 합("credit"),
  };
  for (const k of Object.keys(지금)) {
    if (지금[k] !== 기준[k]) 문제.push(`${k} 기준 ${기준[k].toLocaleString()} · 지금 ${지금[k].toLocaleString()}`);
  }
  if (시산표 && 지금.차변합계 !== 시산표.debit_total) 문제.push(`시산표 차변 ${시산표.debit_total.toLocaleString()} 과 다름`);

  console.log(JSON.stringify({
    판정: 문제.length ? "확인필요 — 수집 멈춤" : "정상",
    점검시각: new Date().toISOString(),
    받은쪽: 쪽수,
    ...지금,
    문제,
  }, null, 1));
}
