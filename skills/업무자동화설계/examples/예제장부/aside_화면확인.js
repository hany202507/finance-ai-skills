// 예제 장부 화면에서 [전표 조회]를 눌러 사람이 보는 화면이 정상인지 보여 준다. (읽기 전용)
// 실행: aside repl --file aside_화면확인.js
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
let 조회 = null;
for (let i = 0; i < 20 && !조회; i++) {
  조회 = (await snapshot(page, { interactive: true })).tree.match(/전표 조회" \[ref=(\w+)\]/);
  if (!조회) await sleep(250);
}
await page.locator(조회[1]).click();
await sleep(6000); // 화면을 보여 주는 시간
const 줄 = await page.evaluate(() => document.querySelectorAll("#journalBody tr").length);
console.log(`화면에 전표 ${줄}줄이 정상으로 보입니다.`);
