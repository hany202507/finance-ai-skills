// 관찰한 조회를 "내가 로그인한 브라우저 안에서" 다시 실행한다.
// 사용법: 예제 장부에 로그인한 탭에서 F12 → Console 에 이 파일 내용을 붙여 넣고 Enter.
// - 로그인 정보는 복사하지 않는다. 이 탭의 세션 그대로 같은 요청을 보낸다.
// - 읽기(GET)만 한다. 쪽마다 0.2초 쉬어 서버에 무리를 주지 않는다.
// - 끝나면 표준 모양 전표와 원본 시산표를 담은 JSON 파일을 내려받는다 → reconcile_xlsx.py 로 대사.

(async () => {
  const company_id = document.getElementById("company")?.value || "C001";
  const from = "2025-01-01", to = "2025-12-31";
  const q = `company_id=${company_id}&from=${from}&to=${to}`;
  const sleep = (ms) => new Promise(r => setTimeout(r, ms));

  // 1) 전표 전 쪽 받기
  const lines = [];
  let page = 1, totalPages = 1;
  do {
    const d = await (await fetch(`/api/journal?${q}&page=${page}`)).json();
    totalPages = d.total_pages;
    lines.push(...d.items);
    console.log(`전표 ${page}/${totalPages}쪽 받음 (누적 ${lines.length}줄)`);
    page += 1;
    await sleep(200);
  } while (page <= totalPages);

  // 2) 표준 모양으로 바꾸기 (회사·연도·전표번호·계정·거래처·차변·대변)
  const standard = lines.map(r => ({
    company_id, fiscal_year: Number(r.date.slice(0, 4)),
    voucher_no: r.voucher_no, line_no: r.line_no, date: r.date,
    account_code: r.account_code, account_name: r.account_name,
    partner: r.partner, memo: r.memo, debit: r.debit, credit: r.credit,
  }));

  // 3) 원본 화면의 시산표와 대사
  const tb = await (await fetch(`/api/trial-balance?${q}`)).json();
  const sum = (k) => standard.reduce((s, r) => s + r[k], 0);
  const mine = {
    voucher_count: new Set(standard.map(r => r.voucher_no)).size,
    line_count: standard.length, debit_total: sum("debit"), credit_total: sum("credit"),
  };
  const label = { voucher_count: "전표 건수", line_count: "분개 줄 수", debit_total: "차변 합계", credit_total: "대변 합계" };
  console.table(Object.keys(mine).map(k => ({
    항목: label[k], 재현결과: mine[k].toLocaleString(), 원본시산표: tb[k].toLocaleString(),
    차이: mine[k] - tb[k], 판정: mine[k] === tb[k] ? "OK" : "확인필요",
  })));

  // 4) 파일로 내려받기
  const blob = new Blob([JSON.stringify({
    source: "예제 장부(시연용)", company_id, period: { from, to },
    collected_at: new Date().toISOString(), journal: standard, trial_balance: tb,
  }, null, 1)], { type: "application/json" });
  const a = Object.assign(document.createElement("a"), {
    href: URL.createObjectURL(blob), download: `전표_${company_id}_${from.slice(0, 4)}.json`,
  });
  a.click();
  console.log("완료: JSON 파일을 내려받았습니다.");
})();
