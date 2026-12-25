// 에어부산 페이지(content.js) ↔ 내 PC의 검증 프로그램(bx_checker.py) 사이 중계.
// 페이지에서 직접 127.0.0.1로 요청하면 브라우저 보안정책에 막힐 수 있어서 여기서 대신 보냄.
const BRIDGE = "http://127.0.0.1:38517";

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  // 탭이 뒤로 가 있으면 크롬이 그 탭의 타이머를 크게 늦추므로, 대기 시간은 여기서 대신 잼
  if (msg && msg.type === "sleep") {
    setTimeout(() => sendResponse({ ok: true }), msg.ms);
    return true;
  }
  // 조회 상태는 탭별로 저장 — 에어부산 탭이 여러 개여도 서로 섞이지 않고, 에어부산 페이지에서는 읽을 수 없음
  if (msg && msg.type === "state") {
    const key = `dh_state_${sender.tab.id}`;
    const store = chrome.storage.session;
    const job = msg.op === "get" ? store.get(key).then((r) => r[key])
      : msg.op === "set" ? store.set({ [key]: msg.value })
      : store.remove(key);
    job.then((value) => sendResponse({ ok: true, value })).catch(() => sendResponse({ ok: false }));
    return true;
  }
  if (!msg || msg.type !== "api") return;
  const opt = msg.body
    ? { method: "POST", headers: { "Content-Type": "application/json", "X-DH-Ext": "1" }, body: JSON.stringify(msg.body) }
    : { method: "GET", headers: { "X-DH-Ext": "1" } };
  fetch(BRIDGE + msg.path, opt)
    .then((r) => r.json())
    .then((data) => sendResponse({ ok: true, data }))
    .catch(() => sendResponse({ ok: false }));   // 프로그램이 안 켜져 있으면 여기로 옴
  return true; // 비동기 응답
});
