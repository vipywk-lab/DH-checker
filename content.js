// DH 조회 도우미 — 에어부산 예약조회 자동 입력
// 검증 프로그램이 실행 중이 아니면 아무것도 하지 않음 (평소 에어부산 이용에 영향 없음)
(() => {
  const BX_URL = "https://www.airbusan.com/web/individual/reserve/index";
  const CF_KEYWORDS = ["보안 확인 수행 중", "사람인지 확인하십시오", "Checking your browser",
                       "DDoS protection", "보안 서비스", "악의적인 봇", "Cloudflare"];
  const STATE_TTL = 120 * 1000;   // 제출 후 120초(프로그램의 건당 최대 대기) 지난 상태 기록은 무시
  const VERSION = chrome.runtime.getManifest().version;

  // 뒤로 간 탭에서도 느려지지 않도록 background에 대기를 맡김. 연결이 안 되면 일반 타이머 사용
  const sleep = (ms) => new Promise((resolve) => {
    try {
      chrome.runtime.sendMessage({ type: "sleep", ms }, () => {
        if (chrome.runtime.lastError) setTimeout(resolve, ms);
        else resolve();
      });
    } catch (e) {
      setTimeout(resolve, ms);
    }
  });
  const bodyText = () => (document.body ? document.body.innerText : "");
  const isCF = () => { const t = bodyText(); return CF_KEYWORDS.some((k) => t.includes(k)); };

  function api(path, body) {
    return new Promise((resolve) => {
      try {
        chrome.runtime.sendMessage({ type: "api", path, body }, (res) => {
          if (chrome.runtime.lastError || !res || !res.ok) return resolve(null);
          resolve(res.data);
        });
      } catch (e) { resolve(null); }
    });
  }
  // 상태 저장은 background에 맡김 (탭별로 구분해 저장)
  const state = (op, value) => new Promise((resolve) => {
    try {
      chrome.runtime.sendMessage({ type: "state", op, value }, (res) => {
        if (chrome.runtime.lastError || !res || !res.ok) return resolve(undefined);
        resolve(res.value);
      });
    } catch (e) { resolve(undefined); }
  });
  const getState = () => state("get");
  const setState = (v) => state("set", v);
  const clearState = () => state("clear");

  const isVisible = (el) => !!(el && (el.offsetWidth || el.offsetHeight || el.getClientRects().length));
  const firstVisible = (sel) => {
    const list = [...document.querySelectorAll(sel)];
    return list.find(isVisible) || list[0] || null;
  };

  // React/Vue 등 프레임워크 화면에서도 값이 인식되도록 입력 이벤트까지 발생
  function setValue(el, value) {
    el.focus();
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value").set;
    setter.call(el, value);
    el.dispatchEvent(new Event("input", { bubbles: true }));
    el.dispatchEvent(new Event("change", { bubbles: true }));
    el.dispatchEvent(new KeyboardEvent("keyup", { bubbles: true }));
    el.blur();
  }

  function clickTabByText(text) {
    const cands = [...document.querySelectorAll("a, button, li, span, div, label")]
      .filter((el) => el.children.length <= 2 && el.textContent.trim() === text);
    const el = cands.find(isVisible) || cands[0];
    if (el) el.click();
    return !!el;
  }

  async function report(target, text) {
    await clearState();
    await api("/result", { id: target.id, text });
  }

  // 조회 버튼을 누른 뒤 결과가 나올 때까지 기다렸다가 화면 글자를 통째로 보냄
  // (페이지가 새로 로드되면 새 페이지에서 이 함수가 이어서 실행됨)
  async function watchAndReport(target, cfSeen = false) {
    const start = Date.now();
    let waitFrom = start;   // 결과 대기 12초의 기준 시각 (보안확인 시간은 빼고 잼)
    let found = false;
    while (Date.now() - waitFrom < 12000 && Date.now() - start < 90000) {
      if (isCF()) {         // 보안확인 중이면 사람이 통과할 때까지 대기 (프로그램 쪽 120초 안에서)
        if (!cfSeen) {
          cfSeen = true;
          await setState({ phase: "submitted", target, ts: Date.now(), cfSeen });
        }
        waitFrom = Date.now();
        await sleep(1000);
        continue;
      }
      const t = bodyText();
      if (t.includes("해당 예약번호가 확인되지 않습니다") || t.includes("항공권 구매완료")) {
        found = true;
        await sleep(800);
        break;
      }
      await sleep(500);
    }
    // 보안확인 때문에 제출이 사라져 입력 화면만 남은 경우, 그 글자를 보내면 PNR오류로 잘못 판정됨
    await report(target, !found && cfSeen ? "__CF_INTERRUPTED__" : bodyText());
    await sleep(300);
    location.href = BX_URL;
  }

  async function fillAndSubmit(target) {
    clickTabByText("예약번호로 조회");
    await sleep(700);
    const pnrEl   = firstVisible("input[placeholder*='예약번호']");
    const lastEl  = firstVisible("input[placeholder='성']");
    const firstEl = firstVisible("input[placeholder='이름']");
    const btn     = firstVisible(".buttonOfflineCheckin");
    if (!pnrEl || !lastEl || !firstEl || !btn) {
      await report(target, "__FIELD_NOT_FOUND__");
      await sleep(500);
      location.href = BX_URL;
      return;
    }
    setValue(pnrEl, target.pnr);
    await sleep(150);
    setValue(lastEl, target.last);
    await sleep(150);
    setValue(firstEl, target.first);
    await sleep(300);
    await setState({ phase: "submitted", target, ts: Date.now() });
    btn.click();
    await watchAndReport(target);
  }

  async function main() {
    // 1) 조회 버튼 누른 직후 페이지가 바뀐 경우 → 결과 대기 이어서
    const st = await getState();
    if (st && st.phase === "submitted" && Date.now() - st.ts < STATE_TTL) {
      await watchAndReport(st.target, !!st.cfSeen);
      return;
    }
    if (st) await clearState();

    // 2) 예약조회 화면에서만 다음 건을 받아서 처리
    if (!location.href.startsWith(BX_URL)) return;

    while (true) {
      if (isCF()) { await sleep(1000); continue; }       // 사람 확인 대기 (통과 시 페이지가 새로 로드됨)
      const res = await api("/next?v=" + encodeURIComponent(VERSION));   // v1.1.0: 버전 알림
      if (!res) return;                                   // 검증 프로그램 미실행 → 아무것도 안 함
      if (res.target) { await fillAndSubmit(res.target); return; }
      await sleep(1000);                                  // 다음 건 대기
    }
  }

  main();
})();
