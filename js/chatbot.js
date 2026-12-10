(() => {
  const CFG = window.SITE_CONFIG || {};
  const $ = s => document.querySelector(s);
  const esc = window.escHtml, rich = window.richText;
  const fab = $("#chatFab"), box = $("#chat"), log = $("#chatLog"), form = $("#chatForm"), input = $("#chatText");
  let faq = null, started = false;

  const norm = s => String(s).toLowerCase().replace(/[\s.,!?~·'"()\-_/]+/g, "");
  const grams = s => { const g = new Set(); for (let i = 0; i < s.length - 1; i++) g.add(s.slice(i, i + 2)); return g; };

  function overlap(a, text) { const b = grams(norm(text)); let o = 0; a.forEach(x => { if (b.has(x)) o++; }); return o; }
  function score(item, q) {
    let s = 0;
    for (const k of item.keywords || []) { const nk = norm(k); if (nk && q.includes(nk)) s += 2 + nk.length; }
    // 질문 문장·실제 질문 예시와 겹치는 두 글자 조각(보조 점수)
    const a = grams(q);
    const o = Math.max(overlap(a, item.q), ...(item.examples || []).map(e => overlap(a, e) * 1.2));
    return s + o * 0.6;
  }
  // 못 찾은 질문·도움이 안 된 답을 담당자에게 모아 보냅니다(개인정보는 서버에서 가림).
  function report(type, question, matched) {
    if (!CFG.SUBMIT_URL || !question) return;
    fetch(CFG.SUBMIT_URL, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body: JSON.stringify({ kind: "miss", type, question, matched: matched || "" }) }).catch(() => {});
  }
  function feedback(question, item) {
    const d = document.createElement("div");
    d.className = "fb";
    d.innerHTML = '<span>도움이 됐나요?</span><button type="button" data-v="y">👍 네</button><button type="button" data-v="n">👎 아니요</button>';
    d.addEventListener("click", e => {
      const b = e.target.closest("button"); if (!b) return;
      d.innerHTML = b.dataset.v === "y" ? "<span>감사합니다! 🙂</span>" : "<span>알려 주셔서 감사해요. 더 나은 답을 준비할게요.</span>";
      if (b.dataset.v === "n") { report("unhelpful", question, item.q); fallbackContact(); }
    });
    log.appendChild(d);
    log.scrollTop = log.scrollHeight;
  }

  function add(html, who = "bot") {
    const d = document.createElement("div");
    d.className = "bubble " + who;
    d.innerHTML = html;
    log.appendChild(d);
    log.scrollTop = log.scrollHeight;
    return d;
  }
  function suggest(items) {
    const d = document.createElement("div");
    d.className = "sugg";
    items.forEach(([label, fn]) => { const b = document.createElement("button"); b.type = "button"; b.textContent = label; b.onclick = fn; d.appendChild(b); });
    log.appendChild(d);
    log.scrollTop = log.scrollHeight;
  }
  const catButtons = () => suggest(faq.categories.map(c => [c, () => showCat(c)]));
  function showCat(c) {
    add(esc(c), "me");
    add(`${esc(c)}에 관해 많이 묻는 질문이에요.`);
    suggest(faq.items.filter(i => i.cat === c).map(i => [i.q, () => answer(i, true)]));
  }
  function answer(item, echo) {
    if (echo) add(esc(item.q), "me");
    add(rich(item.a) + (window.faqLinksHtml(item.links) || ""));
  }
  function fallbackContact() {
    add(`담당 교사에게 직접 문의해 주세요. 평일 기준 3일 이내에 답변드리려고 해요.\n\n· 전화: <a href="tel:${esc((CFG.PHONE || "").replace(/[^0-9]/g, ""))}">${esc(CFG.PHONE || "")}</a>` +
      `<div class="links"><a href="#contact">문의 남기기</a></div>`);
  }
  function fallback(text) {
    report("miss", text);
    add("그 질문에 맞는 답을 찾지 못했어요. 😥 아래 분류에서 골라 보셔도 돼요.");
    fallbackContact();
    catButtons();
  }
  function ask(text) {
    const q = norm(text);
    if (!q) return;
    add(esc(text), "me");
    const ranked = faq.items.map(i => ({ i, s: score(i, q) })).sort((a, b) => b.s - a.s);
    const best = ranked[0];
    if (!best || best.s < 3) return fallback(text);
    answer(best.i);
    feedback(text, best.i);
    const others = ranked.slice(1, 3).filter(r => r.s >= 3 && r.s >= best.s * 0.6);
    if (others.length) { add("혹시 이런 질문이었나요?"); suggest(others.map(r => [r.i.q, () => answer(r.i, true)])); }
  }

  function start() {
    if (started) return;
    started = true;
    add("안녕하세요! 이담초 발명교육센터 안내 도우미예요. 🙂\n궁금한 내용을 입력하시거나 아래에서 골라 주세요.");
    catButtons();
  }
  function open() {
    box.hidden = false;
    fab.setAttribute("aria-expanded", "true");
    window.SITE_DATA.then(d => { faq = (window.currentFaq && window.currentFaq()) || d.faq; start(); input.focus(); });
  }
  function close() { box.hidden = true; fab.setAttribute("aria-expanded", "false"); fab.focus(); }

  fab.onclick = () => (box.hidden ? open() : close());
  $("#chatClose").onclick = close;
  document.addEventListener("keydown", e => { if (e.key === "Escape" && !box.hidden) close(); });
  document.querySelectorAll("[data-open-chat]").forEach(b => b.onclick = open);
  log.addEventListener("click", e => { if (e.target.closest("a[href^='#']") && window.innerWidth < 700) close(); });
  form.addEventListener("submit", e => {
    e.preventDefault();
    const t = input.value; input.value = "";
    if (!faq) return;
    if (window.currentFaq) faq = window.currentFaq() || faq;
    ask(t);
  });
})();
