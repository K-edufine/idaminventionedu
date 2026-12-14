(() => {
  const CFG = window.SITE_CONFIG || {};
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => [...r.querySelectorAll(s)];
  const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const DOW = ["일", "월", "화", "수", "목", "금", "토"];

  // 한국 시간 기준 오늘(YYYY-MM-DD)
  const todayStr = () => new Date(Date.now() + 9 * 3600e3).toISOString().slice(0, 10);
  const parse = s => { const [y, m, d] = s.split("-").map(Number); return new Date(y, m - 1, d); };
  const ymd = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  const fmt = s => { const d = parse(s); return `${d.getMonth() + 1}. ${d.getDate()}.(${DOW[d.getDay()]})`; };
  const fmtFull = s => { const d = parse(s); return `${d.getFullYear()}. ${fmt(s)}`; };

  // 굵게(**…**)만 허용하는 간단한 서식
  // '이담초등학교 홈페이지' 문구는 설정에 주소가 있으면 링크로 바꿉니다.
  const homeLink = h => CFG.SCHOOL_HOMEPAGE
    ? h.replace(/이담초등학교 홈페이지/g, `<a href="${esc(CFG.SCHOOL_HOMEPAGE)}" target="_blank" rel="noopener">이담초등학교 홈페이지</a>`)
    : h;
  const rich = s => homeLink(esc(s).replace(/\*\*(.+?)\*\*/g, "<b>$1</b>"));
  window.richText = rich;
  window.escHtml = esc;

  const load = name => fetch(`data/${name}.json`, { cache: "no-cache" }).then(r => { if (!r.ok) throw new Error(name); return r.json(); });
  const ready = Promise.all(["notices", "schedule", "classes", "faq"].map(load))
    .then(([notices, schedule, classes, faq]) => ({ notices, schedule, classes, faq }));
  window.SITE_DATA = ready;

  // 담당자 화면(구글 시트)에서 고친 내용 — 마지막으로 받은 내용을 기기에 보관해 두고 먼저 씁니다.
  const SHEET_KEY = "sheet-content-v1";
  const cachedSheet = () => { try { return JSON.parse(localStorage.getItem(SHEET_KEY) || "null"); } catch (e) { return null; } };
  const fetchSheet = () => {
    if (!CFG.SUBMIT_URL) return Promise.resolve(null);
    const ctl = new AbortController();
    const t = setTimeout(() => ctl.abort(), 12000);
    return fetch(CFG.SUBMIT_URL + "?api=content", { signal: ctl.signal })
      .then(r => r.json())
      .then(j => { clearTimeout(t); if (!j.ok) return null; try { localStorage.setItem(SHEET_KEY, JSON.stringify(j)); } catch (e) {} return j; })
      .catch(err => { console.warn("시트 내용을 불러오지 못했습니다", err); return null; });
  };

  // GitHub 파일 내용(d)과 시트 내용(s)을 합칩니다. 시트 쪽에 값이 있으면 시트가 우선입니다.
  function merge(d, s) {
    const today = todayStr();
    const alertOk = a => a && a.text && !(a.until && today > a.until);
    const alert = s && alertOk(s.alert) ? Object.assign({ link: "#notices" }, s.alert) : d.notices.alert;
    const notices = d.notices.notices.concat(((s && s.notices) || []).map(n => Object.assign({}, n, { id: "s-" + n.id })));
    const events = d.schedule.events.concat((s && s.events) || []);
    const classes = Object.assign({}, d.classes, {
      season: (s && s.season) || d.classes.season,
      notice: (s && s.classNotice) || d.classes.notice,
      classes: d.classes.classes.map(k => {
        const o = s && s.classes && s.classes[k.id];
        return Object.assign({}, k, o && o.day ? { day: o.day, time: o.time } : {});
      }),
    });
    return { alert, notices, events, classes };
  }
  // 기본 FAQ(data/faq.json)에 담당자 화면에서 추가한 FAQ를 더합니다.
  let FAQ_NOW = null;
  window.currentFaq = () => FAQ_NOW;
  function mergeFaq(d, s) {
    const extra = (s && s.faqs) || [];
    const cats = d.faq.categories.concat(extra.map(f => f.cat).filter(c => !d.faq.categories.includes(c)));
    return { categories: [...new Set(cats)], items: d.faq.items.concat(extra) };
  }
  function render(d, s) {
    FAQ_NOW = mergeFaq(d, s);
    renderFaq(FAQ_NOW);
    const m = merge(d, s);
    renderAlert(m.alert);
    renderNotices(m.notices);
    renderClasses(m.classes, m.events);
    initSchedule(m.events);
  }

  ready.then(d => {
    render(d, cachedSheet());
    openFromHash();
    fetchSheet().then(s => { if (s) { render(d, s); openFromHash(); } });
  }).catch(err => {
    console.error(err);
    $("#noticeList").innerHTML = '<p class="muted">안내 정보를 불러오지 못했습니다. 잠시 후 새로고침해 주세요.</p>';
  });

  /* ---------- 알림 띠 ---------- */
  function renderAlert(a) {
    $("#alert").hidden = true;
    if (!a || !a.text) return;
    if (a.until && todayStr() > a.until) return;
    const key = "alert-closed:" + a.text;
    try { if (localStorage.getItem(key)) return; } catch (e) {}
    $("#alertText").textContent = a.text;
    $("#alertText").href = a.link || "#notices";
    $("#alert").hidden = false;
    $("#alertClose").onclick = () => { $("#alert").hidden = true; try { localStorage.setItem(key, "1"); } catch (e) {} };
  }

  /* ---------- 공지 ---------- */
  function renderNotices(list) {
    const sorted = [...list].sort((a, b) => (b.pinned === true) - (a.pinned === true) || b.date.localeCompare(a.date));
    const SHOW = 5;
    $("#noticeMore").hidden = true;
    const html = n => `<details class="notice${n.pinned ? " pinned" : ""}" id="notice-${esc(n.id)}">
      <summary><span class="tag ${esc(n.tag)}">${n.pinned ? "📌 " : ""}${esc(n.tag || "공지")}</span><span class="t">${esc(n.title)}</span><span class="d">${fmtFull(n.date)}</span></summary>
      <div class="body">${rich(n.body)}</div></details>`;
    $("#noticeList").innerHTML = sorted.slice(0, SHOW).map(html).join("") || '<p class="muted">등록된 공지가 없습니다.</p>';
    if (sorted.length > SHOW) {
      const more = $("#noticeMore");
      more.hidden = false;
      more.onclick = () => { $("#noticeList").insertAdjacentHTML("beforeend", sorted.slice(SHOW).map(html).join("")); more.hidden = true; };
    }
    const first = $("#noticeList details");
    if (first && first.classList.contains("pinned")) first.open = true;
  }

  function openFromHash() {
    const h = location.hash;
    if (h.startsWith("#notice-")) { const el = $(h); if (el) { el.open = true; el.scrollIntoView(); } }
  }
  window.addEventListener("hashchange", openFromHash);
  document.addEventListener("click", e => {
    const a = e.target.closest('a[href^="#notice-"]');
    if (a) setTimeout(openFromHash, 0);
  });

  /* ---------- 반별 수업 ---------- */
  function weekRange() {
    const t = parse(todayStr());
    const mon = new Date(t); mon.setDate(t.getDate() - ((t.getDay() + 6) % 7));
    const sun = new Date(mon); sun.setDate(mon.getDate() + 6);
    return [ymd(mon), ymd(sun)];
  }
  function renderClasses(c, events) {
    $("#season").textContent = c.season || "";
    $("#classNotice").textContent = c.notice || "";
    const [ws, we] = weekRange();
    const weekChanges = events.filter(e => !e.tbd && e.date >= ws && e.date <= we && (e.type === "휴강" || e.type === "변경"));
    $("#classList").innerHTML = c.classes.map(k => {
      const mine = weekChanges.filter(e => e.cls === k.id || e.cls === "전체");
      let status = "";
      if (k.status) status = `<div class="status warn">${esc(k.status)}</div>`;
      else if (mine.length) status = mine.map(e => `<div class="status warn">이번 주 ${esc(e.type)}: ${fmt(e.date)} ${esc(e.title)}</div>`).join("");
      else if (k.day) status = `<div class="status ok">이번 주 정상 수업</div>`;
      const when = k.day
        ? `<span class="pill y">${esc(k.day)}</span><span class="pill">${esc(k.time)}</span>`
        : `<span class="pill tbd">요일·시간 확정 후 안내</span>`;
      return `<article class="cls"><h3>${esc(k.name)}<span>${esc(k.grade)}</span></h3><div class="when">${when}</div>${status}<ul>${(k.topics || []).map(t => `<li>${esc(t)}</li>`).join("")}</ul></article>`;
    }).join("");
  }

  /* ---------- 전체 일정 ---------- */
  function initSchedule(events) {
    let cls = "전체", view = "list", showPast = false;
    const t = parse(todayStr());
    let calY = t.getFullYear(), calM = t.getMonth();
    const sorted = [...events].sort((a, b) => a.date.localeCompare(b.date));
    const pick = () => sorted.filter(e => cls === "전체" || e.cls === cls || e.cls === "전체");
    const clsLabel = c => c === "전체" ? "전체" : c + "반";
    const evHtml = e => {
      const today = todayStr();
      const cl = e.tbd ? "" : e.date < today ? " past" : e.date === today ? " today" : "";
      const date = e.tbd ? `${parse(e.date).getMonth() + 1}월 중<small>날짜 미정</small>` : `${fmt(e.date)}${e.time ? `<small>${esc(e.time)}</small>` : ""}`;
      const meta = [clsLabel(e.cls), e.place, e.note].filter(Boolean).map(esc).join(" · ");
      return `<div class="ev${cl}"><div class="date">${date}</div><div class="what"><span class="tag ${esc(e.type)}">${esc(e.type)}</span> <b>${esc(e.title)}</b><div class="meta">${meta}</div></div></div>`;
    };
    function drawList() {
      const today = todayStr();
      const all = pick();
      const past = all.filter(e => !e.tbd && e.date < today);
      const list = showPast ? all : all.filter(e => e.tbd || e.date >= today);
      let html = "", lastMonth = "";
      for (const e of list) {
        const m = e.date.slice(0, 7);
        if (m !== lastMonth) { const d = parse(e.date); html += `<div class="month">${d.getFullYear()}년 ${d.getMonth() + 1}월</div>`; lastMonth = m; }
        html += evHtml(e);
      }
      if (!list.length) html = '<p class="muted">예정된 일정이 없습니다.</p>';
      if (past.length) html += `<button type="button" class="btn ghost sm past-toggle" id="pastToggle">${showPast ? "지난 일정 숨기기" : `지난 일정 보기 (${past.length})`}</button>`;
      $("#schedList").innerHTML = html;
      const pt = $("#pastToggle"); if (pt) pt.onclick = () => { showPast = !showPast; drawList(); };
    }
    function drawCal(selected) {
      const first = new Date(calY, calM, 1);
      const days = new Date(calY, calM + 1, 0).getDate();
      $("#calTitle").textContent = `${calY}년 ${calM + 1}월`;
      const evs = pick().filter(e => !e.tbd);
      const today = todayStr();
      let html = DOW.map(d => `<div class="dow">${d}</div>`).join("");
      for (let i = 0; i < first.getDay(); i++) html += '<div class="day blank"></div>';
      for (let d = 1; d <= days; d++) {
        const ds = ymd(new Date(calY, calM, d));
        const on = evs.filter(e => e.date === ds);
        const dots = on.map(e => `<i class="${e.type === "휴강" || e.type === "변경" ? "warn" : ""}"></i>`).join("");
        html += `<button type="button" class="day${on.length ? " has" : ""}${ds === today ? " today" : ""}${ds === selected ? " sel" : ""}" data-d="${ds}" ${on.length ? "" : 'tabindex="-1"'} aria-label="${calM + 1}월 ${d}일${on.length ? `, 일정 ${on.length}개` : ""}">${d}<span class="dots">${dots}</span></button>`;
      }
      $("#calGrid").innerHTML = html;
      const monthStr = `${calY}-${String(calM + 1).padStart(2, "0")}`;
      const tbd = pick().filter(e => e.tbd && e.date.startsWith(monthStr));
      const sel = selected ? evs.filter(e => e.date === selected) : [];
      $("#calDay").innerHTML = sel.map(evHtml).join("") + (tbd.length ? tbd.map(evHtml).join("") : "") ||
        (evs.some(e => e.date.startsWith(monthStr)) ? '<p class="muted small">점이 있는 날짜를 누르면 일정을 볼 수 있어요.</p>' : '<p class="muted small">이 달에는 일정이 없습니다.</p>');
      $$("#calGrid .day.has").forEach(b => b.onclick = () => drawCal(b.dataset.d));
    }
    const draw = () => { $("#schedList").hidden = view !== "list"; $("#schedCal").hidden = view !== "cal"; view === "list" ? drawList() : drawCal(); };
    $$("#clsFilter button").forEach(b => b.onclick = () => { cls = b.dataset.cls; $$("#clsFilter button").forEach(x => x.setAttribute("aria-pressed", x === b)); draw(); });
    $$(".seg button").forEach(b => b.onclick = () => { view = b.dataset.view; $$(".seg button").forEach(x => x.setAttribute("aria-pressed", x === b)); draw(); });
    $("#calPrev").onclick = () => { calM--; if (calM < 0) { calM = 11; calY--; } drawCal(); };
    $("#calNext").onclick = () => { calM++; if (calM > 11) { calM = 0; calY++; } drawCal(); };
    draw();
  }

  /* ---------- FAQ ---------- */
  function renderFaq(faq) {
    let cat = "전체";
    const cats = ["전체", ...faq.categories];
    $("#faqCats").innerHTML = cats.map(c => `<button type="button" data-cat="${esc(c)}" aria-pressed="${c === cat}">${esc(c)}</button>`).join("");
    const draw = () => {
      $("#faqList").innerHTML = faq.items.filter(i => cat === "전체" || i.cat === cat).map(i =>
        `<details id="faq-${esc(i.id)}"><summary>${esc(i.q)}</summary><div class="a">${rich(i.a)}${linksHtml(i.links)}</div></details>`).join("");
    };
    $$("#faqCats button").forEach(b => b.onclick = () => { cat = b.dataset.cat; $$("#faqCats button").forEach(x => x.setAttribute("aria-pressed", x === b)); draw(); });
    draw();
  }
  const linksHtml = links => links && links.length ? `<div class="links">${links.map(l => `<a href="${esc(l.href)}">${esc(l.label)}</a>`).join("")}</div>` : "";
  window.faqLinksHtml = linksHtml;

  /* ---------- 연락처 ---------- */
  $("#phoneLink").textContent = CFG.PHONE || "";
  $("#phoneLink").href = "tel:" + (CFG.PHONE || "").replace(/[^0-9]/g, "");
  $("#faxText").textContent = CFG.FAX || "";
  $("#addrText").textContent = CFG.ADDRESS || "";
  if (CFG.ADMIN_URL) { $("#adminLink").href = CFG.ADMIN_URL; $("#adminTop").href = CFG.ADMIN_URL; }
  else { $("#adminTop").hidden = true; const a = $("#adminLink"); a.removeAttribute("href"); a.textContent = "담당자(설정 전)"; }
  [$("#adminLink"), $("#adminTop")].forEach(a => { a.target = "_blank"; a.rel = "noopener"; });

  /* ---------- 접수 양식 ---------- */
  const MAX_FILE = 5 * 1024 * 1024;
  const readFile = f => new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res({ name: f.name, type: f.type || "application/octet-stream", data: String(r.result).split(",")[1] });
    r.onerror = rej; r.readAsDataURL(f);
  });

  function setupForm(form, kind, open) {
    const msg = $(".form-msg", form);
    if (!open || !CFG.SUBMIT_URL) {
      form.classList.add("is-closed");
      $(".closed", form).hidden = false;
      if (open && !CFG.SUBMIT_URL) $(".closed", form).textContent = "접수 준비 중입니다. 급한 일은 전화로 연락해 주세요.";
      return;
    }
    form.addEventListener("submit", async e => {
      e.preventDefault();
      msg.className = "form-msg"; msg.textContent = "";
      if (!form.checkValidity()) { form.reportValidity(); return; }
      const fd = new FormData(form);
      const payload = { kind };
      for (const [k, v] of fd.entries()) if (!(v instanceof File)) payload[k] = String(v).trim();
      const file = fd.get("file");
      const btn = $("button[type=submit]", form);
      try {
        if (file && file.size) {
          if (file.size > MAX_FILE) { msg.className = "form-msg err"; msg.textContent = "첨부 파일은 5MB 이하만 보낼 수 있어요."; return; }
          payload.file = await readFile(file);
        }
        btn.disabled = true; msg.textContent = "보내는 중…";
        const r = await fetch(CFG.SUBMIT_URL, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body: JSON.stringify(payload) });
        const j = await r.json();
        if (!j.ok) throw new Error(j.error || "fail");
        const phone4 = String(payload.phone || "").replace(/[^0-9]/g, "").slice(-4);
        form.reset();
        form.querySelectorAll("input:disabled").forEach(i => { i.disabled = false; i.required = true; });
        msg.className = "form-msg ok";
        if (kind === "inquiry" && j.id) {
          saveMine({ id: j.id, phone4 });
          msg.innerHTML = `문의가 접수되었습니다. 접수번호는 <b class="rcpt">${esc(j.id)}</b>입니다.<br>평일 기준 3일 이내에 답변드리려고 해요.<br>${payload.email ? "답변이 등록되면 남기신 이메일로 보내 드리고, " : ""}아래 <a href="#answer">답변 확인</a>에서 접수번호와 전화번호 뒤 4자리로도 볼 수 있어요.`;
        } else {
          msg.textContent = kind === "absence" ? "결석사유서가 접수되었습니다. 감사합니다." : "문의가 접수되었습니다. 확인 후 연락드리겠습니다.";
        }
      } catch (err) {
        console.error(err);
        msg.className = "form-msg err";
        msg.textContent = `보내지 못했습니다. 잠시 후 다시 시도하시거나 전화(${CFG.PHONE})로 연락해 주세요.`;
      } finally { btn.disabled = false; }
    });
  }
  /* ---------- 답변 확인 ---------- */
  const MINE = "my-inquiries";
  const getMine = () => { try { return JSON.parse(localStorage.getItem(MINE) || "[]"); } catch (e) { return []; } };
  function saveMine(x) { try { localStorage.setItem(MINE, JSON.stringify([x, ...getMine().filter(m => m.id !== x.id)].slice(0, 10))); } catch (e) {} drawMine(); }
  function drawMine() {
    const mine = getMine();
    $("#myList").innerHTML = mine.length ? `<p class="muted small">이 기기에서 보낸 문의</p>` + mine.map(m => `<button type="button" class="btn ghost sm" data-id="${esc(m.id)}" data-p4="${esc(m.phone4)}">${esc(m.id)} 답변 보기</button>`).join(" ") : "";
    $$("#myList button").forEach(b => b.onclick = () => lookup(b.dataset.id, b.dataset.p4));
  }
  async function lookup(id, p4) {
    const out = $("#answerOut");
    out.innerHTML = '<p class="muted">확인하는 중…</p>';
    try {
      const r = await fetch(CFG.SUBMIT_URL, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body: JSON.stringify({ kind: "lookup", id, phone4: p4 }) });
      const j = await r.json();
      if (!j.ok) { out.innerHTML = '<p class="form-msg err">접수번호나 전화번호 뒤 4자리가 맞지 않습니다.</p>'; return; }
      out.innerHTML = `<div class="answer-card"><p class="muted small">${esc(j.id)} · ${esc(j.at)} 접수</p><div class="q">${esc(j.message)}</div>` +
        (j.answer ? (markSeen(j.id), $("#ansAlert").hidden = true, "") + `<p class="muted small">답변 (${esc(j.answeredAt)})</p><div class="a">${esc(j.answer)}</div>` : '<p class="form-msg">아직 답변이 등록되지 않았습니다. 확인 후 답변드리겠습니다.</p>') + `</div>`;
    } catch (err) { console.error(err); out.innerHTML = '<p class="form-msg err">확인하지 못했습니다. 잠시 후 다시 시도해 주세요.</p>'; }
  }
  // 이 기기에서 보낸 문의에 새 답변이 달렸는지 확인해 맨 위에 알려 줍니다.
  async function checkNewAnswers() {
    const mine = getMine().filter(m => !m.seen).slice(0, 3);
    for (const m of mine) {
      try {
        const r = await fetch(CFG.SUBMIT_URL, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body: JSON.stringify({ kind: "lookup", id: m.id, phone4: m.phone4 }) });
        const j = await r.json();
        if (j.ok && j.answer) {
          $("#ansAlertText").textContent = `문의하신 내용(${m.id})에 답변이 도착했어요. 눌러서 확인해 주세요.`;
          $("#ansAlertText").onclick = () => setTimeout(() => lookup(m.id, m.phone4), 0);
          $("#ansAlert").hidden = false;
          return;
        }
      } catch (e) { return; }
    }
  }
  function markSeen(id) {
    try { localStorage.setItem(MINE, JSON.stringify(getMine().map(m => m.id === id ? Object.assign({}, m, { seen: true }) : m))); } catch (e) {}
  }

  if (CFG.SUBMIT_URL && CFG.INQUIRY_OPEN !== false) {
    drawMine();
    setTimeout(checkNewAnswers, 1500);
    $("#answerForm").addEventListener("submit", e => {
      e.preventDefault();
      const f = e.target;
      if (!f.checkValidity()) { f.reportValidity(); return; }
      lookup(f.rid.value.trim().toUpperCase(), f.p4.value.trim());
    });
  } else { $("#answer").hidden = true; }

  const noEmail = $("#noEmail"), emailIn = $('#inquiryForm [name=email]');
  noEmail.onchange = () => { emailIn.required = !noEmail.checked; emailIn.disabled = noEmail.checked; if (noEmail.checked) emailIn.value = ""; };
  setupForm($("#inquiryForm"), "inquiry", CFG.INQUIRY_OPEN !== false);
  setupForm($("#absenceForm"), "absence", !!CFG.ABSENCE_OPEN);
})();
