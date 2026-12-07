"use strict";
const $ = (s, e = document) => e.querySelector(s);
const $$ = (s, e = document) => Array.from(e.querySelectorAll(s));
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const num = v => (v === null || v === undefined || v === "") ? "" : (typeof v === "number" ? v.toLocaleString("ko-KR", { maximumFractionDigits: 4 }) : esc(v));
const isNum = v => v !== null && v !== "" && v !== undefined && !isNaN(Number(String(v).replace(/,/g, "")));
let ME = null, INFO = { title: "재고관리", sound: true, digits: 13, modes: [] }, CUR = "scan", CLEAN = null;

// ------------------------------------------------------------------ basics
async function api(name, data) {
  let r, j;
  try { r = await fetch("/api/" + name, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(data || {}) }); }
  catch (e) { toast("프로그램과 연결이 끊어졌습니다. 프로그램 창이 켜져 있는지 확인하세요.", true); throw e; }
  try { j = await r.json(); } catch (e) { j = { error: "서버 응답 오류" }; }
  if (r.status === 401 && j.login) { showLogin(); throw new Error("login"); }
  if (!r.ok) { toast(j.error || "오류가 발생했습니다.", true); throw new Error(j.error || "error"); }
  return j;
}
const run = fn => (...a) => Promise.resolve().then(() => fn(...a)).catch(e => { if (e && e.message && !["login", "error"].includes(e.message)) console.warn(e); });
function toast(msg, bad) {
  const d = document.createElement("div"); d.textContent = msg; if (bad) d.className = "bad";
  $("#toast").appendChild(d); setTimeout(() => d.remove(), bad ? 6000 : 3200);
}
let ac = null;
function beep(n = 3) {
  if (!INFO.sound) return;
  try {
    ac = ac || new (window.AudioContext || window.webkitAudioContext)();
    if (ac.state === "suspended") ac.resume();
    // 소리 3종: 1 = 정상(높고 짧은 '삑' 1번) / 2 = 자료 없음(중간 음 '삑삑' 2번) / 3 = 자리수 틀림(낮고 긴 '부~' 3번)
    const P = { 1: ["sine", 1900, 0.13, 0.16, 0.3], 2: ["square", 1000, 0.14, 0.22, 0.2], 3: ["sawtooth", 420, 0.30, 0.38, 0.25] }[n] || ["square", 1500, 0.17, 0.26, 0.22];
    for (let i = 0; i < n; i++) {
      const o = ac.createOscillator(), g = ac.createGain(); o.type = P[0]; o.frequency.value = P[1];
      o.connect(g); g.connect(ac.destination);
      const t = ac.currentTime + i * P[3]; g.gain.setValueAtTime(P[4], t); g.gain.setValueAtTime(0, t + P[2]); o.start(t); o.stop(t + P[2] + 0.03);
    }
  } catch (e) { }
}
window.__beeps = 0;
const _beep = beep; beep = function (n) { window.__beeps++; _beep(n); };

function dialog({ title = "", html = "", buttons = [{ t: "확인", v: true, cls: "pri" }], mount, wide }) {
  return new Promise(res => {
    const m = $("#modal"); m.classList.remove("hide");
    m.innerHTML = `<div class="box" ${wide ? 'style="width:min(900px,94vw)"' : ""}>${title ? `<h3>${esc(title)}</h3>` : ""}<div class="bd">${html}</div><div class="btns">${buttons.map((b, i) => `<button data-i="${i}" class="${b.cls || ""}">${esc(b.t)}</button>`).join("")}</div></div>`;
    const box = $(".box", m), close = v => { m.classList.add("hide"); m.innerHTML = ""; res(v); };
    if (mount) mount(box, close);
    $$("button[data-i]", box).forEach(bt => bt.onclick = () => {
      const b = buttons[+bt.dataset.i]; let v = b.v;
      if (typeof v === "function") { v = v(box); if (v === false) return; }
      close(v);
    });
    const f = $("input,select,textarea", box) || $("button.pri", box); if (f) f.focus();
    box.addEventListener("keydown", e => { if (e.key === "Enter" && e.target.tagName === "INPUT") { const p = $("button.pri", box); if (p) p.click(); } });
  });
}
const info = msg => dialog({ html: `<div class="msg">${esc(msg)}</div>` });
const ask = (msg, ok = "확인", danger) => dialog({ html: `<div class="msg">${esc(msg)}</div>`, buttons: [{ t: "취소", v: false }, { t: ok, v: true, cls: danger ? "danger" : "pri" }] });
const choose = (msg, labels) => dialog({ html: `<div class="msg">${esc(msg)}</div>`, buttons: labels.map((t, i) => ({ t, v: i, cls: i === 0 ? "pri" : "" })) }).then(v => v === undefined ? -1 : v);
function busy(msg) {
  const m = $("#modal"); m.classList.remove("hide"); m.innerHTML = `<div class="box"><div class="msg">⏳ ${esc(msg)}</div><small style="color:#6b7587">큰 파일은 몇십 초 걸릴 수 있습니다. 창을 닫지 마세요.</small></div>`;
  return () => { m.classList.add("hide"); m.innerHTML = ""; };
}
function pickFile(accept = ".xlsx,.csv,.txt,.tsv") {
  return new Promise(res => { const i = document.createElement("input"); i.type = "file"; i.accept = accept; i.onchange = () => res(i.files[0] || null); i.click(); });
}
async function download(url) {
  const done = busy("파일을 만드는 중…");
  try {
    const r = await fetch(url);
    if (!r.ok) { let m = "파일을 만들지 못했습니다."; try { m = (await r.json()).error || m; } catch (e) { } toast(m, true); return; }
    let name = "download.xlsx"; const mm = /filename\*=UTF-8''([^;]+)/i.exec(r.headers.get("content-disposition") || ""); if (mm) name = decodeURIComponent(mm[1]);
    const blob = await r.blob(), a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 20000);
  } finally { done(); }
}

// ------------------------------------------------------------------ login / session
function showLogin(msg) {
  ME = null; $("#app").classList.add("hide");
  const L = $("#login"); L.classList.remove("hide");
  L.innerHTML = `<div class="lb"><h1>${esc(INFO.title)}</h1><p>로그인하세요 <span style="float:right;font-size:12px">v${esc(INFO.version || "")}</span></p>
    <input id="lu" placeholder="아이디" autocomplete="username"><input id="lp" type="password" placeholder="비밀번호" autocomplete="current-password">
    <div id="le" class="note err hide"></div><button class="pri" id="lgo">로그인</button>
    <p style="margin-top:12px;font-size:12px">처음 설치 후 기본 관리자 계정: <b>admin</b> / 비밀번호 <b>admin</b> (첫 로그인 때 바꿉니다)</p></div>`;
  document.title = INFO.title;
  const go = async () => {
    try { const j = await api("login", { username: $("#lu").value, password: $("#lp").value }); ME = j.user; await start(); }
    catch (e) { const el = $("#le"); el.textContent = e && e.message && e.message.includes("너무 많이") ? e.message : "아이디 또는 비밀번호가 맞지 않습니다."; el.classList.remove("hide"); $("#lp").value = ""; $("#lp").focus(); }
  };
  $("#lgo").onclick = go; $("#lp").onkeydown = e => { if (e.key === "Enter") go(); }; $("#lu").onkeydown = e => { if (e.key === "Enter") $("#lp").focus(); };
  $("#lu").focus();
}
async function boot() {
  INFO = await api("info");
  ME = INFO.user;
  if (!ME) return showLogin();
  start();
}
async function start() {
  INFO = await api("info"); ME = INFO.user;
  $("#login").classList.add("hide"); $("#app").classList.remove("hide"); if (innerWidth <= 760) $("#side").classList.add("collapsed");
  $("#appTitle").textContent = INFO.title; document.title = INFO.title;
  $("#ver").textContent = "버전 " + INFO.version;
  $("#titleEdit").classList.toggle("hide", ME.role !== "admin");
  if (!$("#bnav")) {
    const bn = document.createElement("nav"); bn.id = "bnav";
    bn.innerHTML = [["live", "📡", "실시간"], ["scan", "📷", "스캔입력"], ["result", "📊", "집계"], ["price", "💲", "가격조회"], ["", "☰", "메뉴"]].map(([k, ic, t]) => `<a data-b="${k}"><span>${ic}</span>${t}</a>`).join("");
    document.body.appendChild(bn);
    bn.querySelectorAll("a").forEach(x => x.onclick = () => { if (x.dataset.b) { $("#side").classList.add("collapsed"); location.hash = x.dataset.b; } else $("#side").classList.toggle("collapsed"); });
  }
  $("#who").innerHTML = `${esc(ME.label)} <span class="role">${ME.role === "admin" ? "관리자" : "작업자"}</span>`;
  buildMenu();
  if (ME.must_change) await changePw(true);
  go((location.hash || "#scan").slice(1));
}
async function changePw(force) {
  for (; ;) {
    const r = await dialog({
      title: force ? "비밀번호를 새로 정해 주세요" : "비밀번호 변경",
      html: `${force ? '<div class="note">처음 로그인했거나 관리자가 비밀번호를 초기화했습니다. 새 비밀번호를 정해야 계속할 수 있습니다.</div>' : ""}
        <div class="cols2" style="grid-template-columns:1fr"><div><label>현재 비밀번호</label><input type="password" id="pw0"></div>
        <div><label>새 비밀번호 (4자 이상)</label><input type="password" id="pw1"></div><div><label>새 비밀번호 확인</label><input type="password" id="pw2"></div></div>`,
      buttons: (force ? [] : [{ t: "취소", v: null }]).concat([{ t: "변경", v: b => ({ o: $("#pw0", b).value, n: $("#pw1", b).value, c: $("#pw2", b).value }), cls: "pri" }])
    });
    if (!r) return;
    if (r.n !== r.c) { toast("새 비밀번호 확인이 다릅니다.", true); continue; }
    try { await api("password", { old: r.o, new: r.n }); toast("비밀번호를 바꿨습니다."); ME.must_change = false; return; } catch (e) { }
  }
}
$("#logoutBtn").onclick = run(async () => { await api("logout"); location.hash = ""; showLogin(); });
$("#pwBtn").onclick = run(() => changePw(false));
$("#titleEdit").onclick = run(async () => {
  const v = await dialog({ title: "프로그램 이름 바꾸기", html: `<div class="note">화면 맨 위와 로그인 화면에 표시됩니다.</div><input id="tt" style="width:100%" value="${esc(INFO.title)}">`, buttons: [{ t: "취소", v: null }, { t: "저장", v: b => $("#tt", b).value, cls: "pri" }] });
  if (v === null || v === undefined) return;
  await api("settings_save", { app_title: v }); INFO = await api("info");
  $("#appTitle").textContent = INFO.title; document.title = INFO.title; toast("프로그램 이름을 바꿨습니다.");
});
$("#quitBtn").onclick = run(async () => {
  if (!await ask("프로그램을 종료할까요?\n(종료하면 이 창은 사용할 수 없고, 다시 실행해야 합니다. 자료는 저장되어 있습니다.)", "종료", true)) return;
  try { await api("quit"); } catch (e) { return; }
  document.body.innerHTML = '<div style="padding:60px;text-align:center;font-size:20px;color:#1f3864">프로그램이 종료되었습니다.<br><small style="color:#6b7587">이 창을 닫아 주세요.</small></div>';
  setTimeout(() => { try { window.close(); } catch (e) { } }, 300);
});
$("#menuBtn").onclick = () => $("#side").classList.toggle("collapsed");

// ------------------------------------------------------------------ menu / router
const MENU = [
  ["작업", [["scan", "📷", "스캔입력"], ["live", "📡", "실시간 스캔"], ["result", "📊", "집계결과"], ["upload", "⬆", "심포니업로드"], ["vendor", "🔄", "업체파일 변환"]]],
  ["조회·수정", [["price", "💲", "가격조회"], ["edit", "✎", "상품수정"], ["works", "🗂", "보관조회·작업목록"], ["trace", "🔎", "작업검색"], ["find", "📦", "보관함검색"]]],
  ["자료", [["db", "🗃", "DB"], ["master", "💾", "DB_백업"], ["store", "🏬", "보관함"], ["log", "📜", "작업기록"], ["mobile", "📱", "모바일 파일"]]],
  ["관리", [["users", "👥", "직원·계정", 1], ["settings", "⚙", "설정", 1], ["data", "🛠", "데이터 관리", 1]]],
  ["도움말", [["help", "❓", "사용 안내"]]]
];
function buildMenu() {
  $("#menu").innerHTML = MENU.map(([g, items]) => {
    const it = items.filter(i => !i[3] || ME.role === "admin");
    return it.length ? `<div class="grp">${g}</div>` + it.map(([k, ic, t]) => `<a data-k="${k}"><span class="ic">${ic}</span>${t}</a>`).join("") : "";
  }).join("");
  $$("#menu a").forEach(a => a.onclick = () => { location.hash = a.dataset.k; if (innerWidth <= 760) $("#side").classList.add("collapsed"); });
}
window.addEventListener("hashchange", () => { if (ME) go(location.hash.slice(1)); });
function go(k) {
  if (!PAGES[k]) k = "scan";
  if (CLEAN) { try { CLEAN(); } catch (e) { } CLEAN = null; }
  CUR = k;
  document.querySelectorAll("#bnav a").forEach(x => x.classList.toggle("on", x.dataset.b === k));
  $$("#menu a").forEach(a => a.classList.toggle("on", a.dataset.k === k));
  const main = $("#main"); main.innerHTML = ""; main.scrollTop = 0;
  const m = document.createElement("div"); main.appendChild(m);   // a fresh container per page: a slow page can never draw over the next one
  Promise.resolve(PAGES[k](m)).catch(e => { if (!["login", "error"].includes(e && e.message)) console.error(e); });
}

// ------------------------------------------------------------------ editable grid (spreadsheet-like)
class Grid {
  constructor(host, table, o = {}) {
    this.host = host; this.table = table; this.o = o; this.page = 1; this.q = ""; this.size = o.size || 100; this.sel = new Set(); this.cur = null; this.anchor = null; this.mode = "nav";
    this.sort = null; this.desc = false; this.composing = false;
    host.innerHTML = `<div class="pager noprint"><input class="gq" placeholder="${esc(o.searchHint || "검색 (바코드·상품명 …)")}" style="width:240px"><button class="gs">검색</button>
      <button class="gp">◀</button><span class="info"></span><button class="gn">▶</button>
      <select class="gz"><option>50</option><option selected>100</option><option>200</option><option>500</option></select><span class="info">줄씩</span>${o.toolbar || ""}</div>
      <div class="tw ${o.tall === false ? "" : "tall"}"><div class="tin" style="position:relative"></div></div>`;
    this.tw = $(".tw", host); this.tin = $(".tin", host);
    $(".gz", host).value = String(this.size);
    $(".gs", host).onclick = () => { this.q = $(".gq", host).value; this.page = 1; this.load(); };
    $(".gq", host).onkeydown = e => { if (e.key === "Enter") $(".gs", host).click(); };
    $(".gp", host).onclick = () => { if (this.page > 1) { this.page--; this.load(); } };
    $(".gn", host).onclick = () => { if (this.page * this.size < this.data.total) { this.page++; this.load(); } };
    $(".gz", host).onchange = e => { this.size = +e.target.value; this.page = 1; this.load(); };
    this.tw.addEventListener("mousedown", e => this.mouse(e));
    this.tw.addEventListener("dblclick", e => { const td = e.target.closest("td[data-c]"); if (td) this.beginEdit(+td.parentNode.dataset.r, +td.dataset.c, null); });
  }
  get editable() { return this.o.editable !== false; }
  ro(c) { return !this.editable || (this.o.readonlyCols || []).includes(c); }
  async load() {
    const j = await api("grid", { table: this.table, q: this.q, page: this.page, size: this.size, sort: this.sort, desc: this.desc });
    this.data = j; this.sel.clear(); this.cur = this.cur && this.cur[0] < j.rows.length ? this.cur : null; this.render();
    if (this.o.onload) this.o.onload(j);
  }
  render() {
    const j = this.data, pages = Math.max(1, Math.ceil(j.total / j.size));
    $(".pager .info", this.host).textContent = `${j.total.toLocaleString()}건 · ${j.page}/${pages} 쪽`;
    let h = `<table class="t"><thead><tr><th>#</th>${j.cols.map(c => `<th>${esc(c)}</th>`).join("")}</tr></thead><tbody>`;
    j.rows.forEach((r, ri) => {
      h += `<tr data-r="${ri}"><td class="rn">${(j.page - 1) * j.size + ri + 1}</td>`;
      j.cols.forEach((c, ci) => { const v = r.v[ci]; h += `<td data-c="${ci}" class="${typeof v === "number" ? "n" : ""} ${this.ro(ci) ? "ro" : ""}">${esc(v)}</td>`; });
      h += "</tr>";
    });
    h += "</tbody></table>"; if (!j.rows.length) h += '<div class="note" style="margin:12px">표시할 줄이 없습니다.</div>';
    this.tin.innerHTML = h;
    // one persistent input element: it keeps the keyboard focus, so Korean IME typing starts a cell edit without losing the first letter
    const ed = this.ed = document.createElement("input");
    ed.className = "gedit"; ed.autocomplete = "off"; ed.spellcheck = false;
    ed.style.cssText = "position:absolute;z-index:3;opacity:0;pointer-events:none;border:0;padding:0 8px;margin:0;outline:none;background:#fffdee;font:inherit";
    this.tin.appendChild(ed); this.mode = "nav";
    ed.addEventListener("keydown", e => this.key(e));
    ed.addEventListener("compositionstart", () => { this.composing = true; this.startTyping(); });
    ed.addEventListener("compositionend", () => { this.composing = false; });
    ed.addEventListener("input", () => { if (this.mode === "nav" && ed.value !== "") this.startTyping(); });
    ed.addEventListener("paste", e => this.paste(e));
    ed.addEventListener("copy", e => this.copy(e));
    ed.addEventListener("blur", () => { setTimeout(() => { if (this.mode === "edit" && document.activeElement !== ed && !this.composing) this.commit(); }, 0); });
    this.paint();
  }
  cell(r, c) { return $(`tr[data-r="${r}"] td[data-c="${c}"]`, this.tin); }
  place(on) {
    const ed = this.ed; if (!ed) return;
    const td = this.cur ? this.cell(this.cur[0], this.cur[1]) : null;
    if (!td) { ed.style.opacity = 0; return; }
    ed.style.left = td.offsetLeft + "px"; ed.style.top = td.offsetTop + "px"; ed.style.width = Math.max(td.offsetWidth, 90) + "px"; ed.style.height = td.offsetHeight + "px";
    ed.style.opacity = on ? 1 : 0; ed.style.pointerEvents = on ? "auto" : "none"; ed.style.outline = on ? "2px solid #2f6fed" : "none";
  }
  paint() {
    $$("td.cur,td.rng", this.tin).forEach(t => t.classList.remove("cur", "rng"));
    $$("tr.sel", this.tin).forEach(t => t.classList.remove("sel"));
    this.sel.forEach(r => { const t = $(`tr[data-r="${r}"]`, this.tin); if (t) t.classList.add("sel"); });
    if (this.cur) {
      if (this.anchor && (this.anchor[0] !== this.cur[0] || this.anchor[1] !== this.cur[1])) {
        const [r1, r2] = [Math.min(this.anchor[0], this.cur[0]), Math.max(this.anchor[0], this.cur[0])], [c1, c2] = [Math.min(this.anchor[1], this.cur[1]), Math.max(this.anchor[1], this.cur[1])];
        for (let r = r1; r <= r2; r++)for (let c = c1; c <= c2; c++) { const t = this.cell(r, c); if (t) t.classList.add("rng"); }
      }
      const t = this.cell(this.cur[0], this.cur[1]); if (t) { t.classList.add("cur"); t.scrollIntoView({ block: "nearest", inline: "nearest" }); }
    }
    this.place(this.mode === "edit");
  }
  focus() { if (this.ed) this.ed.focus({ preventScroll: true }); }
  mouse(e) {
    if (e.target === this.ed) return;
    if (this.mode === "edit") this.commit();
    const rn = e.target.closest("td.rn");
    if (rn) {
      const r = +rn.parentNode.dataset.r;
      if (e.shiftKey && this.lastSel !== undefined) { const [a, b] = [Math.min(r, this.lastSel), Math.max(r, this.lastSel)]; for (let i = a; i <= b; i++)this.sel.add(i); }
      else if (this.sel.has(r)) this.sel.delete(r); else this.sel.add(r);
      this.lastSel = r; this.paint(); e.preventDefault(); this.focus(); return;
    }
    const td = e.target.closest("td[data-c]");
    if (td) {
      const pos = [+td.parentNode.dataset.r, +td.dataset.c];
      if (e.shiftKey && this.cur) { if (!this.anchor) this.anchor = this.cur; this.cur = pos; } else { this.cur = pos; this.anchor = null; }
      this.paint(); e.preventDefault(); this.focus();
    }
  }
  selectedIds() { return Array.from(this.sel).map(r => this.data.rows[r].id); }
  move(dr, dc, shift) {
    if (!this.cur) this.cur = [0, 0];
    if (shift && !this.anchor) this.anchor = this.cur; if (!shift) this.anchor = null;
    this.cur = [Math.max(0, Math.min(this.data.rows.length - 1, this.cur[0] + dr)), Math.max(0, Math.min(this.data.cols.length - 1, this.cur[1] + dc))]; this.paint();
  }
  key(e) {
    if (!this.data || !this.data.rows.length) return;
    const k = e.key;
    if (this.mode === "edit") {
      if (this.composing || e.isComposing || k === "Process") return;
      if (k === "Enter") { e.preventDefault(); this.commit(); this.move(e.shiftKey ? -1 : 1, 0); }
      else if (k === "Tab") { e.preventDefault(); this.commit(); this.move(0, e.shiftKey ? -1 : 1); }
      else if (k === "Escape") { e.preventDefault(); this.cancelEdit(); }
      else if (k === "ArrowDown") { e.preventDefault(); this.commit(); this.move(1, 0); }
      else if (k === "ArrowUp") { e.preventDefault(); this.commit(); this.move(-1, 0); }
      return;
    }
    if (k === "ArrowDown") { this.move(1, 0, e.shiftKey); e.preventDefault(); }
    else if (k === "ArrowUp") { this.move(-1, 0, e.shiftKey); e.preventDefault(); }
    else if (k === "ArrowLeft") { this.move(0, -1, e.shiftKey); e.preventDefault(); }
    else if (k === "ArrowRight") { this.move(0, 1, e.shiftKey); e.preventDefault(); }
    else if (k === "Tab") { this.move(0, e.shiftKey ? -1 : 1); e.preventDefault(); }
    else if (k === "PageDown") { this.move(10, 0); e.preventDefault(); }
    else if (k === "PageUp") { this.move(-10, 0); e.preventDefault(); }
    else if (k === "Enter" || k === "F2") { if (this.cur) this.beginEdit(this.cur[0], this.cur[1], null); e.preventDefault(); }
    else if (k === "Delete" || k === "Backspace") { if (this.cur && !this.ro(this.cur[1])) this.apply([{ r: this.cur[0], c: this.cur[1], v: "" }]); e.preventDefault(); }
    else if (k === "Escape") { this.anchor = null; this.paint(); }
  }
  startTyping() {   // first keystroke / IME composition on a selected cell: edit with what is being typed
    if (this.mode !== "nav") return;
    if (!this.cur || this.ro(this.cur[1])) { this.ed.value = ""; return; }
    this.editing = { r: this.cur[0], c: this.cur[1], old: this.data.rows[this.cur[0]].v[this.cur[1]] };
    this.mode = "edit"; this.place(true);
  }
  beginEdit(r, c, text) {
    if (this.ro(c)) return;
    this.cur = [r, c]; this.anchor = null;
    const old = this.data.rows[r].v[c];
    this.editing = { r, c, old }; this.mode = "edit";
    this.ed.value = text !== null ? text : (old ?? ""); this.paint(); this.ed.focus(); if (text === null) this.ed.select();
  }
  cancelEdit() { this.mode = "nav"; this.editing = null; this.ed.value = ""; this.place(false); this.focus(); }
  commit() {
    if (this.mode !== "edit" || !this.editing) return;
    const { r, c, old } = this.editing, val = this.ed.value; this.mode = "nav"; this.editing = null; this.ed.value = ""; this.place(false); this.focus();
    if (String(val) === String(old ?? "")) return;
    this.apply([{ r, c, v: val }]);
  }
  async apply(list, reload) {
    const ups = list.map(x => ({ id: this.data.rows[x.r].id, col: x.c, value: x.v }));
    try {
      await api("grid_update", { table: this.table, updates: ups });
      if (reload || this.o.reloadOnEdit) await this.load();
      else list.forEach(x => { this.data.rows[x.r].v[x.c] = x.v === "" ? null : (isNum(x.v) && this.o.numCols && this.o.numCols.includes(x.c) ? Number(String(x.v).replace(/,/g, "")) : x.v); const t = this.cell(x.r, x.c); if (t) t.textContent = x.v; });
    } catch (e) { await this.load(); }
    this.focus();
  }
  copy(e) {
    if (this.mode === "edit" || !this.cur) return;
    const a = this.anchor || this.cur, [r1, r2] = [Math.min(a[0], this.cur[0]), Math.max(a[0], this.cur[0])], [c1, c2] = [Math.min(a[1], this.cur[1]), Math.max(a[1], this.cur[1])];
    const out = []; for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++)row.push(this.data.rows[r].v[c] ?? ""); out.push(row.join("\t")); }
    e.clipboardData.setData("text/plain", out.join("\n")); e.preventDefault(); toast("복사했습니다.");
  }
  async paste(e) {
    if (this.mode === "edit" || !this.cur) return;
    e.preventDefault();
    if (!this.editable) { toast("이 표는 직접 고칠 수 없습니다.", true); return; }
    const txt = e.clipboardData.getData("text/plain"); if (!txt) return;
    const lines = txt.replace(/\r\n?/g, "\n").replace(/\n$/, "").split("\n").map(l => l.split("\t"));
    const list = []; let cut = false;
    lines.forEach((cols, i) => cols.forEach((v, j) => {
      const r = this.cur[0] + i, c = this.cur[1] + j;
      if (r >= this.data.rows.length) { cut = true; return; } if (c >= this.data.cols.length || this.ro(c)) return;
      list.push({ r, c, v });
    }));
    if (!list.length) return;
    await this.apply(list, true);
    toast(`${list.length}칸을 붙여넣었습니다.` + (cut ? "\n(현재 쪽의 마지막 줄까지만 반영됩니다. 많은 자료는 '붙여넣기 불러오기'를 쓰세요)" : ""));
  }
}

// ------------------------------------------------------------------ file import (button or drag & drop)
async function uploadFile(file, kind = "") {
  const done = busy("파일을 올리는 중…");
  try {
    const r = await fetch("/upload?name=" + encodeURIComponent(file.name) + "&kind=" + kind, { method: "POST", body: file });
    const j = await r.json(); if (!r.ok) { toast(j.error || "업로드 실패", true); throw new Error("error"); }
    return j;
  } finally { done(); }
}
async function importFlow(file, kind) {
  if (!file) return;
  if (kind === "data" ? !/\.xlsx$/i.test(file.name) : !/\.(xlsx|csv|txt|tsv)$/i.test(file.name)) { toast(kind === "data" ? "백업 엑셀 파일(.xlsx)만 불러올 수 있습니다." : "엑셀(.xlsx) 또는 CSV 파일만 불러올 수 있습니다. (.xls 는 엑셀에서 .xlsx 로 저장해서 올려 주세요)", true); return; }
  const up = await uploadFile(file, kind);
  const pref = { db: "DB", master: "DB_백업", scan: "스캔" }[kind];
  const sheetSel = up.sheets.length > 1 ? `<div><label>불러올 시트</label><select id="shs">${up.sheets.map(s => `<option ${s === pref ? "selected" : ""}>${esc(s)}</option>`).join("")}</select></div>` : "";
  let modes = "", def = "";
  if (kind === "db") modes = `<div><label>불러오는 방식</label><select id="md"><option value="add">기존 자료에 추가</option><option value="replace">기존 자료를 모두 지우고 새로 불러오기</option></select></div>`;
  if (kind === "master") modes = `<div><label>불러오는 방식</label><select id="md"><option value="merge">합침 (같은 바코드는 새 값으로 갱신, 없는 바코드는 추가)</option><option value="replace">모두 지우고 바꿈</option></select></div>`;
  if (kind === "scan") modes = `<div><label>스캔입력에 가져오는 방식</label><select id="md"><option value="replace">스캔입력 내용을 지우고 가져오기</option><option value="append">스캔입력 뒤에 이어 붙이기</option></select></div>`;
  if (kind === "data") modes = `<div class="note err">현재 DB·DB_백업·보관함·작업기록·작업목록이 이 파일의 내용으로 바뀝니다.</div>`;
  const label = { db: "DB", master: "DB_백업", scan: "스캔입력", data: "데이터 복원" }[kind];
  const o = await dialog({
    title: `'${up.name}' → ${label}`, html: `<div class="cols2" style="grid-template-columns:1fr">${sheetSel}${modes}</div>`,
    buttons: [{ t: "취소", v: null }, { t: "불러오기", v: b => ({ sheet: $("#shs", b) ? $("#shs", b).value : null, mode: $("#md", b) ? $("#md", b).value : undefined }), cls: kind === "data" ? "danger" : "pri" }]
  });
  if (!o) { return; }
  const done = busy("불러오는 중…");
  let r;
  try { r = await api("import", { id: up.id, kind, sheet: o.sheet, mode: o.mode, name: up.name || file.name }); } finally { done(); }
  let msg = "";
  if (kind === "db") msg = `DB에 ${r.added.toLocaleString()}줄을 불러왔습니다.` + (r.skipped ? `\n(바코드가 없어 건너뜀 ${r.skipped}줄)` : "") + (r.new_cols && r.new_cols.length ? `\n새로 추가된 열: ${r.new_cols.join(", ")}` : "");
  if (kind === "master") msg = `DB_백업: ${r.rows.toLocaleString()}줄 처리 (새 바코드 ${r.new.toLocaleString()}개, 전체 ${r.total.toLocaleString()}개)`;
  if (kind === "scan") msg = `스캔입력에 ${r.n.toLocaleString()}건을 가져왔습니다. (시트: ${r.sheet})` + (r.job ? `\n작업명: ${r.job}` : "");
  if (kind === "data") msg = "복원했습니다: " + Object.entries(r).map(([k, v]) => `${k} ${v}`).join(", ");
  toast(msg);
  if (kind === "scan" && CUR !== "scan") location.hash = "scan"; else go(CUR);
}
function dropzone(el, kind, text) {
  el.classList.add("dz");
  el.innerHTML = `<div style="font-size:16px">${text || "📂 엑셀·CSV 파일을 여기로 끌어다 놓거나 클릭해서 고르세요"}</div><small>${kind === "data" ? ".xlsx 파일" : ".xlsx · .csv 파일"}</small>`;
  el.onclick = run(async () => importFlow(await pickFile(kind === "data" ? ".xlsx" : undefined), kind));
  el.addEventListener("dragover", e => { e.preventDefault(); el.classList.add("over"); });
  el.addEventListener("dragleave", () => el.classList.remove("over"));
  el.addEventListener("drop", e => { el.classList.remove("over"); });
}
// global drag & drop on the whole window
(() => {
  let depth = 0;
  const target = () => ({ db: "db", master: "master", data: "data" }[CUR] || "scan");
  const hint = () => ({ db: "DB로 불러옵니다", master: "DB_백업으로 불러옵니다", data: "데이터 복원", scan: "스캔입력으로 가져옵니다" }[target()]);
  const ov = () => { let o = $("#dropov"); if (!o) { o = document.createElement("div"); o.id = "dropov"; o.style.cssText = "position:fixed;inset:0;background:rgba(47,111,237,.18);border:4px dashed #2f6fed;z-index:80;display:flex;align-items:center;justify-content:center;font-size:28px;color:#1f3864;font-weight:700;pointer-events:none"; document.body.appendChild(o); } return o; };
  window.addEventListener("dragenter", e => { if (!ME || !e.dataTransfer || !Array.from(e.dataTransfer.types).includes("Files")) return; depth++; const o = ov(); o.textContent = "📂 여기에 놓으면 " + hint(); o.classList.remove("hide"); });
  window.addEventListener("dragleave", () => { depth = Math.max(0, depth - 1); if (!depth) { const o = $("#dropov"); if (o) o.remove(); } });
  window.addEventListener("dragover", e => { if (e.dataTransfer && Array.from(e.dataTransfer.types).includes("Files")) e.preventDefault(); });
  window.addEventListener("drop", e => {
    const o = $("#dropov"); if (o) o.remove(); depth = 0;
    if (!ME || !e.dataTransfer || !e.dataTransfer.files.length) return; e.preventDefault();
    const f = e.dataTransfer.files[0];
    if (CUR === "vendor" && window.vendorDrop) { window.vendorDrop(f); return; }
    run(async () => {
      let k = target();
      if (CUR === "scan" || CUR === "result" || CUR === "upload" || CUR === "mobile" || !["db", "master", "data"].includes(CUR)) {
        if (!["scan", "result", "upload", "mobile"].includes(CUR)) {
          const c = await choose(`'${f.name}' 파일을 어디로 불러올까요?`, ["스캔입력 (스캔한 바코드)", "DB", "DB_백업", "취소"]);
          if (c === 0) k = "scan"; else if (c === 1) k = "db"; else if (c === 2) k = "master"; else return;
          if ((k === "db" || k === "master") && ME.role !== "admin" && k === "db") { /* any user may import */ }
        } else k = "scan";
      }
      await importFlow(f, k);
    })();
  });
})();

// ------------------------------------------------------------------ pages
const PAGES = {};
const cache = {};
async function getSettings() { cache.s = await api("settings"); return cache.s; }
function statusCls(s) { return s === "정상" ? "st-정상" : s === "자리수" ? "st-자리수" : "st-자료"; }
function digitCheck(bc) { return INFO.digits > 0 && bc.length !== INFO.digits; }

PAGES.scan = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  const S = await getSettings(), W = (await api("workers")).workers;
  el.innerHTML = `<h2>스캔입력</h2>
  <div class="card"><div class="row">
    <div><label>작업명</label><input id="jb" class="y" style="width:220px" placeholder="예: 입고체크"></div>
    <div><label>일자</label><input id="dt" type="date" class="y"></div>
    <div><label>작업자</label><select id="wk" class="y" style="min-width:170px"></select></div>
    <div><label>조회 자료 ▶</label><select id="md" class="y">${INFO.modes.map(m => `<option>${esc(m)}</option>`).join("")}</select></div>
    <span class="grow"></span>
    <button id="bSave" class="pri">보관함에 저장</button><button id="bNew" class="danger">새 작업(지우기)</button>
  </div></div>
  <div class="stats" id="st"></div>
  <div class="scanbox noprint"><input id="bc" class="bc" placeholder="바코드를 스캔하세요 (스캔 후 자동 Enter)" autocomplete="off"><input id="qty" class="qty" placeholder="수량 (${esc(S.defqty)})" autocomplete="off"><button id="bAdd" class="pri">추가</button>
    <button id="bImp">모바일 파일 가져오기</button><span id="msg" style="font-weight:700"></span></div>
  <div id="dzx" class="dz sm noprint"></div>
  <div class="tw"><div id="tb"></div></div>`;
  dropzone($("#dzx"), "scan");
  const wk = $("#wk"); wk.innerHTML = W.map(w => `<option>${esc(w)}</option>`).join("");
  let first = true;
  async function refresh() {
    const v = await api("scan_view"), m = v.meta;
    if (first) {
      if (!$("#jb").value) $("#jb").value = m.job; $("#dt").value = m.date; $("#md").value = m.mode;
      if (m.worker && !W.includes(m.worker)) wk.insertAdjacentHTML("afterbegin", `<option>${esc(m.worker)}</option>`);
      wk.value = m.worker; first = false;
    }
    $("#st").innerHTML = `<div class="stat"><b>${v.n.toLocaleString()}</b><span>스캔 건수</span></div><div class="stat"><b>${v.kinds.toLocaleString()}</b><span>상품 종류</span></div>
      <div class="stat"><b>${num(v.qty)}</b><span>총 수량</span></div><div class="stat ${v.n_missing ? "warn" : ""}"><b>${v.n_missing}</b><span>자료에 없음(건)</span></div>
      <div class="stat ${v.n_digit ? "bad" : ""}"><b>${v.n_digit}</b><span>자리수 확인(건)</span></div><div class="stat"><b>${v.db_count.toLocaleString()}</b><span>DB 상품수</span></div><div class="stat"><b>${v.master_count.toLocaleString()}</b><span>DB_백업 상품수</span></div>`;
    $("#tb").innerHTML = `<table class="t stab"><thead><tr><th>번호</th><th>바코드</th><th>수량</th><th>상품명</th><th>상태</th><th class="n">DB 수량</th><th class="n">누적수량</th><th class="n">차이</th><th class="n">판매가</th><th></th></tr></thead><tbody>` +
      v.rows.map(r => `<tr class="${r.status === "자리수" ? "badrow" : r.status === "자료 없음" ? "missrow" : ""}" data-id="${r.id}"><td class="rn" style="cursor:default">${r.no}</td><td data-f="bc">${esc(r.bc)}</td><td class="n" data-f="qty">${r.qty === null ? '<span style="color:#9aa">' + esc(S.defqty) + "</span>" : num(r.qty)}</td>
        <td>${esc(r.name)}</td><td class="${statusCls(r.status)}">${esc(r.status)}</td><td class="n">${num(r.dbqty)}</td><td class="n">${num(r.total)}</td><td class="n">${r.diff === null ? "" : (r.diff > 0 ? "+" : "") + num(r.diff)}</td><td class="n">${num(r.price)}</td>
        <td><button class="danger" data-del="${r.id}" style="padding:2px 8px">✕</button></td></tr>`).join("") + "</tbody></table>";
    $$("#tb [data-del]").forEach(b => b.onclick = run(async () => { await api("scan_delete", { id: +b.dataset.del }); refresh(); }));
    $$("#tb td[data-f]").forEach(td => td.ondblclick = () => {
      const id = +td.parentNode.dataset.id, f = td.dataset.f, old = td.textContent.trim(); td.innerHTML = `<input value="${esc(f === "qty" && old === S.defqty ? "" : old)}" style="width:150px">`;
      const i = $("input", td); i.focus(); i.select(); let done = false;
      const fin = run(async (save) => { if (done) return; done = true; if (save) { await api("scan_update", { id, [f]: i.value.trim() }); } refresh(); });
      i.onkeydown = e => { if (e.key === "Enter") fin(true); if (e.key === "Escape") fin(false); }; i.onblur = () => fin(true);
    });
  }
  const saveMeta = run(async () => { await api("scan_meta", { job: $("#jb").value, date: $("#dt").value, worker: wk.value, mode: $("#md").value }); refresh(); });
  ["jb", "dt", "wk", "md"].forEach(i => $("#" + i).onchange = saveMeta);
  const add = run(async () => {
    const bc = $("#bc").value.trim(); if (!bc) return; const q = $("#qty").value.trim();
    $("#bc").value = ""; $("#qty").value = "";
    try {
      const r = await api("scan_add", { bc, qty: q });
      const m = $("#msg");
      if (r.digit_bad) { beep(3); m.style.color = "#c62828"; m.textContent = `⚠ 자리수 확인: ${bc} (${bc.length}자리)`; }
      else if (!r.found) { beep(2); m.style.color = "#c76a00"; m.textContent = `자료에 없음: ${bc}`; }
      else { beep(1); m.style.color = "#1b8a4b"; m.textContent = `${r.name}`; }
    } catch (e) { }
    $("#bc").focus(); refresh();
  });
  $("#bc").onkeydown = e => { if (e.key === "Enter" || (e.key === "Tab" && !e.shiftKey && $("#bc").value.trim())) { e.preventDefault(); add(); } };  // 스캐너 건이 Enter 대신 Tab 을 보내도 바로 추가
  $("#qty").onkeydown = e => { if (e.key === "Enter") add(); };
  $("#bAdd").onclick = add;
  $("#bImp").onclick = run(async () => importFlow(await pickFile(), "scan"));
  $("#bNew").onclick = run(async () => { if (!await ask("지금 스캔한 내용을 모두 지우고 새 작업을 시작할까요?\n(보관함에 저장하지 않은 내용은 사라집니다)", "지우기", true)) return; await api("scan_clear"); first = true; await refresh(); });
  $("#bSave").onclick = run(async () => {
    const v = await api("scan_view"); if (!v.n) return info("저장할 스캔 내용이 없습니다. 먼저 스캔해 주세요.");
    if (!v.meta.job) { $("#jb").focus(); return info("작업명을 먼저 입력하세요."); }
    const key = `${v.meta.date} | ${v.meta.job}`;
    const c = await choose(`'${key}' 작업을 보관함에 저장합니다.\n스캔 ${v.n}건 · 총 수량 ${v.qty}\n수량 반영 방식: ${S.store_mode}\n\n저장한 뒤 스캔입력을 비울까요?`, ["저장하고 비우기", "저장만 하기", "취소"]);
    if (c === 2 || c < 0) return;
    const d = { clear: c === 0 };
    for (; ;) {
      const r = await api("save_work", d);
      if (r.need === "replace") { if (!await ask(r.message, "바꿔서 저장")) return; d.replace = true; continue; }
      if (r.need === "unreg") { if (!await ask(r.message, "그대로 저장")) return; d.ok_unreg = true; continue; }
      toast(`저장했습니다: ${r.key}\n${r.n}줄 · 보관함 상품 ${r.store_total.toLocaleString()}개`); if (c === 0) first = true; refresh(); return;
    }
  });
  await refresh(); $("#bc").focus();
  // 다른 기기(폰·스캐너 건)에서 올린 스캔을 2초마다 확인해서 자동으로 보여줌 (표 안에서 고치는 중이면 건너뜀)
  let lastV = null;
  const poll = async () => {
    if (document.hidden || CUR !== "scan" || $("#tb input")) return;
    try {
      const r = await fetch("/api/scan_ver", { method: "POST", headers: { "Content-Type": "application/json" }, body: "{}" });
      if (!r.ok) return; const j = await r.json();
      if (lastV !== null && j.v !== lastV) { await refresh(); }
      lastV = j.v;
    } catch (e) { }
  };
  const pt = setInterval(poll, 2000); CLEAN = () => clearInterval(pt);
};

// ------------------------------------------------------------------ 실시간 스캔 (스캐너 건 · 폰/PC 공용)
PAGES.live = async function (el) {
  const $ = (s, e = el) => e.querySelector(s);
  const S = await getSettings();
  let net = null; try { net = await api("net_info"); } catch (e) { }
  const addr = net && net.ips.length ? net.ips.map(i => `http://${i}:${net.port}/`).join("  또는  ") : "";
  el.innerHTML = `<h2>실시간 스캔 <small style="color:#6b7587;font-weight:400">스캐너 건으로 스캔하면 바로 스캔입력에 올라갑니다</small></h2>
  <div class="card"><div class="row">
    <div><label>작업명</label><input id="jb" class="y" style="width:200px" placeholder="예: 입고체크"></div>
    <div><label>수량 (비우면 ${esc(S.defqty)})</label><input id="qty" class="y" style="width:90px" inputmode="numeric" autocomplete="off"></div>
    <label style="display:flex;align-items:center;gap:6px;margin-top:18px"><input type="checkbox" id="kb" style="width:auto"> 화면 키보드 사용 (직접 입력할 때)</label>
  </div></div>
  <div class="stats" id="st"></div>
  <div class="scanbox"><input id="bc" class="bc" style="font-size:22px;height:54px" placeholder="여기에 커서를 두고 스캐너 건으로 스캔" autocomplete="off" autocapitalize="off" inputmode="none"><button id="bAdd" class="pri" style="height:54px">추가</button></div>
  <div class="row" style="margin:0 0 8px"><button id="bLast" class="danger">↶ 마지막 줄 삭제</button></div>
  <div id="big" style="margin:10px 0;padding:16px;border-radius:10px;background:#eef1f7;font-size:20px;font-weight:700;min-height:28px;text-align:center">스캔을 기다리는 중…</div>
  <div class="tw"><div id="tb"></div></div>
  <div class="note" style="margin-top:12px"><b>쓰는 방법</b><br>① 스캐너 건을 폰/PC 에 블루투스(키보드 모드) 또는 USB 로 연결합니다.<br>② 이 화면의 입력칸에 커서가 있는 상태에서 스캔하면 자동으로 서버에 올라가고, PC 의 [스캔입력] 화면에 2초 안에 나타납니다.<br>③ 같은 아이디로 로그인한 기기끼리 스캔 내용을 함께 씁니다.${addr ? `<br>④ 이 프로그램의 내부망 주소: <b>${esc(addr)}</b>` : ""}${net && !net.lan ? `<br><span style="color:#c62828">※ 지금은 이 PC 에서만 열려 있습니다. 폰에서 접속하려면 [설정] → [내부망 접속] 을 켜세요.</span>` : ""}</div>`;
  const bc = $("#bc"), big = $("#big");
  const setBig = (t, bg, fg) => { big.textContent = t; big.style.background = bg; big.style.color = fg; };
  async function refresh() {
    const v = await api("scan_recent", { n: 10 });
    if (!$("#jb").value && document.activeElement !== $("#jb")) $("#jb").value = v.meta.job;
    $("#st").innerHTML = `<div class="stat"><b>${v.n.toLocaleString()}</b><span>스캔 건수</span></div><div class="stat"><b>${v.kinds.toLocaleString()}</b><span>상품 종류</span></div><div class="stat"><b>${num(v.qty)}</b><span>총 수량</span></div>`;
    $("#tb").innerHTML = `<table class="t"><thead><tr><th>번호</th><th>바코드</th><th>수량</th><th>상품명</th><th>상태</th><th></th></tr></thead><tbody>` + v.rows.map(r => `<tr class="${r.status === "자리수" ? "badrow" : r.status === "자료 없음" ? "missrow" : ""}"><td class="rn" style="cursor:default">${r.no}</td><td>${esc(r.bc)}</td><td class="n">${r.qty === null ? '<span style="color:#9aa">' + esc(S.defqty) + "</span>" : num(r.qty)}</td><td>${esc(r.name)}</td><td class="${statusCls(r.status)}">${esc(r.status)}</td><td><button class="danger" data-del="${r.id}" style="padding:2px 8px">✕</button></td></tr>`).join("") + "</tbody></table>";
    el.querySelectorAll("[data-del]").forEach(b => b.onclick = run(async () => { await api("scan_delete", { id: +b.dataset.del }); refresh(); }));
  }
  let busy = false;
  const add = run(async () => {
    const code = bc.value.trim(); if (!code || busy) return; const q = $("#qty").value.trim();
    bc.value = ""; $("#qty").value = ""; busy = true;
    try {
      const r = await api("scan_add", { bc: code, qty: q });
      if (r.digit_bad) { beep(3); setBig(`⚠ 자리수 확인: ${code} (${code.length}자리)`, "#fde8e8", "#c62828"); }
      else if (!r.found) { beep(2); setBig(`자료에 없음: ${code}`, "#fff3e0", "#c76a00"); }
      else { beep(1); setBig(`${r.name}${q ? "  × " + q : ""}`, "#e3f6ea", "#1b8a4b"); }
    } catch (e) { setBig("전송 실패 — 연결을 확인하세요: " + code, "#fde8e8", "#c62828"); bc.value = code; }
    busy = false; bc.focus(); refresh();
  });
  bc.onkeydown = e => { if (e.key === "Enter" || (e.key === "Tab" && !e.shiftKey && bc.value.trim())) { e.preventDefault(); add(); } };  // 스캐너 건이 Tab 을 보내도 바로 추가
  $("#bAdd").onclick = add;
  $("#bLast").onclick = run(async () => {
    const v = await api("scan_recent", { n: 1 });
    if (!v.rows.length) { toast("지울 줄이 없습니다."); bc.focus(); return; }
    const r = v.rows[0];
    await api("scan_delete", { id: r.id });
    setBig(`삭제함: ${r.bc}${r.name ? "  " + r.name : ""}`, "#eef1f7", "#6b7587");
    bc.focus(); refresh();
  });
  $("#jb").onchange = run(async () => { await api("scan_meta", { job: $("#jb").value }); });
  $("#qty").onkeydown = e => { if (e.key === "Enter") { e.preventDefault(); bc.focus(); } };
  $("#kb").onchange = () => { bc.setAttribute("inputmode", $("#kb").checked ? "text" : "none"); bc.blur(); bc.focus(); };
  // 스캐너 건 입력이 끊기지 않게 커서를 입력칸에 되돌림 (다른 입력칸을 쓰는 중이면 그대로 둠)
  const keep = setInterval(() => { const a = document.activeElement; if (CUR === "live" && !document.hidden && (!a || a === document.body)) bc.focus(); }, 800);
  const poll = setInterval(async () => { if (!document.hidden && CUR === "live") { try { await refresh(); } catch (e) { } } }, 3000);
  CLEAN = () => { clearInterval(keep); clearInterval(poll); };
  await refresh(); bc.focus();
};

// ---- barcode drawing (EAN-13 / Code128) -> SVG string
const BC = (() => {
  const L = ["0001101","0011001","0010011","0111101","0100011","0110001","0101111","0111011","0110111","0001011"];
  const G = ["0100111","0110011","0011011","0100001","0011101","0111001","0000101","0010001","0001001","0010111"];
  const R = ["1110010","1100110","1101100","1000010","1011100","1001110","1010000","1000100","1001000","1110100"];
  const PAR = ["LLLLLL","LLGLGG","LLGGLG","LLGGGL","LGLLGG","LGGLLG","LGGGLL","LGLGLG","LGLGGL","LGGLGL"];
  const C128 = ["212222","222122","222221","121223","121322","131222","122213","122312","132212","221213","221312","231212","112232","122132","122231","113222","123122","123221","223211","221132","221231","213212","223112","312131","311222","321122","321221","312212","322112","322211","212123","212321","232121","111323","131123","131321","112313","132113","132311","211313","231113","231311","112133","112331","132131","113123","113321","133121","313121","211331","231131","213113","213311","213131","311123","311321","331121","312113","312311","332111","314111","221411","431111","111224","111422","121124","121421","141122","141221","112214","112412","122114","122411","142112","142211","241211","221114","413111","241112","134111","111242","121142","121241","114212","124112","124211","411212","421112","421211","212141","214121","412121","111143","111341","131141","114113","114311","411113","411311","113141","114131","311141","411131","211412","211214","211232","2331112"];
  const bars = pat => { let o = "", x = 0; for (let i = 0; i < pat.length; i++) { const w = +pat[i]; if (i % 2 === 0) o += `<rect x="${x}" y="0" width="${w}" height="H"/>`; x += w; } return [o, x]; };
  function ean13(d) {
    let m = "101"; const p = PAR[+d[0]];
    for (let i = 1; i <= 6; i++) m += (p[i - 1] === "L" ? L : G)[+d[i]];
    m += "01010"; for (let i = 7; i <= 12; i++) m += R[+d[i]]; m += "101";
    return m;
  }
  function svg(code, h) {
    code = String(code || ""); h = h || 44;
    let body = "", w = 0, label = code;
    if (/^\d{13}$/.test(code)) {
      const m = ean13(code); w = m.length + 18;
      for (let i = 0; i < m.length; i++) if (m[i] === "1") body += `<rect x="${i + 9}" y="0" width="1" height="${h}"/>`;
    } else if (/^[\x20-\x7e]+$/.test(code)) {
      const vals = [104]; let sum = 104;
      for (let i = 0; i < code.length; i++) { const v = code.charCodeAt(i) - 32; vals.push(v); sum += v * (i + 1); }
      vals.push(sum % 103); vals.push(106);
      let x = 10;
      vals.forEach(v => { const pat = C128[v]; for (let i = 0; i < pat.length; i++) { const wd = +pat[i]; if (i % 2 === 0) body += `<rect x="${x}" y="0" width="${wd}" height="${h}"/>`; x += wd; } });
      w = x + 10;
    } else return "";
    return `<svg xmlns="http://www.w3.org/2000/svg" class="bcsvg" viewBox="0 0 ${w} ${h}" preserveAspectRatio="none" height="${h}" width="${Math.round(w * 1.6)}" fill="#000">${body}</svg>`;
  }
  return { svg };
})();

PAGES.result = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  const r = await api("result"), m = r.meta;
  el.innerHTML = `<h2>집계결과 <small style="color:#6b7587;font-weight:400">상품별 합계</small></h2>
  <div class="note"><b>${esc(m.job || "(작업명 없음)")}</b> · ${esc(m.date)} · 작업자 ${esc(m.worker || "-")}</div>
  <div class="stats"><div class="stat"><b>${r.kinds.toLocaleString()}</b><span>상품 종류</span></div><div class="stat"><b>${num(r.qty)}</b><span>총 수량</span></div>
  <div class="stat ${r.n_missing ? "warn" : ""}"><b>${r.n_missing}</b><span>자료 없음</span></div><div class="stat ${r.n_digit ? "bad" : ""}"><b>${r.n_digit}</b><span>자리수 확인</span></div><div class="stat"><b>${num(r.amount)}</b><span>입고금액 합계</span></div></div>
  <div class="row noprint" style="margin-bottom:10px"><button id="x1" class="pri">엑셀 파일로 저장</button><button id="x2">인쇄</button><button id="x3">심포니업로드 파일 만들기 →</button><label style="display:flex;align-items:center;gap:6px;margin-left:10px;color:#1b2333;font-size:14px"><input type="checkbox" id="bcShow" style="width:auto"> 바코드 그림 보기</label></div>
  <div class="tw tall"><table class="t rtab"><thead><tr><th>순번</th><th>바코드</th><th class="bcc">바코드 그림</th><th>상품명</th><th>규격</th><th class="n">수량 합계</th><th class="n">입고단가</th><th class="n">판매가</th><th class="n">입고금액</th><th>상태</th></tr></thead><tbody>` +
    r.rows.map(x => `<tr class="${x.status === "자리수" ? "badrow" : x.status === "자료 없음" ? "missrow" : ""}"><td class="rn" style="cursor:default">${x.no}</td><td>${esc(x.bc)}</td><td class="bcc" style="background:#fff;padding:3px 8px">${BC.svg(x.bc, 44)}</td><td>${esc(x.name)}</td><td>${esc(x.spec)}</td><td class="n">${num(x.qty)}</td><td class="n">${num(x.cost)}</td><td class="n">${num(x.price)}</td><td class="n">${num(x.amount)}</td><td class="${statusCls(x.status)}">${esc(x.status)}</td></tr>`).join("") + "</tbody></table></div>";
  $("#x1").onclick = () => { if (!r.rows.length) return info("집계할 스캔 내용이 없습니다."); download("/download/result"); };
  $("#x2").onclick = () => window.print(); $("#x3").onclick = () => { location.hash = "upload"; };
  const bs = $("#bcShow"); let on = false; try { on = localStorage.getItem("bcShow") === "1"; } catch (e) {}
  const apply = () => { $$(".bcc").forEach(c => c.style.display = bs.checked ? "" : "none"); };
  bs.checked = on; apply();
  bs.onchange = () => { try { localStorage.setItem("bcShow", bs.checked ? "1" : "0"); } catch (e) {} apply(); };
};

PAGES.upload = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  const p = await api("upload_preview");
  el.innerHTML = `<h2>심포니업로드</h2><div class="note">스캔한 바코드를 상품별로 합산해서 심포니에 올릴 엑셀 파일을 만듭니다. (바코드 · 수량 · 매입가)</div>
  <div class="row noprint" style="margin-bottom:10px"><button id="u1" class="pri">업로드 파일 저장 (바코드·수량)</button><button id="u2">매입가 포함 저장 (바코드·수량·매입가)</button></div>
  <div class="tw tall"><table class="t" style="width:auto;min-width:420px"><thead><tr><th>바코드</th><th class="n">수량</th><th class="n">매입가</th></tr></thead><tbody>${p.rows.map(r => `<tr><td>${esc(r.bc)}</td><td class="n">${num(r.qty)}</td><td class="n">${num(r.cost)}</td></tr>`).join("")}</tbody></table></div>`;
  const dl = c => { if (!p.n) return info("업로드할 내용이 없습니다. 먼저 스캔해 주세요."); download("/download/upload?cost=" + c); };
  $("#u1").onclick = () => dl(0); $("#u2").onclick = () => dl(1);
};


// ------------------------------------------------------------------ 업체파일 변환 (바코드·상품명·단가·수량 뽑기 -> 심포니 업로드 파일)
PAGES.vendor = async function (el) {
  const $ = (s, e = el) => e.querySelector(s);
  el.innerHTML = `<h2>업체파일 변환</h2><div class="note">업체에서 받은 엑셀(.xls · .xlsx)·CSV 파일에서 <b>바코드 · 상품명 · 단가 · 수량</b>만 뽑아 심포니 업로드 파일로 바꿉니다. 업체마다 제목(헤더)이 달라도 자동으로 찾아 주고, 틀리면 아래에서 열을 직접 고르거나 파일의 제목을 고쳐서 다시 올려 주세요.</div>
  <div id="vdz" class="dz"><div style="font-size:16px">📂 업체 엑셀·CSV 파일을 여기로 끌어다 놓거나 클릭해서 고르세요</div><small>.xls · .xlsx · .csv 파일</small></div><div id="vbody"></div>`;
  let ST = { sheet: null, hrow: null, cols: null, merge: true, excl: [] }, LAST = null;
  const OK = /\.(xls|xlsx|csv|txt|tsv)$/i;
  const send = async file => {
    if (!file) return;
    if (!OK.test(file.name)) { toast("엑셀(.xls .xlsx) 또는 CSV 파일만 올릴 수 있습니다.", true); return; }
    await uploadFile(file, "vendor");
    VENDOR_LOADED = true;
    ST = { sheet: null, hrow: null, cols: null, merge: ST.merge, excl: [] };
    await load();
  };
  window.vendorDrop = f => run(() => send(f))();
  const dz = $("#vdz");
  dz.onclick = run(async () => send(await pickFile(".xls,.xlsx,.csv,.txt,.tsv")));
  dz.addEventListener("dragover", e => { e.preventDefault(); dz.classList.add("over"); });
  dz.addEventListener("dragleave", () => dz.classList.remove("over"));
  dz.addEventListener("drop", () => dz.classList.remove("over"));
  const query = fmt => { const r = LAST, p = new URLSearchParams({ fmt, sheet: r.sheet, hrow: r.hrow, merge: ST.merge ? 1 : 0, excl: ST.excl.join(",") }); ["bc", "name", "cost", "qty"].forEach(k => p.set(k, r.cols[k] >= 0 ? r.cols[k] : "")); return "/download/vendor?" + p.toString(); };
  async function load() {
    const done = busy("읽는 중…");
    let r; try { r = await api("vendor_map", { sheet: ST.sheet, hrow: ST.hrow, cols: ST.cols, merge: ST.merge, excl: ST.excl }); } finally { done(); }
    LAST = r; ST.sheet = r.sheet; ST.hrow = r.hrow; ST.cols = r.cols;
    draw(r);
  }
  function draw(r) {
    const sel = (k, label, must) => `<div><label>${label}${must ? " *" : ""}${r.cols[k] >= 0 && r.cols[k] === r.auto[k] ? ' <small style="color:#2e7d32">자동 인식</small>' : ""}</label><select data-k="${k}" class="vc"><option value="-1">${must ? "(고르세요)" : "(사용 안 함)"}</option>${r.headers.map((h, i) => `<option value="${i}" ${r.cols[k] === i ? "selected" : ""}>${esc(h)}</option>`).join("")}</select></div>`;
    const warnRows = r.items.filter(i => i.warn.length).length;
    $("#vbody").innerHTML = `<div class="card"><div class="row"><div><b>${esc(r.name)}</b> <small style="color:#6b7587">(${num(r.n_rows)}줄)</small></div><div style="margin-left:auto"><button id="vnew" class="danger">새 작업</button></div>
      ${r.sheets.length > 1 ? `<div><label>시트</label><select id="vsh">${r.sheets.map(s => `<option ${s === r.sheet ? "selected" : ""}>${esc(s)}</option>`).join("")}</select></div>` : ""}</div>
      <div class="row" style="margin-top:8px;align-items:flex-end"><div><label>제목(헤더) 줄 번호 <small style="color:#6b7587">0 = 제목 없음 · 자동 ${r.auto_hrow}</small></label><input id="vh" type="number" min="0" value="${r.hrow}" style="width:90px"></div>
      ${sel("bc", "바코드 열", 1)}${sel("name", "상품명 열")}${sel("cost", "단가 열")}${sel("qty", "수량 열", 1)}</div>
      <label class="xck" style="display:flex;gap:6px;align-items:center;margin-top:8px"><input id="vm" type="checkbox" style="width:auto" ${ST.merge ? "checked" : ""}> 같은 바코드는 한 줄로 합치고 수량을 더함</label>
      <details style="margin-top:8px"><summary style="cursor:pointer;color:#3a5aa8">파일 위쪽 내용 보기 (제목 줄 번호 찾기)</summary><div class="tw" style="max-height:220px"><table class="t"><tbody>${r.head_rows.map(h => `<tr><td class="rn">${h[0]}</td>${h.slice(1).map(c => `<td>${esc(c)}</td>`).join("")}</tr>`).join("")}</tbody></table></div></details></div>
    ${r.problem ? `<div class="note err">${esc(r.problem)}</div>` : ""}
    <div class="card"><div style="font-size:15px">읽은 줄 <b>${num(r.n_lines)}</b>${r.n_dup ? ` → 같은 바코드 ${num(r.n_dup)}줄 합침` : ""} → 변환 <b style="color:#1f3864;font-size:18px">${num(r.n_items)}</b>건 · 수량 합계 <b>${num(r.sum_qty)}</b>${r.n_skipped ? ` · <span style="color:#c76a00">제외 ${num(r.n_skipped)}줄</span>` : ""}${r.n_warn ? ` · <span style="color:#c62828">확인 필요 ${num(r.n_warn)}건</span>` : ""}</div>
      <div class="row noprint" style="margin-top:10px"><button id="d1" class="pri" ${r.n_items ? "" : "disabled"}>심포니 업로드 파일 (바코드·수량)</button><button id="d2" ${r.n_items ? "" : "disabled"}>매입가 포함 (바코드·수량·매입가)</button><button id="d3" ${r.n_items ? "" : "disabled"}>추출 결과 (바코드·상품명·단가·수량)</button></div></div>
    ${r.n_items || r.n_deleted ? `<div class="row noprint" style="margin:8px 0;align-items:center"><button id="vdel" class="danger" disabled>선택한 줄 삭제</button><span id="vsel" style="color:#6b7587"></span>${r.n_deleted ? `<span style="color:#c62828">삭제한 줄 ${num(r.n_deleted)}건</span> <button id="vundo">모두 되돌리기</button>` : ""}</div>` : ""}
    ${r.n_items ? `<div class="tw tall"><table class="t"><thead><tr><th style="width:28px"><input type="checkbox" id="vall" style="width:auto" title="전체 선택"></th><th>줄</th><th>바코드</th><th>상품명</th><th class="n">단가</th><th class="n">수량</th><th>확인</th><th></th></tr></thead><tbody>${r.items.map(i => `<tr class="${i.warn.length ? "missrow" : ""}"><td><input type="checkbox" class="vck" data-rn="${i.rn}" style="width:auto"></td><td class="rn">${i.rn}${i.lines > 1 ? ` <small>+${i.lines - 1}</small>` : ""}</td><td>${esc(i.bc)}</td><td>${esc(i.name)}</td><td class="n">${num(i.cost)}</td><td class="n">${num(i.qty)}</td><td style="color:#c62828">${esc(i.warn.join(" / "))}</td><td style="text-align:center"><a data-x="${i.rn}" style="cursor:pointer;color:#c62828" title="이 줄 삭제">✕</a></td></tr>`).join("")}</tbody></table></div>${r.n_items > r.items.length ? `<div class="note">미리보기는 앞의 ${r.items.length}건만 보여줍니다. 내려받는 파일에는 ${num(r.n_items)}건이 모두 들어 있습니다.</div>` : ""}` : ""}
    ${r.n_skipped ? `<details style="margin-top:8px"><summary style="cursor:pointer;color:#c76a00">제외된 줄 보기 (${num(r.n_skipped)}줄)</summary><div class="tw" style="max-height:220px"><table class="t"><thead><tr><th>줄</th><th>바코드</th><th>상품명</th><th>제외 이유</th></tr></thead><tbody>${r.skipped.map(s => `<tr><td class="rn">${s.rn}</td><td>${esc(s.bc)}</td><td>${esc(s.name)}</td><td>${esc(s.why)}</td></tr>`).join("")}</tbody></table></div></details>` : ""}`;
    const body = $("#vbody");
    const sh = body.querySelector("#vsh"); if (sh) sh.onchange = run(async () => { ST.sheet = sh.value; ST.hrow = null; ST.cols = null; ST.excl = []; await load(); });
    body.querySelector("#vh").onchange = run(async () => { ST.hrow = Math.max(0, Number(body.querySelector("#vh").value) || 0); ST.excl = []; await load(); });
    body.querySelectorAll(".vc").forEach(s => s.onchange = run(async () => { ST.cols = Object.assign({}, ST.cols, { [s.dataset.k]: Number(s.value) }); ST.excl = []; await load(); }));
    body.querySelector("#vm").onchange = run(async () => { ST.merge = body.querySelector("#vm").checked; ST.excl = []; await load(); });
    const delRows = rns => { ST.excl = Array.from(new Set(ST.excl.concat(rns))); return load(); };
    const cks = () => Array.from(body.querySelectorAll(".vck"));
    const upd = () => { const n = cks().filter(c => c.checked).length, b = body.querySelector("#vdel"); if (b) { b.disabled = !n; } const sp = body.querySelector("#vsel"); if (sp) sp.textContent = n ? n + "줄 선택됨" : "삭제할 줄을 체크하거나 오른쪽 ✕를 누르세요"; };
    cks().forEach(c => c.onchange = upd); upd();
    const all = body.querySelector("#vall"); if (all) all.onchange = () => { cks().forEach(c => c.checked = all.checked); upd(); };
    body.querySelectorAll("[data-x]").forEach(x => x.onclick = run(async () => { await delRows([Number(x.dataset.x)]); }));
    const vdel = body.querySelector("#vdel"); if (vdel) vdel.onclick = run(async () => { const rs = cks().filter(c => c.checked).map(c => Number(c.dataset.rn)); if (!rs.length) return; if (!await ask(rs.length + "줄을 삭제할까요? (변환 파일에서 빠집니다. 원본 파일은 그대로입니다)", "삭제", true)) return; await delRows(rs); });
    const vundo = body.querySelector("#vundo"); if (vundo) vundo.onclick = run(async () => { ST.excl = []; await load(); });
    body.querySelector("#vnew").onclick = run(async () => { if (!await ask("불러온 업체 파일과 삭제한 내용을 모두 지우고 새로 시작할까요?", "새 작업", true)) return; await api("vendor_reset", {}); VENDOR_LOADED = false; LAST = null; ST = { sheet: null, hrow: null, cols: null, merge: true, excl: [] }; body.innerHTML = ""; });
    [["d1", "sym"], ["d2", "cost"], ["d3", "full"]].forEach(([id, f]) => { const b = body.querySelector("#" + id); if (b) b.onclick = () => download(query(f)); });
  }
  if (VENDOR_LOADED) { try { await load(); } catch (e) { } }
};
let VENDOR_LOADED = false;

let PRICE_LIST = [];
PAGES.price = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));
  const S = await getSettings(); const kind = S.price_kind || "판매가";
  el.innerHTML = `<h2>가격조회 <small style="color:#6b7587;font-weight:400">표시 가격: <b style="color:#1f3864">${esc(kind)}</b> ${ME.role === "admin" ? "(설정에서 바꿈)" : ""}</small></h2>
  <div class="scanbox"><input id="bc" class="bc" placeholder="바코드를 스캔하세요" autocomplete="off"><button id="go" class="pri">조회</button><button id="clr" class="danger">목록 지우기</button></div>
  <div id="out" class="card" style="min-height:150px"><span style="color:#6b7587">바코드를 스캔하면 상품명과 가격이 크게 표시되고, 아래 목록에 쌓입니다.</span></div>
  <div class="tw" style="max-height:calc(100vh - 480px);min-height:140px"><table class="t"><thead><tr><th>번호</th><th>바코드</th><th>상품명</th><th class="n">${esc(kind)}</th><th></th></tr></thead><tbody id="pl"></tbody></table></div>
  <div id="ptot" class="card" style="margin-top:10px;display:flex;gap:30px;align-items:baseline;flex-wrap:wrap;font-size:20px;position:sticky;bottom:0"></div>`;
  const draw = () => {
    const L = PRICE_LIST; let sum = 0, n = 0, miss = 0;
    L.forEach(x => { if (x.found) { n++; sum += Number(x.price) || 0; } else miss++; });
    $("#pl").innerHTML = L.slice().reverse().map((x, ri) => { const i = L.length - 1 - ri; return `<tr class="${x.found ? "" : "missrow"}"><td class="rn" style="cursor:default">${i + 1}</td><td>${esc(x.bc)}</td><td>${x.found ? esc(x.name) : '<span class="st-자료">자료 없음</span>'}</td><td class="n">${x.found ? (x.price === null || x.price === "" ? '<span style="color:#c76a00">가격 없음</span>' : num(x.price)) : ""}</td><td style="text-align:center"><a data-d="${i}" style="cursor:pointer;color:#c62828">✕</a></td></tr>`; }).join("") || '<tr><td colspan="5" style="color:#6b7587;text-align:center;padding:18px">조회한 상품이 없습니다.</td></tr>';
    $("#ptot").innerHTML = `<span>제품수 <b style="font-size:26px;color:#1f3864">${n.toLocaleString()}</b> 개</span><span>가격 합계 <b style="font-size:26px;color:#1f3864">${num(sum)}</b> 원</span>${miss ? `<span style="font-size:15px;color:#c76a00">자료 없음 ${miss}건 (합계에서 제외)</span>` : ""}`;
    $$("#pl [data-d]").forEach(a => a.onclick = () => { PRICE_LIST.splice(+a.dataset.d, 1); draw(); $("#bc").focus(); });
  };
  const q = run(async () => {
    const bc = $("#bc").value.trim(); if (!bc) return; $("#bc").value = "";
    const r = await api("price_lookup", { bc, kind });
    if (r.digit_bad) beep(3);
    PRICE_LIST.push({ bc, found: r.found, name: r.name, price: r.price });
    $("#out").innerHTML = r.found ? `<div class="bigname">${esc(r.name)}</div><div style="color:#6b7587">${esc(bc)} · ${esc(r.src)}${r.dups > 1 ? ` · <b style="color:#c76a00">같은 바코드 ${r.dups}건 중 ${r.dup_val ? "‘" + esc(r.dup_val) + "’ " : ""}기준</b>` : ""}</div><div class="bigprice">${r.price === null || r.price === "" ? '<span style="font-size:32px;color:#c76a00">' + esc(r.kind) + " 없음</span>" : num(r.price) + "<small style='font-size:28px'> 원</small>"}</div>`
      : `<div class="bigname" style="color:#c76a00">자료에 없는 바코드입니다</div><div>${esc(bc)}${r.digit_bad ? ` · <b style="color:#c62828">자리수 ${bc.length} (기준 ${INFO.digits})</b>` : ""}</div>`;
    draw(); $("#bc").focus();
  });
  $("#clr").onclick = run(async () => { if (PRICE_LIST.length && !await ask("조회한 목록을 모두 지울까요?", "지우기", true)) return; PRICE_LIST = []; $("#out").innerHTML = ""; draw(); $("#bc").focus(); });
  $("#bc").onkeydown = e => { if (e.key === "Enter") q(); }; $("#go").onclick = q; draw(); $("#bc").focus();
};

PAGES.edit = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  const F = [["name", "상품명"], ["spec", "규격"], ["cost", "입고단가"], ["cons", "소비자가"], ["price", "판매가"]].concat([1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map(i => ["p" + i, "판매가 " + i]));
  el.innerHTML = `<h2>상품수정 <small style="color:#6b7587;font-weight:400">DB_백업의 상품을 고치거나 새로 등록</small></h2>
  <div class="scanbox"><input id="bc" class="bc" placeholder="바코드를 스캔하세요" autocomplete="off"><button id="go" class="pri">불러오기</button></div><div id="out"></div>`;
  const load = run(async () => {
    const bc = $("#bc").value.trim(); if (!bc) return;
    const r = await api("edit_lookup", { bc }); if (r.digit_bad) beep(3);
    const it = r.item || r.hint || {};
    $("#out").innerHTML = `<div class="card"><div class="note ${r.exists ? "" : "err"}">${r.exists ? "DB_백업에 있는 상품입니다. 고친 뒤 [저장]하세요." : "DB_백업에 없는 바코드입니다. 저장하면 새 상품으로 등록됩니다." + (r.hint ? "\n(DB에 있는 값을 채워 두었습니다)" : "")}${r.digit_bad ? `\n⚠ 자리수 ${bc.length} (기준 ${INFO.digits})` : ""}</div>
      <div class="cols2"><div><label>바코드 (수정 불가)</label><input value="${esc(bc)}" disabled></div>${F.map(([k, t]) => `<div><label>${t}</label><input data-k="${k}" class="${k === "name" || k === "spec" ? "" : "n"}" value="${esc(it[k] ?? "")}"></div>`).join("")}</div>
      ${r.exists ? `<div style="margin-top:8px;color:#6b7587">최초저장일 ${esc(it.first_saved)} · 최종갱신일 ${esc(it.last_updated)}</div>` : ""}
      <div class="row" style="margin-top:12px"><button id="sv" class="pri">저장</button></div></div>`;
    $("#sv").onclick = run(async () => { const d = { bc }; $$("#out [data-k]").forEach(i => d[i.dataset.k] = i.value.trim()); const s = await api("edit_save", d); toast(s.created ? "새 상품으로 등록했습니다." : "저장했습니다."); $("#out").innerHTML = ""; $("#bc").value = ""; $("#bc").focus(); });
    const f = $("#out [data-k='name']"); if (f) f.focus();
  });
  $("#bc").onkeydown = e => { if (e.key === "Enter") load(); }; $("#go").onclick = load; $("#bc").focus();
};

PAGES.works = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  const W = (await api("workers")).workers;
  el.innerHTML = `<h2>보관조회 · 작업목록</h2><div class="row noprint"><div><label>작업자</label><select id="wf"><option value="">(전체)</option>${W.map(w => `<option>${esc(w)}</option>`).join("")}</select></div></div>
  <div class="tw" style="max-height:300px;margin-top:10px"><div id="wl"></div></div><h3 id="vt">작업을 고르면 내용이 아래에 나옵니다</h3><div class="tw"><div id="wv"></div></div>`;
  async function list() {
    const r = await api("work_list", { worker: $("#wf").value });
    $("#wl").innerHTML = `<table class="t"><thead><tr><th>작업 (일자 | 작업명)</th><th class="n">상품 종류</th><th class="n">총 수량</th><th class="n">입고금액</th><th>작업자</th><th>저장시각</th><th></th></tr></thead><tbody>` +
      r.rows.map(w => `<tr><td>${esc(w.wkey)}</td><td class="n">${num(w.kinds)}</td><td class="n">${num(w.total_qty)}</td><td class="n">${num(w.total_amt)}</td><td>${esc(w.worker)}</td><td>${esc(w.saved_at)}</td>
      <td><button data-v="${esc(w.wkey)}">보기</button> <button data-l="${esc(w.wkey)}">스캔입력으로 불러오기</button> <button class="danger" data-d="${esc(w.wkey)}">삭제</button></td></tr>`).join("") + "</tbody></table>" + (r.rows.length ? "" : '<div class="note" style="margin:10px">저장된 작업이 없습니다.</div>');
    $$("#wl [data-v]").forEach(b => b.onclick = run(async () => {
      const v = await api("work_view", { key: b.dataset.v }); $("#vt").textContent = `${v.work.wkey} · ${v.work.worker || "-"} · ${v.rows.length}줄`;
      $("#wv").innerHTML = `<table class="t"><thead><tr><th>번호</th><th>바코드</th><th>상품명</th><th>규격</th><th class="n">수량</th><th class="n">입고단가</th><th class="n">판매가</th><th class="n">입고금액</th></tr></thead><tbody>` +
        v.rows.map((x, i) => `<tr><td class="rn" style="cursor:default">${i + 1}</td><td>${esc(x.bc)}</td><td>${esc(x.name)}</td><td>${esc(x.spec)}</td><td class="n">${num(x.qty)}</td><td class="n">${num(x.cost)}</td><td class="n">${num(x.price)}</td><td class="n">${num(x.amount)}</td></tr>`).join("") + "</tbody></table>";
    }));
    $$("#wl [data-l]").forEach(b => b.onclick = run(async () => {
      let d = { key: b.dataset.l }; let r = await api("work_load", d);
      if (r.need) { if (!await ask(r.message, "불러오기")) return; r = await api("work_load", { key: d.key, replace: true }); }
      toast(`스캔입력으로 ${r.n}줄을 불러왔습니다.`); location.hash = "scan";
    }));
    $$("#wl [data-d]").forEach(b => b.onclick = run(async () => {
      if (!await ask(`'${b.dataset.d}' 작업을 삭제합니다.\n보관함 수량에서도 이 작업의 수량이 빠집니다. 계속할까요?`, "삭제", true)) return;
      await api("work_delete", { key: b.dataset.d }); toast("삭제했습니다."); list(); $("#wv").innerHTML = "";
    }));
  }
  $("#wf").onchange = run(list); await list();
};

PAGES.trace = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  const W = (await api("workers")).workers;
  el.innerHTML = `<h2>작업검색 <small style="color:#6b7587;font-weight:400">작업기록에서 찾기 (최근 1000건)</small></h2><div class="card"><div class="row">
  <div><label>검색어 (바코드·상품명·작업명)</label><input id="kw" style="width:240px"></div><div><label>시작일</label><input id="d1" type="date"></div><div><label>종료일</label><input id="d2" type="date"></div>
  <div><label>작업자</label><select id="wk"><option value="">(전체)</option>${W.map(w => `<option>${esc(w)}</option>`).join("")}</select></div><button id="go" class="pri">검색</button></div></div><div id="rs"></div>`;
  const go_ = run(async () => {
    const r = await api("search_log", { kw: $("#kw").value, d1: $("#d1").value, d2: $("#d2").value, worker: $("#wk").value });
    $("#rs").innerHTML = `<div class="note">검색 결과 ${r.count.toLocaleString()}건 · 수량 합계 ${num(r.qty)}${r.count > r.rows.length ? " (최근 1000건만 표시)" : ""}</div><div class="tw tall"><table class="t"><thead><tr><th>저장일자</th><th>작업명</th><th>바코드</th><th>상품명</th><th>규격</th><th class="n">수량</th><th class="n">입고단가</th><th class="n">판매가</th><th class="n">입고금액</th><th>작업자</th></tr></thead><tbody>` +
      r.rows.map(x => `<tr><td>${esc(x.date)}</td><td>${esc(x.job)}</td><td>${esc(x.bc)}</td><td>${esc(x.name)}</td><td>${esc(x.spec)}</td><td class="n">${num(x.qty)}</td><td class="n">${num(x.cost)}</td><td class="n">${num(x.price)}</td><td class="n">${num(x.amount)}</td><td>${esc(x.worker)}</td></tr>`).join("") + "</tbody></table></div>";
  });
  $("#go").onclick = go_; $("#kw").onkeydown = e => { if (e.key === "Enter") go_(); }; $("#kw").focus();
};

PAGES.find = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  el.innerHTML = `<h2>보관함검색</h2><div class="card"><div class="row"><div><label>바코드나 상품명 일부</label><input id="kw" style="width:300px"></div><button id="go" class="pri">검색</button></div></div><div id="rs"></div>`;
  const go_ = run(async () => {
    const r = await api("search_store", { kw: $("#kw").value });
    $("#rs").innerHTML = `<div class="note">검색 결과 ${r.count.toLocaleString()}건 · 누적수량 합계 ${num(r.qty)}${r.count > r.rows.length ? " (처음 300건만 표시)" : ""}</div><div class="tw tall"><table class="t"><thead><tr><th>바코드</th><th>상품명</th><th>규격</th><th class="n">입고단가</th><th class="n">판매가</th><th class="n">누적수량</th><th class="n">최근수량</th><th>최근일자</th><th>최근작업</th><th class="n">입고횟수</th><th>최초일자</th></tr></thead><tbody>` +
      r.rows.map(x => `<tr><td>${esc(x.bc)}</td><td>${esc(x.name)}</td><td>${esc(x.spec)}</td><td class="n">${num(x.cost)}</td><td class="n">${num(x.price)}</td><td class="n">${num(x.total_qty)}</td><td class="n">${num(x.last_qty)}</td><td>${esc(x.last_date)}</td><td>${esc(x.last_job)}</td><td class="n">${num(x.cnt)}</td><td>${esc(x.first_date)}</td></tr>`).join("") + "</tbody></table></div>";
  });
  $("#go").onclick = go_; $("#kw").onkeydown = e => { if (e.key === "Enter") go_(); }; $("#kw").focus();
};

PAGES.db = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  el.innerHTML = `<h2>DB <small style="color:#6b7587;font-weight:400">상품관리에서 받은 자료 · 칸을 두 번 누르면 고칠 수 있습니다</small></h2>
  <div class="row noprint" style="margin-bottom:8px"><button id="b1" class="pri">엑셀 파일 불러오기</button><button id="b2">붙여넣기 불러오기</button><button id="b3">DB_백업에 저장</button><button id="b4">파일로 내보내기</button>
  <button id="b5">줄 추가</button><button id="b6" class="danger">선택한 줄 삭제</button>${ME.role === "admin" ? '<button id="b7" class="danger">DB 비우기</button>' : ""}</div>
  <div class="note noprint">엑셀(.xlsx)·CSV 파일을 이 화면에 <b>끌어다 놓아도</b> 불러옵니다. 표에서는 엑셀처럼 방향키·Enter·Tab·Delete 로 움직이고, 엑셀에서 복사한 칸을 <b>Ctrl+V</b>로 붙여넣을 수 있습니다. 줄 번호(맨 왼쪽)를 눌러 줄을 선택하세요.</div><div id="dzx" class="dz sm noprint"></div><div id="g"></div>`;
  dropzone($("#dzx"), "db");
  const g = new Grid($("#g"), "db", { numCols: [], searchHint: "DB에서 검색 (바코드·상품명 …)" }); await g.load();
  $("#b1").onclick = run(async () => importFlow(await pickFile(), "db"));
  $("#b2").onclick = run(async () => {
    const r = await dialog({
      title: "붙여넣기 불러오기", wide: true, html: `<div class="note">엑셀에서 <b>제목줄을 포함해서</b> 복사한 뒤 아래 칸에 붙여넣으세요. (Ctrl+V)</div><textarea id="pt" style="width:100%;height:240px" placeholder="바코드&#9;상품명&#9;규격&#9;입고단가 …"></textarea>
      <div class="row" style="margin-top:8px"><div><label>방식</label><select id="pm"><option value="add">기존 자료에 추가</option><option value="replace">모두 지우고 새로</option></select></div></div>`,
      buttons: [{ t: "취소", v: null }, { t: "불러오기", v: b => ({ text: $("#pt", b).value, mode: $("#pm", b).value }), cls: "pri" }]
    });
    if (!r) return; const done = busy("불러오는 중…"); let j; try { j = await api("db_paste", r); } finally { done(); }
    toast(`DB에 ${j.added.toLocaleString()}줄을 불러왔습니다.` + (j.new_cols.length ? "\n새로 추가된 열: " + j.new_cols.join(", ") : "")); g.load();
  });
  $("#b3").onclick = run(async () => { if (!await ask("DB의 상품(바코드·상품명·규격·입고단가·판매가·소비자가·판매가1~10)을 DB_백업에 저장합니다.\n같은 바코드는 갱신하고 새 바코드는 추가합니다.", "저장")) return; const done = busy("DB_백업에 저장하는 중…"); let r; try { r = await api("db_to_master"); } finally { done(); } toast(`DB_백업에 저장했습니다. (새 ${r.new.toLocaleString()} · 갱신 ${r.updated.toLocaleString()} · 전체 ${r.total.toLocaleString()})`); });
  $("#b4").onclick = () => download("/download/db");
  $("#b5").onclick = run(async () => { await api("grid_add", { table: "db" }); g.page = Math.max(1, Math.ceil((g.data.total + 1) / g.size)); await g.load(); toast("맨 아래에 빈 줄을 추가했습니다. 바코드부터 입력하세요."); });
  $("#b6").onclick = run(async () => { const ids = g.selectedIds(); if (!ids.length) return info("줄 번호(맨 왼쪽)를 눌러 지울 줄을 먼저 선택하세요."); if (!await ask(`선택한 ${ids.length}줄을 삭제할까요?`, "삭제", true)) return; await api("grid_delete", { table: "db", ids }); g.load(); });
  if ($("#b7")) $("#b7").onclick = run(async () => { if (!await ask("DB의 모든 자료를 지웁니다. 계속할까요?", "모두 지우기", true)) return; await api("db_clear"); g.load(); toast("DB를 비웠습니다."); });
};

PAGES.master = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  el.innerHTML = `<h2>DB_백업 <small style="color:#6b7587;font-weight:400">누적 상품 자료 · 바코드 1개당 1줄</small></h2>
  <div class="row noprint" style="margin-bottom:8px"><button id="b1" class="pri">파일 불러오기</button><button id="b4">파일로 저장</button><button id="b5">줄 추가</button><button id="b6" class="danger">선택한 줄 삭제</button><button id="b8">바코드순 정렬</button>${ME.role === "admin" ? '<button id="b7" class="danger">DB_백업 비우기</button>' : ""}</div>
  <div class="note noprint">상품수정·DB의 [DB_백업에 저장]·모바일 앱의 수정 파일이 여기에 쌓입니다. 최초저장일/최종갱신일은 자동입니다. 엑셀·CSV 파일을 끌어다 놓아도 불러옵니다.</div><div id="dzx" class="dz sm noprint"></div><div id="g"></div>`;
  dropzone($("#dzx"), "master");
  const g = new Grid($("#g"), "master", { readonlyCols: [5, 6], numCols: [3, 4, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17], searchHint: "DB_백업에서 검색 (바코드·상품명)" }); await g.load();
  $("#b1").onclick = run(async () => importFlow(await pickFile(), "master"));
  $("#b4").onclick = () => download("/download/master");
  $("#b5").onclick = run(async () => { await api("grid_add", { table: "master" }); g.page = Math.max(1, Math.ceil((g.data.total + 1) / g.size)); await g.load(); toast("맨 아래에 빈 줄을 추가했습니다. 바코드 칸부터 고쳐 쓰세요."); });
  $("#b6").onclick = run(async () => { const ids = g.selectedIds(); if (!ids.length) return info("줄 번호(맨 왼쪽)를 눌러 지울 줄을 먼저 선택하세요."); if (!await ask(`선택한 ${ids.length}줄을 삭제할까요?`, "삭제", true)) return; await api("grid_delete", { table: "master", ids }); g.load(); });
  $("#b8").onclick = run(async () => { if (!await ask("바코드 순서로 다시 정렬합니다.", "정렬")) return; await api("master_sort", { key: "bc" }); g.load(); toast("정렬했습니다."); });
  if ($("#b7")) $("#b7").onclick = run(async () => { if (!await ask("DB_백업의 모든 자료를 지웁니다. 계속할까요?", "모두 지우기", true)) return; await api("master_clear"); g.load(); toast("DB_백업을 비웠습니다."); });
};

function simpleGrid(title, table, desc, opts) {
  return async function (el) {
    const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));
    const admin = ME.role === "admin";
    el.innerHTML = `<h2>${title} <small style="color:#6b7587;font-weight:400">${desc}</small></h2>${opts && opts.note ? `<div class="note noprint">${opts.note}</div>` : ""}<div id="g"></div>`;
    const g = new Grid($("#g"), table, Object.assign({ editable: admin && !(opts && opts.ro) }, opts || {})); await g.load();
  };
}
PAGES.store = simpleGrid("보관함", "store", "바코드별 누적 입고 내용 (관리자만 고칠 수 있음)", { numCols: [3, 4, 5, 6, 9], note: "스캔입력의 [보관함에 저장]으로 쌓입니다." });
PAGES.log = simpleGrid("작업기록", "log", "저장한 작업의 모든 줄 (관리자만 고칠 수 있음)", { numCols: [6, 7, 8, 9] });

PAGES.mobile = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  el.innerHTML = `<h2>모바일 파일</h2>
  <div class="card"><h3 style="margin-top:0">① 폰 앱용 파일 만들기 (모바일 생성)</h3><div class="note">DB(상품 자료)와 DB_백업을 담은 엑셀 파일을 만듭니다. 이 파일을 폰으로 옮겨 스캐너 앱의 [설정 → 모바일 파일 불러오기]에서 읽으세요.</div>
  <label><input type="checkbox" id="im" checked> DB_백업도 함께 담기</label><div class="row" style="margin-top:10px"><button id="mk" class="pri">모바일용 파일 만들기</button></div></div>
  <div class="card"><h3 style="margin-top:0">② 폰에서 스캔한 파일 가져오기 (모바일 다운로드)</h3><div class="note">스캐너 앱의 [내보내기]로 저장한 엑셀(파일 이름 '작업명_날짜_횟수'의 작업명이 스캔입력 작업명으로 자동 입력됩니다)(또는 심포니업로드 파일, 폰 엑셀 작업 파일)을 스캔입력으로 가져옵니다. 파일을 이 화면 어디든 <b>끌어다 놓아도</b> 됩니다.</div><div id="dz"></div></div>`;
  dropzone($("#dz"), "scan");
  $("#mk").onclick = () => download("/download/mobile?master=" + ($("#im").checked ? 1 : 0));
  if (ME.role === "admin") {
    const a = await api("auto_get");
    const card = document.createElement("div");
    card.className = "card";
    card.innerHTML = `<h3 style="margin-top:0">③ 모바일 파일 자동 저장 (예약)</h3><div class="note">정한 시간이 되면 모바일용 파일을 정한 폴더에 <b>'이름_날짜.xlsx'</b> 로 자동 저장합니다. 클라우드 동기화 폴더(구글 드라이브·원드라이브 등)를 고르면 폰에서 바로 받을 수 있습니다.<br><b>이 프로그램이 켜져 있어야 동작합니다.</b> 예약 시간에 꺼져 있었다면 다음에 켰을 때(그 시간 이후) 한 번 저장합니다. 체크를 끄면 해제됩니다.</div>
      <label style="display:flex;gap:6px;align-items:center;margin:8px 0"><input type="checkbox" id="a_on" style="width:auto" ${a.auto_on === "1" ? "checked" : ""}> <b>자동 저장 사용</b></label>
      <div class="row"><div><label>저장 시간 (24시간)</label><input type="time" id="a_time" value="${esc(a.auto_time)}"></div>
      <div><label>파일 이름 앞부분</label><input id="a_pre" value="${esc(a.auto_prefix)}"></div>
      <div><label>보관 개수 (0=안 지움)</label><input id="a_keep" type="number" min="0" style="width:90px" value="${esc(a.auto_keep)}"></div></div>
      <label style="margin-top:8px">저장 폴더</label><div class="row"><input id="a_dir" style="flex:1;min-width:240px" value="${esc(a.auto_dir)}" placeholder="폴더를 고르거나 경로를 입력"><button id="a_pick">폴더 선택</button></div>
      <label style="display:flex;gap:6px;align-items:center;margin:8px 0"><input type="checkbox" id="a_master" style="width:auto" ${a.auto_master === "1" ? "checked" : ""}> DB_백업도 함께 담기</label>
      <div class="row"><button id="a_sv" class="pri">설정 저장</button><button id="a_now">지금 한 번 저장해보기</button></div>
      <div id="a_msg" class="note" style="margin-top:8px">${esc(a.auto_msg || "아직 실행한 기록이 없습니다.")}</div>`;
    el.appendChild(card);
    const q = s => card.querySelector(s);
    const body = () => ({ auto_on: q("#a_on").checked ? "1" : "0", auto_time: q("#a_time").value, auto_prefix: q("#a_pre").value, auto_keep: q("#a_keep").value, auto_dir: q("#a_dir").value, auto_master: q("#a_master").checked ? "1" : "0" });
    q("#a_pick").onclick = async () => { const p = await pickDataDir(q("#a_dir").value, true); if (p) q("#a_dir").value = p; };
    q("#a_sv").onclick = async () => { try { await api("auto_save", body()); toast(q("#a_on").checked ? "저장했습니다. 자동 저장이 켜져 있습니다." : "저장했습니다. 자동 저장은 해제 상태입니다."); } catch (e) { } };
    q("#a_now").onclick = async () => { try { await api("auto_save", Object.assign(body(), { auto_on: q("#a_on").checked ? "1" : "0" })); const r = await api("auto_run"); q("#a_msg").textContent = r.msg; toast(r.ok ? "저장했습니다." : "실패했습니다."); } catch (e) { } };
  }
};

PAGES.users = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  const r = await api("users");
  el.innerHTML = `<h2>직원 · 계정 <small style="color:#6b7587;font-weight:400">관리자만 사용</small></h2><div class="note">여기서 만든 계정으로 로그인합니다. 계정의 이름·소속·직위가 '작업자' 목록에 나오고, 본인이 저장한 작업은 본인(또는 관리자)만 삭제할 수 있습니다. 새로 만들거나 비밀번호를 정해 주면 그 사람은 처음 로그인할 때 비밀번호를 새로 정합니다.</div>
  <div class="row noprint" style="margin-bottom:8px"><button id="nw" class="pri">＋ 계정 추가</button></div>
  <div class="tw"><table class="t"><thead><tr><th>아이디</th><th>이름</th><th>소속</th><th>직위</th><th>권한</th><th></th></tr></thead><tbody>${r.users.map(u => `<tr><td>${esc(u.username)}</td><td>${esc(u.name)}</td><td>${esc(u.team)}</td><td>${esc(u.pos)}</td><td>${u.role === "admin" ? '<span class="badge" style="background:#ffe9a8">관리자</span>' : "작업자"}</td><td><button data-e="${u.id}">수정</button> ${u.id === ME.id ? "" : `<button class="danger" data-d="${u.id}">삭제</button>`}</td></tr>`).join("")}</tbody></table></div>`;
  const form = async u => {
    u = u || { role: "user" };
    const d = await dialog({
      title: u.id ? "계정 수정" : "계정 추가", html: `<div class="cols2" style="grid-template-columns:1fr 1fr"><div><label>아이디 (영문·숫자)</label><input id="f1" value="${esc(u.username || "")}"></div><div><label>이름</label><input id="f2" value="${esc(u.name || "")}"></div>
      <div><label>소속</label><input id="f3" value="${esc(u.team || "")}"></div><div><label>직위</label><input id="f4" value="${esc(u.pos || "")}"></div>
      <div><label>권한</label><select id="f5"><option value="user" ${u.role !== "admin" ? "selected" : ""}>작업자</option><option value="admin" ${u.role === "admin" ? "selected" : ""}>관리자</option></select></div>
      <div><label>${u.id ? "새 비밀번호 (바꿀 때만)" : "비밀번호 (4자 이상)"}</label><input id="f6" type="password"></div></div>`,
      buttons: [{ t: "취소", v: null }, { t: "저장", v: b => ({ id: u.id, username: $("#f1", b).value, name: $("#f2", b).value, team: $("#f3", b).value, pos: $("#f4", b).value, role: $("#f5", b).value, password: $("#f6", b).value }), cls: "pri" }]
    });
    if (!d) return; await api("user_save", d); toast("저장했습니다."); go("users");
  };
  $("#nw").onclick = run(() => form());
  $$("[data-e]").forEach(b => b.onclick = run(() => form(r.users.find(u => u.id === +b.dataset.e))));
  $$("[data-d]").forEach(b => b.onclick = run(async () => { if (!await ask("이 계정을 삭제할까요?", "삭제", true)) return; await api("user_delete", { id: +b.dataset.d }); go("users"); }));
};

PAGES.settings = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  const S = await getSettings(), cols = S.db_cols;
  const sel = (id, v) => `<select id="${id}">${(cols.includes(v) || !v ? cols : [v].concat(cols)).map(c => `<option ${c === v ? "selected" : ""}>${esc(c)}</option>`).join("")}</select>`;
  el.innerHTML = `<h2>설정 <small style="color:#6b7587;font-weight:400">관리자만 사용</small></h2>
  <div class="card"><h3 style="margin-top:0">프로그램</h3><div class="cols2"><div><label>프로그램 이름 (화면 맨 위에 표시)</label><input id="s_title" value="${esc(S.app_title)}"></div>
  <div><label>바코드 기준 자리수 (0 = 검사 안 함)</label><input id="s_digits" value="${esc(S.digits)}"></div><div><label>기본 수량 (수량을 안 적고 스캔할 때)</label><input id="s_defqty" value="${esc(S.defqty)}"></div>
  <div><label>자리수가 틀리면 소리로 알림</label><select id="s_sound"><option value="1" ${S.sound === "1" ? "selected" : ""}>사용</option><option value="0" ${S.sound !== "1" ? "selected" : ""}>안 함</option></select></div>
  <div><label>보관함 수량 반영 방식</label><select id="s_store"><option ${S.store_mode === "누적" ? "selected" : ""}>누적</option><option ${S.store_mode === "덮어쓰기" ? "selected" : ""}>덮어쓰기</option></select></div>
  <div><label>가격조회에 표시할 가격 (판매가 등)</label><select id="s_pk">${["판매가", "입고단가", "소비자가"].concat([1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map(i => "판매가 " + i)).map(k => `<option ${k === S.price_kind ? "selected" : ""}>${k}</option>`).join("")}</select></div>
  <div><label>조회 자료 기본값</label><select id="s_lm">${INFO.modes.map(m => `<option ${m === S.lookup_mode ? "selected" : ""}>${esc(m)}</option>`).join("")}</select></div></div></div>
  <div class="card"><h3 style="margin-top:0">DB 열 지정 <small style="color:#6b7587;font-weight:400">(DB에 불러온 제목 중에서 고릅니다)</small></h3>${cols.length ? `<div class="cols2"><div><label>바코드</label>${sel("m_bc", S.map_bc)}</div><div><label>상품명</label>${sel("m_name", S.map_name)}</div><div><label>규격</label>${sel("m_spec", S.map_spec)}</div><div><label>입고단가</label>${sel("m_cost", S.map_cost)}</div><div><label>판매가</label>${sel("m_price", S.map_price)}</div><div><label>입고수량</label>${sel("m_qty", S.map_qty)}</div></div>` : '<div class="note">DB에 자료를 불러오면 열을 고를 수 있습니다. (제목이 바코드·상품명·규격·입고단가·판매가·입고수량이면 자동으로 맞습니다)</div>'}</div>
  <div class="card"><h3 style="margin-top:0">중복 바코드 우선순위 <small style="color:#6b7587;font-weight:400">(DB에 같은 바코드가 낱개·묶음처럼 여러 줄일 때 어느 줄을 쓸지)</small></h3>
    ${cols.length ? `<div class="cols2"><div><label>기준 열 (예: 단위, 규격)</label><select id="d_col"><option value="">(사용 안 함)</option>${cols.map(c => `<option ${c === S.dup_col ? "selected" : ""}>${esc(c)}</option>`).join("")}</select></div>
    <div style="grid-column:span 2"><label>우선순위 (먼저 쓸 값부터 쉼표로) 예: 낱개, 묶음, 박스</label><input id="d_order" value="${esc(S.dup_order)}" placeholder="낱개, 묶음, 박스"></div>
    <div><label>목록에 없거나 같은 순위일 때</label><select id="d_tie"><option ${S.dup_tie !== "마지막 행" ? "selected" : ""}>첫 행</option><option ${S.dup_tie === "마지막 행" ? "selected" : ""}>마지막 행</option></select></div></div>` : '<div class="note">DB를 먼저 불러오면 기준 열을 고를 수 있습니다.</div>'}
    <div class="row" style="margin-top:8px"><span id="d_stat" style="color:#6b7587"></span><button id="d_view">중복 바코드 보기</button></div>
    <div class="note" style="margin-top:8px">적용 위치: 스캔 조회·집계결과·가격조회·상품수정, [DB_백업에 저장], 폰용 모바일 파일(중복은 선택된 줄 1개만 담아 폰 앱도 같은 결과로 조회됩니다). DB 표의 원본 줄은 그대로 남습니다.</div></div>
  <div class="card"><h3 style="margin-top:0">자료 저장 폴더 <small style="color:#6b7587;font-weight:400">(DB·계정·보관함 등 모든 자료가 저장되는 곳)</small></h3>
    <div class="row"><div style="flex:1;min-width:260px"><label>현재 폴더</label><input id="dd_now" readonly></div><div><label>&nbsp;</label><button id="dd_btn">폴더 바꾸기 / 새로 만들기…</button></div></div>
    <div id="dd_note" class="note" style="margin-top:10px"></div></div>
  <div class="card"><h3 style="margin-top:0">내부망 접속 <small style="color:#6b7587;font-weight:400">(같은 네트워크의 폰·다른 PC 에서 브라우저로 접속)</small></h3>
    <div class="row" style="align-items:center"><label style="display:flex;gap:8px;align-items:center;color:#1b2333;font-size:15px"><input type="checkbox" id="lan_on" style="width:auto"> 내부망 접속 허용</label><span id="lan_st" style="color:#6b7587"></span></div>
    <div id="lan_note" class="note" style="margin-top:10px"></div></div>
  <button id="sv" class="pri">저장</button>`;
  const lanDraw = async () => { const n = await api("net_info"); $("#lan_on").checked = n.lan; $("#lan_st").textContent = n.lan ? "켜짐" : "꺼짐 (이 PC 에서만 접속)"; $("#lan_note").innerHTML = n.lan ? "폰·다른 PC 브라우저에서 아래 주소로 접속하세요 (같은 아이디로 로그인).<br><b>" + (n.ips.length ? n.ips.map(i => `http://${i}:${n.port}/`).map(esc).join("<br>") : "주소를 찾지 못했습니다") + "</b><br>접속이 안 되면 Windows 방화벽에서 이 프로그램(Python/StockManager)을 '개인 네트워크'에 허용하세요. 처음 켤 때 방화벽 창이 뜨면 [허용]을 누르세요." : "켜면 같은 공유기/네트워크의 기기가 이 PC 의 주소로 접속할 수 있습니다. 외부 인터넷에는 공개하지 마세요 (VPN 사용 권장). 설정은 저장되어 다음 실행에도 유지됩니다."; };
  lanDraw();
  $("#lan_on").onchange = run(async () => { const on = $("#lan_on").checked; if (!await ask(on ? "내부망 접속을 켭니다. 잠시 서버가 다시 열립니다." : "내부망 접속을 끕니다. 폰 등 다른 기기의 접속이 끊깁니다.", on ? "켜기" : "끄기")) { $("#lan_on").checked = !on; return; } await api("lan_set", { on }); toast("적용 중…"); await new Promise(r => setTimeout(r, 1800)); await lanDraw(); });
  api("datadir_info").then(di => { $("#dd_now").value = di.path; $("#dd_note").textContent = "기본 폴더: " + di.default + "\n폴더를 바꾸면 지금 자료를 새 폴더로 복사해서 옮길 수 있습니다. 이미 자료(stock.db)가 있는 폴더를 고르면 그 자료를 그대로 사용합니다.\n네트워크 폴더는 \\\\서버\\공유폴더 형식으로 직접 입력할 수 있습니다. 네트워크 폴더의 자료는 한 번에 프로그램 1대(서버 PC)만 열어서 쓰세요. 다른 PC·폰은 그 프로그램에 브라우저로 접속합니다." + (di.network ? "\n※ 지금 폴더는 네트워크 위치입니다 (안전 저장 방식 사용 중)." : ""); });
  $("#dd_btn").onclick = run(() => pickDataDir($("#dd_now").value));
  const dupStat = async () => { const di = await api("dup_info"); $("#d_stat").textContent = di.groups ? `현재 DB에 중복 바코드 ${di.groups.toLocaleString()}개 (여분 ${di.extra.toLocaleString()}줄)` : "현재 DB에 중복 바코드가 없습니다."; return di; };
  dupStat();
  $("#d_view").onclick = run(async () => {
    const di = await dupStat();
    if (!di.groups) { toast("중복 바코드가 없습니다."); return; }
    const hd = di.col || "단위";
    const rows = di.examples.map(g => g.items.map((x, k) => `<tr class="${x.used ? "" : "missrow"}">${k === 0 ? `<td rowspan="${g.items.length}" style="vertical-align:top">${esc(g.bc)}</td>` : ""}<td>${esc(x.unit)}</td><td>${esc(x.name)}</td><td>${esc(x.spec)}</td><td class="n">${num(x.price)}</td><td class="n">${num(x.qty)}</td><td>${x.used ? "<b style='color:#1b8a4b'>✔ 사용</b>" : "—"}</td></tr>`).join("")).join("");
    await dialog({ title: `중복 바코드 (${di.groups.toLocaleString()}개 중 ${di.examples.length}개 표시)`, wide: true, html: `<div class="tw" style="max-height:60vh"><table class="t"><thead><tr><th>바코드</th><th>${esc(hd)}</th><th>상품명</th><th>규격</th><th>판매가</th><th>입고수량</th><th>조회에 사용</th></tr></thead><tbody>${rows}</tbody></table></div>` });
  });
  $("#sv").onclick = run(async () => {
    const d = { app_title: $("#s_title").value, digits: $("#s_digits").value, defqty: $("#s_defqty").value, sound: $("#s_sound").value, store_mode: $("#s_store").value, price_kind: $("#s_pk").value, lookup_mode: $("#s_lm").value };
    if (cols.length) Object.assign(d, { dup_col: $("#d_col").value, dup_order: $("#d_order").value, dup_tie: $("#d_tie").value });
    if (cols.length) Object.assign(d, { map_bc: $("#m_bc").value, map_name: $("#m_name").value, map_spec: $("#m_spec").value, map_cost: $("#m_cost").value, map_price: $("#m_price").value, map_qty: $("#m_qty").value });
    await api("settings_save", d); INFO = await api("info"); document.getElementById("appTitle").textContent = INFO.title; document.title = INFO.title; toast("저장했습니다.");
  });
};

async function pickDataDir(cur, auto) {
  let st = await api("fs_list", { path: cur });
  const box = document.createElement("div");
  const draw = () => {
    box.innerHTML = `<div class="note">원하는 위치로 들어가서 <b>새 폴더 만들기</b>로 이름을 정하거나, 있는 폴더를 골라 <b>이 폴더 사용</b>을 누르세요.</div>
      <label>선택한 위치</label><input id="fp" style="width:100%;margin-bottom:6px" value="${esc(st.path)}">
      <div class="row" style="margin-bottom:6px"><button id="fup" ${st.parent ? "" : "disabled"}>⬆ 상위 폴더</button><button id="fgo">이동</button>${st.home ? '<button id="fhome">내 폴더</button>' : ""}${st.drives.map(dv => `<button data-dr="${esc(dv)}">${esc(dv)}</button>`).join("")}</div>
      <div style="border:1px solid var(--line);border-radius:8px;max-height:230px;overflow:auto;background:#fff">${st.dirs.length ? st.dirs.map(n => `<div class="fdir" data-n="${esc(n)}" style="padding:6px 10px;cursor:pointer;border-bottom:1px solid #eef1f7">📁 ${esc(n)}</div>`).join("") : '<div style="padding:10px;color:#6b7587">하위 폴더가 없습니다.</div>'}</div>
      <div class="row" style="margin-top:10px"><div style="flex:1"><label>새 폴더 이름 (선택한 위치 안에 만듭니다)</label><input id="fnew" style="width:100%" placeholder="예: 재고관리자료"></div><div><label>&nbsp;</label><button id="fmk">새 폴더 만들기</button></div></div>
      <div id="fnote" class="note" style="margin-top:10px">${st.network ? '<div style="color:#c76a00;margin-bottom:6px">네트워크 위치입니다. 이 자료는 한 번에 프로그램 1대만 열어서 쓰세요.</div>' : ""}${auto ? "" : st.has_db ? "이 폴더에는 이미 자료(stock.db)가 있습니다. 선택하면 그 자료를 사용합니다." : '<label style="color:#1b2333;display:flex;gap:6px;align-items:center"><input type="checkbox" id="fcopy" checked style="width:auto"> 지금 자료를 이 폴더로 복사해서 옮기기</label>'}</div>`;
    const go = async p => { st = await api("fs_list", { path: p }); draw(); };
    box.querySelectorAll(".fdir").forEach(e => { e.onclick = () => go(st.path.replace(/[\\/]$/, "") + (st.path.includes("\\") ? "\\" : "/") + e.dataset.n); });
    box.querySelector("#fup").onclick = () => go(st.parent);
    box.querySelector("#fgo").onclick = () => go(box.querySelector("#fp").value);
    const hm = box.querySelector("#fhome"); if (hm) hm.onclick = () => go(st.home);
    box.querySelectorAll("[data-dr]").forEach(b => b.onclick = () => go(b.dataset.dr));
    box.querySelector("#fp").onkeydown = e => { if (e.key === "Enter") { e.stopPropagation(); go(e.target.value); } };
    box.querySelector("#fnew").onkeydown = e => { if (e.key === "Enter") { e.stopPropagation(); box.querySelector("#fmk").click(); } };
    box.querySelector("#fmk").onclick = async () => {
      try { const m = await api("fs_mkdir", { parent: st.path, name: box.querySelector("#fnew").value }); await go(m.path); toast("폴더를 만들었습니다."); } catch (e) { }
    };
  };
  draw();
  const r = await dialog({ title: auto ? "자동 저장 폴더 선택" : "자료 저장 폴더 선택", wide: true, mount: b => { b.querySelector(".bd").appendChild(box); }, html: "",
    buttons: [{ t: "취소", v: null }, { t: "이 폴더 사용", v: () => ({ path: st.path, copy: box.querySelector("#fcopy") ? box.querySelector("#fcopy").checked : false }), cls: "pri" }] });
  if (!r) return;
  if (auto) return r.path;
  if (!await ask(`자료 저장 폴더를 아래로 바꿉니다.\n${r.path}\n\n바꾼 뒤 모두 다시 로그인해야 합니다.`, "바꾸기")) return;
  const res = await api("datadir_set", r);
  await info(res.result === "existing" ? "그 폴더의 기존 자료를 사용합니다. 다시 로그인하세요." : res.result === "copied" ? "자료를 새 폴더로 복사했습니다. 다시 로그인하세요." : "새 폴더로 바꿨습니다 (비어 있는 새 자료). 다시 로그인하세요.");
  location.hash = ""; location.reload();
}

PAGES.data = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  const c = await api("counts");
  el.innerHTML = `<h2>데이터 관리 <small style="color:#6b7587;font-weight:400">관리자만 사용</small></h2>
  <div class="stats"><div class="stat"><b>${c.db_rows.toLocaleString()}</b><span>DB</span></div><div class="stat"><b>${c.master.toLocaleString()}</b><span>DB_백업</span></div><div class="stat"><b>${c.store.toLocaleString()}</b><span>보관함</span></div><div class="stat"><b>${c.worklog.toLocaleString()}</b><span>작업기록</span></div><div class="stat"><b>${c.worklist.toLocaleString()}</b><span>작업목록</span></div></div>
  <div class="card"><h3 style="margin-top:0">백업</h3><div class="row"><button id="e1" class="pri">전체 자료를 엑셀로 백업</button><button id="e2">프로그램 자료 파일(.db) 받기</button></div><div class="note" style="margin-top:8px">엑셀 백업에는 DB·보관함·작업기록·작업목록·DB_백업 시트가 들어 있습니다. .db 파일은 완전한 사본(계정 포함)입니다.</div></div>
  <div class="card"><h3 style="margin-top:0">복원 (엑셀 백업 파일)</h3><div id="dz"></div></div>
  <div class="card"><h3 style="margin-top:0">전체 초기화</h3><div class="note err">보관함·작업기록·작업목록·스캔입력을 모두 지웁니다. 계정과 설정은 그대로 둡니다.</div>
  <label><input type="checkbox" id="rdb"> DB와 DB_백업도 함께 지우기</label><div class="row" style="margin-top:10px"><button id="rs" class="danger">초기화</button></div></div>`;
  $("#e1").onclick = () => download("/download/data"); $("#e2").onclick = () => download("/download/dbfile");
  dropzone($("#dz"), "data", "📂 백업 엑셀 파일을 끌어다 놓거나 클릭");
  $("#rs").onclick = run(async () => {
    const t = await dialog({ title: "전체 초기화", html: `<div class="msg">되돌릴 수 없습니다. 계속하려면 아래 칸에 <b>초기화</b> 라고 입력하세요.</div><input id="cf" style="width:100%">`, buttons: [{ t: "취소", v: null }, { t: "초기화", v: b => $("#cf", b).value, cls: "danger" }] });
    if (t !== "초기화") { if (t !== null) toast("'초기화'를 정확히 입력해야 합니다.", true); return; }
    await api("reset_all", { db: $("#rdb").checked }); toast("초기화했습니다."); go("data");
  });
};

PAGES.help = async function (el) {
  const $ = (s, e = el) => e.querySelector(s), $$ = (s, e = el) => Array.from(e.querySelectorAll(s));

  el.innerHTML = `<div class="help"><h2>사용 안내</h2>
  <h3>하루 작업 순서</h3><ol><li><b>모바일 파일</b> 메뉴에서 폰용 파일을 만들어 폰 앱에 넣고, 현장에서 스캔합니다.</li><li>스캔한 파일을 PC로 옮겨 <b>끌어다 놓기</b>(또는 모바일 파일 → 가져오기)로 스캔입력에 넣습니다. PC에서 직접 스캔해도 됩니다.</li>
  <li><b>스캔입력</b>에서 작업명·일자·작업자를 확인하고, <b>집계결과</b>에서 상품별 합계를 봅니다.</li><li>업체에서 받은 엑셀로 입고할 때는 <b>업체파일 변환</b>에서 파일을 올려 바코드·상품명·단가·수량만 뽑아 심포니 업로드 파일로 바꿉니다.</li><li><b>심포니업로드</b>에서 업로드용 엑셀을 저장해 심포니에 올립니다.</li><li><b>보관함에 저장</b>을 눌러 작업을 보관합니다. (같은 날짜·작업명은 바꿔서 저장할지 묻습니다)</li></ol>
  <h3>표(DB · DB_백업 · 보관함 · 작업기록) 사용법</h3><ul><li>칸을 클릭해 선택하고 <b>두 번 클릭 / Enter / F2</b>로 고칩니다. 그냥 글자를 치면 바로 입력됩니다.</li><li>방향키·Tab으로 움직이고, <b>Shift+방향키</b>로 범위 선택 후 <b>Ctrl+C</b> 복사, 엑셀에서 복사한 내용은 <b>Ctrl+V</b>로 붙여넣습니다.</li><li>맨 왼쪽 줄 번호를 누르면 줄이 선택됩니다(Shift로 범위). [선택한 줄 삭제]로 지웁니다.</li><li>검색 칸에서 바코드·상품명을 찾습니다.</li></ul>
  <h3>소리 알림</h3><ul><li>스캔·가격조회·상품수정에서 바코드 자리수가 기준(설정)과 다르면 삐-삐-삐 소리가 납니다. 소리가 안 나면 PC 음량과 브라우저 소리 설정을 확인하세요.</li></ul>
  <h3>계정</h3><ul><li>관리자는 <b>직원·계정</b>에서 계정을 만들고, <b>설정</b>에서 프로그램 이름·자리수·DB 열을 정합니다. 오른쪽 위 <b>로그아웃</b>으로 나갑니다.</li></ul>
  <p style="text-align:center;margin-top:40px;color:#6b7587">Product by z2roN</p></div>`;
};

boot();
