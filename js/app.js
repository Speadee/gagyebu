import { store, isDemo, newId } from "./store.js";
import { demoSeed } from "./demo.js";
import * as C from "./calc.js";
import { readWorkbook } from "./xlsx.js";
import { parseLedger, resolve, buildImport } from "./importer.js";

// ───────────────────────── 상태 ─────────────────────────
let S = null;            // { master, months }
let user = null;
let loadError = null;
let redrawing = false;
const ui = { view: "dashboard", ym: C.todayStr().slice(0, 7), ledgerTab: "all", openSets: new Set(["members"]), selMethods: new Set() };
const VIEWS = [
  ["dashboard", "대시보드"], ["ledger", "월별 내역"], ["budget", "예산"],
  ["assets", "계좌·적금"], ["cards", "카드·연말정산"], ["yearly", "연간 리포트"], ["settings", "설정"],
];
const SECTIONS = { saving: "저축성지출", fixed: "고정지출", variable: "변동지출" };
const MTYPES = { credit: "신용카드", debit: "체크카드", cash: "현금영수증", transfer: "계좌이체", point: "포인트", other: "기타" };
const KINDS = ["입출금", "투자", "적금", "기타 자산"];
const OWNER_PALETTE = {
  mint: ["민트", "#DDF3E6", "#2F8257"], pink: ["핑크", "#FCE1EA", "#B4506F"], sky: ["하늘", "#DDEEFC", "#3F78AE"],
  lav: ["라벤더", "#E6DDF7", "#6B53A8"], peach: ["살구", "#FFE9D6", "#B0652A"], lemon: ["레몬", "#FFF3C4", "#8A6D0B"],
  coral: ["코랄", "#FFDCD6", "#B5483A"], sage: ["세이지", "#E4EDDC", "#4E6B3A"], lilac: ["라일락", "#F1DDF5", "#8A4C9B"], gray: ["그레이", "#ECEAF1", "#5E5C70"],
};
const NAV_ICONS = {dashboard: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3.5 10.5 12 3.5l8.5 7V20a1 1 0 0 1-1 1H15v-6H9v6H4.5a1 1 0 0 1-1-1z"/></svg>`, ledger: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="4.5" y="3" width="15" height="18" rx="2.5"/><path d="M8.5 8h7M8.5 12h7M8.5 16h4"/></svg>`, budget: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M11 3.6A8.5 8.5 0 1 0 20.4 13H11z"/><path d="M14 3.3a8.5 8.5 0 0 1 6.7 6.7H14z"/></svg>`, assets: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 9.5 12 4l9 5.5M5.5 10.5v7M10 10.5v7M14 10.5v7M18.5 10.5v7M3 20.5h18"/></svg>`, cards: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2.5" y="5.5" width="19" height="13" rx="2.5"/><path d="M2.5 10h19M6.5 15h4"/></svg>`, yearly: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 20v-8M10 20V5M15 20v-6M20 20V9"/></svg>`, settings: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 7h9M17 7h3M4 17h3M11 17h9"/><circle cx="15" cy="7" r="2.2"/><circle cx="9" cy="17" r="2.2"/></svg>`};
const NAV_SHORT = { dashboard: "홈", ledger: "내역", budget: "예산", assets: "계좌", cards: "카드", yearly: "연간", settings: "설정" };
const DEFAULT_OWNER_COLORS = ["mint", "pink", "sky"]; // 공용, 가구원1, 가구원2
const PASTEL = ["#C9B6EF", "#F7B9CC", "#A9D3F5", "#A8E0BF", "#FFCFA3", "#FBE38E", "#D9C7F2", "#F9CFDA", "#BEE1F7", "#C5EBD3", "#FFDDBE", "#E8E2F1", "#F4D6B9", "#CFE3C1", "#E7C9E9"];

// ───────────────────────── 도우미 ─────────────────────────
const $ = (s, el = document) => el.querySelector(s);
const esc = (v) => String(v ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const won = (v) => (Math.round(Number(v) || 0)).toLocaleString("ko-KR");
const wonS = (v) => { const x = Math.round(Number(v) || 0); return (x > 0 ? "+" : "") + x.toLocaleString("ko-KR"); };
const pct = (v) => (Math.round((Number(v) || 0) * 1000) / 10).toFixed(1) + "%";
const ymLabel = (ym) => `${ym.slice(0, 4)}년 ${Number(ym.slice(5))}월`;
const md = (d) => `${Number(d.slice(5, 7))}/${Number(d.slice(8, 10))}`;
const toNum = (v) => Number(String(v ?? "").replace(/[^0-9.-]/g, "")) || 0;
const M = () => S.master;
const acc = (id) => (M().accounts || {})[id];
const accName = (id) => (acc(id) ? acc(id).name : "—");
const accCell = (id, e) => (acc(id) ? esc(acc(id).name) : `<span class="chip ${e ? `pay ${ownerOfEntry(e).cls}` : "gray"}" title="결제 계좌 미지정">미지정</span>`);
const meth = (id) => (M().methods || {})[id];
const ownerCls = (o) => { const i = M().members.findIndex((m) => m.name === o); return o === "공용" ? "공용" : i >= 0 ? "m" + i : "gray"; };
const ownerKeys = () => [{ key: "common", name: "공용", cls: "공용" }, ...M().members.map((m, i) => ({ key: m.id, name: m.name, cls: "m" + i }))];
// 색 설정: 팔레트 이름("mint") 또는 직접 고른 색("#AABBCC")
const isHex = (c) => /^#[0-9a-f]{6}$/i.test(c || "");
function ownerColor(key, i) { const c = (M().ownerColors || {})[key]; return OWNER_PALETTE[c] || isHex(c) ? c : DEFAULT_OWNER_COLORS[i]; }
function payColor(key, i) { const c = (M().payColors || {})[key]; return OWNER_PALETTE[c] || isHex(c) ? c : ""; } // ""면 구분 색과 같음
function darkOf(hex) { // 배경색에 어울리는 진한 글자색
  let [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, sat = 0; const l = (mx + mn) / 2;
  if (mx !== mn) { const d = mx - mn; sat = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
    h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; }
  return `hsl(${Math.round(h * 360)} ${Math.round(Math.min(0.6, Math.max(0.3, sat)) * 100)}% 33%)`;
}
const colorPair = (c) => (isHex(c) ? [c, darkOf(c)] : OWNER_PALETTE[c].slice(1));
const THEME_COLORS = [ // [변수, 이름, 쓰이는 곳]
  ["bg", "바탕", "화면 전체 배경"], ["card", "카드", "카드·창 배경"], ["line", "선", "표 줄·테두리"],
  ["ink", "글자", "기본 글자·진한 버튼"], ["sub", "보조 글자", "흐린 설명 글자"],
  ["lav", "라벤더 (배경)", "기본 버튼·선택 표시"], ["lav-d", "라벤더 (글자)", "기본 버튼 글자"],
  ["pink", "분홍 (배경)", "삭제 버튼·알림"], ["pink-d", "분홍 (글자)", "지출(−)·오류 글자"],
  ["mint", "민트 (배경)", "무지출일"], ["mint-d", "민트 (글자)", "수입(+) 글자"],
  ["sky", "하늘 (배경)", "안내 상자"], ["sky-d", "하늘 (글자)", "안내 글자"],
  ["peach", "살구 (배경)", "주의 상자·지출일"], ["peach-d", "살구 (글자)", "미지급 금액"],
  ["lemon", "레몬 (배경)", "데모 안내 띠"], ["lemon-d", "레몬 (글자)", "데모 안내 글자"],
];
const THEME_DEFAULTS = { bg: "#F7F4FB", card: "#FFFFFF", line: "#ECE8F3", ink: "#36344A", sub: "#7C7A90", lav: "#E6DDF7", "lav-d": "#7A62B8", pink: "#FCE1EA", "pink-d": "#B4506F",
  mint: "#DDF3E6", "mint-d": "#2F8257", sky: "#DDEEFC", "sky-d": "#3F78AE", peach: "#FFE9D6", "peach-d": "#B0652A", lemon: "#FFF6CC", "lemon-d": "#8A6D0B" };
const themeColor = (v) => { const c = (M().themeColors || {})[v]; return isHex(c) ? c : THEME_DEFAULTS[v]; };
const chartColors = () => { const c = M().chartColors || []; return PASTEL.map((d, i) => (isHex(c[i]) ? c[i] : d)); };
function applyOwnerColors() {
  if (!S || !S.master) return;
  const root = document.documentElement.style;
  ownerKeys().forEach((o, i) => {
    const [bg, fg] = colorPair(ownerColor(o.key, i)); root.setProperty(`--own-${o.cls}-bg`, bg); root.setProperty(`--own-${o.cls}-fg`, fg);
    const pc = payColor(o.key, i), [pb, pf] = pc ? colorPair(pc) : [bg, fg]; root.setProperty(`--pay-${o.cls}-bg`, pb); root.setProperty(`--pay-${o.cls}-fg`, pf);
  });
  const tc = M().themeColors || {};
  for (const [v] of THEME_COLORS) { if (isHex(tc[v])) root.setProperty(`--${v}`, tc[v]); else root.removeProperty(`--${v}`); }
}
const ownerOfEntry = (e) => { const k = C.entryOwnerKey(M(), e); return ownerKeys().find((o) => o.key === k) || ownerKeys()[0]; };
// 사람별 보기 버튼 (모두·공용·가구원) — 화면에서만, 저장 안 됨
const ownerFilter = (act, cur) => `<div class="seg owner-f"><button class="${!cur ? "on" : ""}" data-act="${act}" data-k="">모두</button>${ownerKeys().map((o) => `<button class="${cur === o.key ? `on chip ${o.cls}` : ""}" data-act="${act}" data-k="${o.key}">${esc(o.name)}</button>`).join("")}</div>`;
const ownerKeyOfName = (name) => (ownerKeys().find((o) => o.name === name) || ownerKeys()[0]).key;
// 은행 목록 (설정에서 관리). 아직 저장 전이면 기본 은행 + 지금 계좌에 쓰인 은행
const DEFAULT_BANKS = ["국민", "신한", "우리", "하나", "농협", "기업", "카카오", "토스", "케이", "SC제일", "씨티", "새마을금고", "신협", "우체국", "수협", "부산", "대구", "경남", "광주", "전북", "제주", "미래에셋", "삼성증권", "한국투자", "키움"];
function bankList() {
  if (Array.isArray(M().banks)) return M().banks.slice();
  const used = Object.values(M().accounts || {}).map((a) => a.bank).filter(Boolean);
  return [...new Set([...DEFAULT_BANKS, ...used])].sort(ko);
}
// 소분류 칩: 끌어서 순서, ✕ 삭제, 입력칸으로 추가
const subChips = (key, subs) => `<div class="row chips-sort" data-sort="subs:${key}" style="flex-wrap:wrap;gap:5px">${subs.map((x, j) => `<span class="chip gray bank-chip" data-sid="${j}"><span class="drag-h" title="끌어서 순서 바꾸기" aria-label="순서 바꾸기">⠿</span>${esc(x)}<button class="x" data-act="delSub" data-i="${key}" data-j="${j}" aria-label="${esc(x)} 삭제">✕</button></span>`).join("")}
  <input class="sub-add" data-keep="sub-add-${key}" data-subadd="${key}" placeholder="+ 소분류" aria-label="소분류 추가"></div>`;
const payBtn = (e, ym) => `<button class="btn sm pay ${ownerOfEntry(e).cls}" data-act="clearUnpaid" data-ym="${ym}" data-id="${e.id}" title="${esc(ownerOfEntry(e).name)} · 결제 완료 → 계좌에서 빠짐">결제완료</button>`;
// 계좌 이름 앞의 "(이름)" 접두어 — 구분을 고르면 자동으로 붙음
const stripOwner = (name) => { const m = /^\((.+?)\)\s*/.exec(name || ""); return m && owners().includes(m[1]) ? name.slice(m[0].length) : (name || ""); };
const withOwner = (owner, base) => (owner && owner !== "공용" ? `(${owner})` : "") + String(base || "").trim();
const ownerChip = (o) => `<span class="chip ${ownerCls(o)}">${esc(o || "—")}</span>`;
const owners = () => ["공용", ...M().members.map((m) => m.name)];
const opt = (list, sel) => list.map(([v, t]) => `<option value="${esc(v)}"${String(v) === String(sel) ? " selected" : ""}>${esc(t)}</option>`).join("");
function toast(msg) { const t = $("#toast"); t.textContent = msg; t.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => (t.hidden = true), 2200); }
async function run(p, ok) { try { await p; if (ok) toast(ok); } catch (e) { console.error(e); toast("저장 실패: " + (e.code || e.message)); } }
const bar = (ratio, cls = "") => `<div class="bar ${cls}"><i style="width:${Math.max(0, Math.min(100, ratio * 100)).toFixed(1)}%"></i></div>`;

// ───────────────────────── 시작 ─────────────────────────
window.addEventListener("hashchange", () => { ui.view = (location.hash.slice(2) || "dashboard"); render(); });
ui.view = location.hash.slice(2) || "dashboard";
store.start((state, err) => {
  if (err) { loadError = err; render(); return; }
  S = state; loadError = null; render();
}, (u) => { user = u; render(); }, demoSeed);

// ───────────────────────── 렌더 ─────────────────────────
// 휴대폰에서 표를 카드로 보이게: 머리글 글자를 각 칸의 data-label로 복사
function labelTables(root = document) {
  root.querySelectorAll("table.tbl").forEach((t) => {
    if (!t.tHead || !t.tHead.rows.length) { t.classList.add("rl"); return; }
    const grid = []; // 여러 줄 머리글(rowspan·colspan)도 칸 위치대로 펼침
    [...t.tHead.rows].forEach((tr, r) => { grid[r] = grid[r] || []; let c = 0;
      for (const th of tr.cells) { while (grid[r][c] !== undefined) c++;
        const txt = (th.dataset.short || th.textContent).replace(/[▲▼]/g, "").replace(/\s*\(.*\)\s*$/, "").trim();
        for (let dr = 0; dr < (th.rowSpan || 1); dr++) for (let dc = 0; dc < (th.colSpan || 1); dc++) { grid[r + dr] = grid[r + dr] || []; grid[r + dr][c + dc] = dr === 0 ? txt : null; }
        c += th.colSpan || 1; } });
    const labels = []; for (let c = 0; c < (grid[0] || []).length; c++) labels.push([...new Set(grid.map((row) => row[c]).filter(Boolean))].join(" "));
    t.classList.add("rc");
    for (const body of t.tBodies) for (const tr of body.rows) { let c = 0;
      for (const td of tr.cells) { if (!td.hasAttribute("data-label")) td.setAttribute("data-label", (td.colSpan || 1) > 1 ? "" : labels[c] || ""); if ((td.colSpan || 1) > 1) td.classList.add("span"); c += td.colSpan || 1; } }
    if (t.tFoot) for (const tr of t.tFoot.rows) { let c = 0; for (const td of tr.cells) { td.setAttribute("data-label", labels[c] || ""); c += td.colSpan || 1; } }
  });
}
function render() {
  if (redrawing) return setTimeout(render, 0);
  redrawing = true;
  try { renderNow(); labelTables(); } finally { redrawing = false; }
}
function renderNow() {
  if (S && S.master) C.configure(S.master);
  const app = $("#app");
  if (!user) { app.innerHTML = loginView(); return; }
  if (loadError) { app.innerHTML = errorView(); return; }
  if (!S) { app.innerHTML = `<div class="boot">불러오는 중…</div>`; return; }
  if (!S.master) { app.innerHTML = shell(setupView()); return; }
  const active = document.activeElement, focus = app.contains(active) ? focusKey(active) : null;
  const caret = focus && active.selectionStart != null && active.type !== "number" ? [active.selectionStart, active.selectionEnd] : null;
  const fn = { dashboard, ledger, budget, assets, cards, yearlyView, settings }[ui.view === "yearly" ? "yearlyView" : ui.view] || dashboard;
  app.innerHTML = shell(fn());
  if (focus) { // 다시 그린 뒤에도 커서가 있던 칸으로 돌아감 (Tab으로 넘어간 칸 포함)
    const el = [...app.querySelectorAll("input,select,textarea,button")].find((x) => focusKey(x) === focus);
    if (el) { el.focus(); if (caret) try { el.setSelectionRange(caret[0], caret[1]); } catch (e) { /* 선택 불가 칸 */ } }
  }
  applyOwnerColors();
  if (ui.unpaidOpen) unpaidModal();
  if (ui.colorOpen) colorModal();
}
function focusKey(el) {
  if (!el || !el.dataset) return null;
  const d = el.dataset, parts = [el.tagName, el.name || "", d.keep, d.change, d.act, d.id, d.k, d.i, d.col, d.key, d.ym].map((v) => v ?? "");
  return parts.slice(2).some(Boolean) ? parts.join("|") : null;
}
const setOpen = (key) => `data-set="${key}"${ui.openSets.has(key) ? " open" : ""}`;
document.addEventListener("toggle", (ev) => { const k = ev.target.dataset && ev.target.dataset.set; if (k) ev.target.open ? ui.openSets.add(k) : ui.openSets.delete(k); }, true);
function monthPicker() {
  const y = ui.pickYear, now = C.todayStr().slice(0, 7);
  const has = new Set(Object.keys(S.months || {}).filter((ym) => C.entriesOf(S, ym).length));
  return `<div class="month-pop" role="dialog" aria-label="월 선택">
    <div class="row" style="justify-content:space-between;margin-bottom:8px"><button class="icon-btn" data-act="pickYear" data-k="-1" aria-label="이전 해">‹</button><b>${y}년</b><button class="icon-btn" data-act="pickYear" data-k="1" aria-label="다음 해">›</button></div>
    <div class="month-grid">${Array.from({ length: 12 }, (_, i) => { const ym = `${y}-${String(i + 1).padStart(2, "0")}`;
      return `<button class="${ym === ui.ym ? "on" : ""} ${ym === now ? "now" : ""}" data-act="pickMonth" data-ym="${ym}">${i + 1}월${has.has(ym) ? '<i class="dot"></i>' : ""}</button>`; }).join("")}</div>
    <div class="row" style="margin-top:10px"><span class="muted" style="font-size:12px"><i class="dot" style="position:static;display:inline-block;margin-right:4px"></i>기록 있는 달</span><span class="spacer"></span><button class="btn sm" data-act="pickMonth" data-ym="${now}">이번 달로</button></div>
  </div>`;
}
function shell(body) {
  const name = user.displayName || user.email;
  return `${isDemo ? `<div class="demo-bar">데모 모드예요. 입력한 내용은 이 브라우저에만 저장돼요. (js/config.js에 Firebase 설정을 넣으면 실제 모드로 바뀌어요)</div>` : ""}
  <header class="top"><div class="top-in">
    <div class="brand">우리집 가계부</div>
    <div class="month-nav"><button class="icon-btn" data-act="prevMonth" aria-label="이전 달">‹</button><button class="month-label" data-act="toggleMonthPicker" aria-haspopup="true" aria-expanded="${!!ui.monthPicker}">${ymLabel(ui.ym)} <span class="caret">▾</span></button><button class="icon-btn" data-act="nextMonth" aria-label="다음 달">›</button>${ui.monthPicker ? monthPicker() : ""}</div>
    <div class="who only-pc">${esc(name)}</div>
  </div>
  <nav class="tabs">${VIEWS.map(([k, t]) => `<a href="#/${k}" class="${ui.view === k ? "on" : ""}">${t}</a>`).join("")}</nav></header>
  <div class="wrap">${body}</div>
  ${S && S.master ? `<nav class="bnav">${VIEWS.map(([k, t]) => `<a href="#/${k}" class="${ui.view === k ? "on" : ""}"><span class="bi">${NAV_ICONS[k] || "•"}</span><span>${NAV_SHORT[k] || t}</span></a>`).join("")}</nav>` : ""}
  ${S && S.master && undo.stack.length ? `<button class="undo-fab" data-act="undo" title="'${esc(undo.stack[undo.stack.length - 1].label)}' 되돌리기">↶ 되돌리기 <span class="muted">· ${esc(undo.stack[undo.stack.length - 1].label)}</span></button>` : ""}
  ${S && S.master ? `<button class="fab" data-act="newEntry">+ 기록하기</button>` : ""}`;
}
function loginView() {
  return `<div class="login"><div class="card"><div class="brand" style="justify-content:center;font-size:22px">우리집 가계부</div>
  <p class="muted">가족 계정으로 로그인해 주세요.</p><button class="btn primary" data-act="login">Google 계정으로 로그인</button></div></div>`;
}
function errorView() {
  const denied = String(loadError.code || "").includes("permission");
  return `<div class="login"><div class="card"><h3>${denied ? "접근 권한이 없어요" : "불러오기 실패"}</h3>
  <p class="muted">${denied ? `로그인한 계정(${esc(user.email)})이 보안 규칙의 가족 명단에 없어요. firestore.rules의 이메일을 확인해 주세요.` : esc(loadError.message)}</p>
  <button class="btn" data-act="logout">다른 계정으로 로그인</button></div></div>`;
}
function setupView() {
  return `<h2 class="page">처음 설정</h2><div class="card"><p>아직 가계부 데이터가 없어요. 엑셀에서 옮긴 <b>초기 데이터 파일(우리집_초기데이터.json)</b>을 불러와 주세요.</p>
  <div class="row"><label class="btn primary">초기 데이터 불러오기<input type="file" accept=".json" data-change="importSeed" hidden></label></div></div>`;
}

// ───────────────────────── 대시보드 ─────────────────────────
function dashboard() {
  const ym = ui.ym, sm = C.monthSummary(S, ym), as = C.assetSummary(S), g = M().goals || {};
  const unpaid = C.unpaidList(S).reduce((s, e) => s + (Number(e.unpaid) || 0), 0);
  const sav = C.accountsList(M()).filter((a) => a.kind === "적금" && a.active !== false).map((a) => ({ a, i: C.savingsInfo(S, a) }));
  const alerts = sav.flatMap(({ a, i }) => i.alerts.map((x) => ({ a, ...x })));
  const matured = sav.filter(({ a, i }) => i.matured && (a.savings || {}).status !== "해지" && (a.savings || {}).status !== "만기");
  const ana = C.budgetAnalysis(S, ym);
  const cal = C.calendar(S, ym);
  const cards = C.cardPerformance(S, ym).filter((c) => c.target > 0 || c.spent > 0);
  const goalSave = Number(g.monthlySaving) || 0, goalRate = Number(g.savingRate) || 0;
  const notes = (S.months[ym] && S.months[ym].notes) || {};
  return `<h2 class="page">${ymLabel(ym)} 한눈에 보기</h2>
  <div class="grid g4">
    ${kpi("이번 달 수입", sm.income, `고정 ${won(sm.incomeFixed)} · 부가 ${won(sm.incomeExtra)}`, "t-mint", "", showAttr("income", [ym], `${ymLabel(ym)} 수입`))}
    ${kpi("소비 (고정+변동)", sm.consume, `고정 ${won(sm.fixed)} · 변동 ${won(sm.variable)}`, "t-pink", "", showAttr("consume", [ym], `${ymLabel(ym)} 소비`))}
    ${kpi("저축", sm.savingTotal, `저축률 ${pct(sm.savingRate)} / 목표 ${pct(goalRate)}`, "t-lav", goalSave ? bar(sm.savingTotal / goalSave, sm.savingTotal >= goalSave ? "ok" : "") + `<div class="hint">목표 ${won(goalSave)}원</div>` : "", showAttr("saving", [ym], `${ymLabel(ym)} 저축`))}
    ${kpi("남은 돈", sm.left, "수입 − 소비 − 저축", "t-sky", "", showAttr("all", [ym], `${ymLabel(ym)} 수입·소비·저축 전체`))}
  </div>
  <h2 class="page">지금 가진 돈</h2>
  <div class="grid g4">
    ${kpi("사용 가능한 현금", as.cash, "입출금 계좌 잔액 합계", "", "", `data-act="goView" data-k="assets"`)}
    ${kpi("적금·예금", as.savings, "실제 납입 기록 기준", "", "", `data-act="goView" data-k="assets"`)}
    ${kpi("투자", as.invest, "투자 계좌 잔액", "", "", `data-act="goView" data-k="assets"`)}
    ${kpi("현금성 자산 합계", as.total, `${as.other ? `보증금 등 기타 자산 ${won(as.other)}원 별도 · ` : ""}<a href="#/assets">계좌별 보기 →</a>`, "")}
  </div>
  <div style="margin-top:14px">
    ${unpaid ? `<div class="alert warn"><b>미지급 ${won(unpaid)}원</b><span>아직 계좌에서 빠져나가지 않은 카드값이에요.</span><span class="spacer"></span><button class="btn sm" data-act="openUnpaid">결제 처리하기</button></div>` : ""}
    ${alerts.map((x) => `<div class="alert"><b>${esc(x.a.name)}</b><span>${Number(x.ym.slice(5))}월 납입 기록이 없어요 (${x.paid ? `${won(x.paid)}원만 기록, ` : ""}${won(x.need)}원 부족 · 납입일 ${md(x.due)})</span><span class="spacer"></span><button class="btn sm" data-act="payDeposit" data-id="${x.a.id}" data-ym="${x.ym}" data-amt="${x.need}">납입 기록</button></div>`).join("")}
    ${matured.map(({ a }) => `<div class="alert info"><b>${esc(a.name)}</b><span>만기일(${esc(a.savings.end)})이 지났어요. 받은 돈을 이체로 기록하고 만기 처리하세요.</span><span class="spacer"></span><button class="btn sm" data-act="closeSav" data-id="${a.id}">만기 처리</button></div>`).join("")}
  </div>
  <div class="grid g2" style="margin-top:14px">
    <div class="card"><h3>소비 분석 <span class="muted">예산 대비 · 전월 대비</span></h3>${analysisTable(ana)}</div>
    <div class="card"><h3>분류별 소비 <span class="muted">저축성 제외</span></h3>${donut(sm.byMajor)}</div>
  </div>
  <div class="grid g2" style="margin-top:14px">
    <div class="card"><h3>무지출 달력 <span class="chip t-mint c-mint">무지출 ${cal.noSpend}일</span></h3>${calendarView(cal)}</div>
    <div class="card"><h3>카드 실적 <a class="muted" href="#/cards">전체 보기 →</a></h3>${cardMini(cards)}</div>
  </div>
  <div class="grid g3" style="margin-top:14px">
    ${noteCard("이번 달 목표", "goals", notes.goals)}
    ${noteCard("필수 지출 메모", "musts", notes.musts)}
    ${noteCard("MEMO", "memo", notes.memo)}
  </div>`;
}
function kpi(label, val, hint, tone, extra = "", attrs = "") {
  return `<div class="card kpi ${tone} ${attrs ? "click" : ""}" ${attrs}><div class="label">${label}</div><div class="val ${val < 0 ? "neg" : ""}">${won(val)}<span class="muted">원</span></div><div class="hint">${String(hint ?? "").split(" · ").map((h) => `<span class="hp">${h}</span>`).join('<span class="sep"> · </span>')}</div>${extra}</div>`;
}
function noteCard(title, key, val) {
  return `<div class="card"><h3>${title}</h3><textarea class="note" data-change="note" data-key="${key}" placeholder="한 줄에 하나씩 적어보세요">${esc(val || "")}</textarea></div>`;
}
function analysisTable(rows) {
  if (!rows.length) return `<div class="empty">예산 그룹이 없어요 (설정에서 추가)</div>`;
  return `<div class="tbl-wrap"><table class="tbl"><thead><tr><th>항목</th><th class="num">지출</th><th class="num">예산</th><th style="width:22%">사용률</th><th class="num">남은 예산</th><th class="num">전월 대비</th></tr></thead><tbody>
  ${rows.map((r) => { const ratio = r.budget ? r.actual / r.budget : 0; const cls = !r.budget ? "" : ratio > 1 ? "over" : ratio > 0.85 ? "warn" : "ok";
    return `<tr class="click" ${showAttr("group:" + r.id, [ui.ym], `${ymLabel(ui.ym)} · ${r.name}`)}><td>${esc(r.name)}</td><td class="num">${won(r.actual)}</td><td class="num">${r.budget ? won(r.budget) : "—"}</td><td>${r.budget ? bar(ratio, cls) : ""}</td><td class="num ${r.remain < 0 ? "neg" : ""}">${r.budget ? won(r.remain) : "—"}</td><td class="num ${r.diff > 0 ? "neg" : r.diff < 0 ? "pos" : ""}">${wonS(r.diff)}</td></tr>`; }).join("")}
  </tbody></table></div>`;
}
function donut(byMajor) {
  const items = Object.entries(byMajor).filter(([, v]) => v > 0).sort((a, b) => b[1] - a[1]);
  const total = items.reduce((s, [, v]) => s + v, 0);
  if (!total) return `<div class="empty">이번 달 소비 기록이 없어요</div>`;
  let a0 = -Math.PI / 2; const R = 70, r = 44, cx = 90, cy = 90;
  const paths = items.map(([k, v], i) => {
    const a1 = a0 + (v / total) * Math.PI * 2, large = a1 - a0 > Math.PI ? 1 : 0;
    const p = (ang, rad) => `${cx + rad * Math.cos(ang)},${cy + rad * Math.sin(ang)}`;
    const d = items.length === 1 ? `M${cx - R},${cy}a${R},${R} 0 1,0 ${R * 2},0a${R},${R} 0 1,0 -${R * 2},0M${cx - r},${cy}a${r},${r} 0 1,1 ${r * 2},0a${r},${r} 0 1,1 -${r * 2},0`
      : `M${p(a0, R)}A${R},${R} 0 ${large} 1 ${p(a1, R)}L${p(a1, r)}A${r},${r} 0 ${large} 0 ${p(a0, r)}Z`;
    a0 = a1; return `<path class="hit" ${showAttr("major:" + k, [ui.ym], `${ymLabel(ui.ym)} · ${k}`)} d="${d}" fill="${chartColors()[i % PASTEL.length]}" fill-rule="evenodd"><title>${esc(k)} ${won(v)}원</title></path>`;
  }).join("");
  return `<div class="row" style="gap:20px;align-items:center"><svg width="180" height="180" viewBox="0 0 180 180" role="img" aria-label="분류별 소비 비율">${paths}<text x="90" y="86" text-anchor="middle" font-size="11" fill="#7C7A90">합계</text><text x="90" y="104" text-anchor="middle" font-size="14" font-weight="700" fill="#36344A">${won(total)}</text></svg>
  <div class="legend" style="flex:1;min-width:160px">${items.map(([k, v], i) => `<div class="row click" ${showAttr("major:" + k, [ui.ym], `${ymLabel(ui.ym)} · ${k}`)}><span><i style="background:${chartColors()[i % PASTEL.length]}"></i>${esc(k)}</span><span class="spacer"></span><b>${won(v)}</b><span class="muted" style="width:44px;text-align:right">${pct(v / total)}</span></div>`).join("")}</div></div>`;
}
function calendarView(cal) {
  const today = C.todayStr();
  return `<div class="cal">${"일월화수목금토".split("").map((d) => `<div class="h">${d}</div>`).join("")}
  ${cal.cells.map((c) => !c ? `<div></div>` : `<div class="d click ${c.noSpend ? "ns" : c.amt ? "sp" : ""} ${c.ds === today ? "today" : ""} ${c.future ? "fu" : ""}" ${showAttr("day:" + c.ds, [c.ds.slice(0, 7)], `${Number(c.ds.slice(5, 7))}월 ${c.d}일 내역${c.amt ? ` (변동지출 ${won(c.amt)}원)` : ""}`)}><b>${c.d}</b>${c.noSpend ? "무지출" : c.amt ? won(c.amt) : ""}</div>`).join("")}</div>`;
}
function cardMini(rows) {
  if (!rows.length) return `<div class="empty">실적 목표가 있는 카드가 없어요</div>`;
  return `<div class="tbl-wrap"><table class="tbl"><thead><tr><th>카드</th><th class="num">실적</th><th class="num">목표</th><th style="width:28%">달성</th></tr></thead><tbody>
  ${rows.map((c) => `<tr class="click" ${showAttr("method:" + c.id, [ui.ym], `${ymLabel(ui.ym)} · ${c.name}`)}><td>${esc(c.name)}</td><td class="num">${won(c.spent)}</td><td class="num">${c.target ? won(c.target) : "—"}</td><td>${c.target ? bar(c.spent / c.target, c.spent >= c.target ? "ok" : "") : ""}</td></tr>`).join("")}</tbody></table></div>`;
}

// ───────────────────────── 월별 내역 ─────────────────────────
function ledger() {
  const ym = ui.ym, sm = C.monthSummary(S, ym);
  // 정렬·사람 필터: 이 화면에서만 (저장 안 됨)
  const sort = ui.ledSort || "date-asc", who = ui.ledOwner || "";
  const amtOf = (e) => (e.type === "expense" ? C.consume(e) : Number(e.amount) || 0);
  let list = C.sortByDate(C.entriesOf(S, ym));
  if (who) list = list.filter((e) => ownerOfEntry(e).key === who);
  if (sort === "date-desc") list = list.slice().reverse();
  else if (sort === "amt-desc") list = list.slice().sort((a, b) => amtOf(b) - amtOf(a));
  else if (sort === "amt-asc") list = list.slice().sort((a, b) => amtOf(a) - amtOf(b));
  const plainView = sort === "date-asc" && !who; // 예산 잔액(누적)은 날짜순·전체일 때만 의미가 있어요
  const inc = (sec) => list.filter((e) => e.type === "income" && (e.section || "fixed") === sec);
  const exp = (sec) => list.filter((e) => e.type === "expense" && (e.section || "variable") === sec);
  const fixedBudget = C.fixedBudgetTotal(S, ym), varBudget = C.variableBudget(S, ym);
  return `<h2 class="page">${ymLabel(ym)} 내역</h2>
  <div class="grid g4">${kpi("총 수입", sm.income, sm.excludedIn || sm.excludedOut ? `리포트 제외 ${won(sm.excludedIn + sm.excludedOut)}원 별도` : "", "t-mint")}${kpi("총 지출 (소비+저축성)", sm.consume + sm.saving, `저축 이체 ${won(sm.transferSaving)}원 별도`, "t-pink")}${kpi("차액", sm.income - sm.consume - sm.saving, "수입 − 지출", "t-sky")}${kpi("미지급", sm.unpaid, "이번 달 카드값 중 결제 전", "t-peach")}</div>
  <div class="row" style="margin:16px 0 4px"><div class="seg">${[["all", "전체"], ["income", "수입"], ["expense", "지출"], ["transfer", "이체"]].map(([k, t]) => `<button class="${ui.ledgerTab === k ? "on" : ""}" data-act="ledgerTab" data-k="${k}">${t}</button>`).join("")}</div>
    <span class="spacer"></span>
    ${ownerFilter("ledOwner", who)}
    <label class="sav-sort"><span class="muted">정렬</span><select data-ledsort="1" title="이 화면에서만 바뀌어요">${opt([["date-asc", "날짜 오름차순"], ["date-desc", "날짜 내림차순 (최근 먼저)"], ["amt-desc", "금액 큰 순"], ["amt-asc", "금액 작은 순"]], sort)}</select></label></div>
  ${who || sort !== "date-asc" ? `<p class="muted" style="margin:4px 0 0">${who ? `<b>${esc(ownerKeys().find((o) => o.key === who)?.name || "")}</b> 내역만 보는 중이에요 (결제수단 주인 기준). 위 요약 카드는 전체 금액이에요. ` : ""}${!plainView ? "예산 잔액 칸은 '날짜 오름차순·모두'일 때만 보여요." : ""}</p>` : ""}
  ${ui.ledgerTab === "all" || ui.ledgerTab === "income" ? `
  <div class="grid g2" style="margin-top:10px">${incomeTable("고정수입", "fixed", inc("fixed"))}${incomeTable("부가수입", "extra", inc("extra"))}</div>` : ""}
  ${ui.ledgerTab === "all" || ui.ledgerTab === "expense" ? `
  ${expenseTable("저축성지출", "saving", exp("saving"))}
  ${expenseTable("고정지출", "fixed", exp("fixed"), fixedBudget, plainView)}
  ${expenseTable("변동지출", "variable", exp("variable"), varBudget, plainView)}` : ""}
  ${ui.ledgerTab === "all" || ui.ledgerTab === "transfer" ? transferTable(list.filter((e) => e.type === "transfer")) : ""}`;
}
function incomeTable(title, sec, rows) {
  const total = rows.reduce((s, e) => s + Number(e.amount || 0), 0);
  return `<div class="card"><h3>${title} <span class="row"><b>${won(total)}원</b><button class="btn sm" data-act="newEntry" data-type="income" data-section="${sec}">+ 추가</button></span></h3>
  ${mEntries(rows, "income")}${rows.length ? `<div class="tbl-wrap only-pc"><table class="tbl"><thead><tr><th>날짜</th><th>소분류</th><th>계좌</th><th>내용</th><th class="num">금액</th><th></th></tr></thead><tbody>
  ${rows.map((e) => `<tr class="click" data-act="editEntry" data-ym="${ui.ym}" data-id="${e.id}"><td>${md(e.date)}</td><td>${esc(e.minor)}</td><td>${accCell(e.accountId, e)}</td><td>${esc(e.memo)}${C.reportExcluded(M(), e) ? ` <span class="chip gray xr">리포트 제외</span>` : ""}</td><td class="num">${won(e.amount)}</td>${copyBtn(e)}</tr>`).join("")}</tbody></table></div>` : `<div class="empty">기록이 없어요</div>`}</div>`;
}
// 휴대폰용 내역 카드 (표 대신): 한 기록 = 두 줄
function mEntries(rows, kind) {
  if (!rows.length) return "";
  return `<div class="mlist only-m">${rows.map((e) => {
    const m = meth(e.methodId);
    const title = e.memo || e.minor || (kind === "transfer" ? "이체" : "—");
    const amt = kind === "expense" ? C.consume(e) : Number(e.amount) || 0;
    const sub = kind === "transfer" ? `${esc(accName(e.fromId))} → ${esc(accName(e.toId))}`
      : kind === "income" ? [e.minor, acc(e.accountId) ? acc(e.accountId).name : ""].filter(Boolean).map(esc).join(" · ")
      : [m ? m.name : "", e.minor, e.toId ? "→ " + accName(e.toId) : ""].filter(Boolean).map(esc).join(" · ") + (!e.accountId && kind === "expense" ? ` ${accCell(null, e)}` : "");
    const extra = kind === "expense" && e.discount ? `할인 ${won(e.discount)}` : "";
    return `<div class="mrow click" data-act="editEntry" data-ym="${e.date.slice(0, 7)}" data-id="${e.id}">
      <div class="md">${md(e.date)}</div>
      <div class="mm"><div class="mt">${esc(title)}${C.reportExcluded(M(), e) ? ` <span class="chip gray xr">리포트 제외</span>` : ""}</div><div class="ms">${sub}${extra ? ` · ${extra}` : ""}${e.note ? ` · ${esc(e.note)}` : ""}</div></div>
      <div class="ma"><b class="${kind === "income" ? "pos" : ""}">${kind === "income" ? "+" : ""}${won(amt)}</b>
        ${Number(e.unpaid) ? `<div class="mu"><span class="c-peach">미지급 ${won(e.unpaid)}</span> ${payBtn(e, e.date.slice(0, 7))}</div>` : ""}</div>
    </div>`; }).join("")}</div>`;
}
const copyBtn = (e) => `<td style="width:1%"><button class="btn sm ghost" data-act="copyEntry" data-ym="${e.date.slice(0, 7)}" data-id="${e.id}" title="이 내용으로 새 기록 만들기">복사</button></td>`;
function expenseTable(title, sec, rows, budget, showRun = true) {
  const tot = rows.reduce((s, e) => s + C.consume(e), 0);
  let run = budget || 0; const runCol = budget && showRun;
  return `<div class="card" style="margin-top:14px"><h3>${title} <span class="row">${budget ? `<span class="muted">예산 ${won(budget)} · 남음 <b class="${budget - tot < 0 ? "neg" : ""}">${won(budget - tot)}</b></span>` : ""}<b>${won(tot)}원</b><button class="btn sm" data-act="newEntry" data-type="expense" data-section="${sec}">+ 추가</button></span></h3>
  ${mEntries(rows, "expense")}${rows.length ? `<div class="tbl-wrap only-pc"><table class="tbl"><thead><tr><th>날짜</th><th>구분(결제수단)</th><th>결제 계좌</th><th>대분류</th><th>소분류</th><th>내용</th><th class="num">결제금액</th><th class="num">할인</th><th class="num">미지급</th><th class="num">실지출</th>${runCol ? `<th class="num">예산 잔액</th>` : ""}${sec === "saving" ? "<th>적립 계좌</th>" : ""}<th>비고</th><th></th></tr></thead><tbody>
  ${rows.map((e) => { run -= C.consume(e); const m = meth(e.methodId);
    return `<tr class="click" data-act="editEntry" data-ym="${ui.ym}" data-id="${e.id}"><td>${md(e.date)}</td><td>${m ? esc(m.name) : "—"}</td><td>${accCell(e.accountId, e)}</td><td>${esc(e.major)}</td><td>${esc(e.minor)}</td><td>${esc(e.memo)}${C.reportExcluded(M(), e) ? ` <span class="chip gray xr">리포트 제외</span>` : ""}</td>
    <td class="num">${won(e.amount)}</td><td class="num">${e.discount ? won(e.discount) : ""}</td>
    <td class="num">${Number(e.unpaid) ? `<span class="c-peach">${won(e.unpaid)}</span> ${payBtn(e, ui.ym)}` : ""}</td>
    <td class="num"><b>${won(C.consume(e))}</b></td>${runCol ? `<td class="num ${run < 0 ? "neg" : ""}">${won(run)}</td>` : ""}${sec === "saving" ? `<td>${e.toId ? esc(accName(e.toId)) : '<span class="muted">—</span>'}</td>` : ""}<td class="muted">${esc(e.note)}</td>${copyBtn(e)}</tr>`; }).join("")}</tbody></table></div>` : `<div class="empty">기록이 없어요</div>`}</div>`;
}
function transferTable(rows) {
  return `<div class="card" style="margin-top:14px"><h3>이체 (내 계좌끼리) <span class="row"><b>${won(rows.reduce((s, e) => s + Number(e.amount || 0), 0))}원</b><button class="btn sm" data-act="newEntry" data-type="transfer">+ 추가</button></span></h3>
  ${mEntries(rows, "transfer")}${rows.length ? `<div class="tbl-wrap only-pc"><table class="tbl"><thead><tr><th>날짜</th><th>보낸 계좌</th><th>받은 계좌</th><th>내용</th><th class="num">금액</th><th></th></tr></thead><tbody>
  ${rows.map((e) => `<tr class="click" data-act="editEntry" data-ym="${ui.ym}" data-id="${e.id}"><td>${md(e.date)}</td><td>${esc(accName(e.fromId))}</td><td>${esc(accName(e.toId))}</td><td>${esc(e.memo)}</td><td class="num">${won(e.amount)}</td>${copyBtn(e)}</tr>`).join("")}</tbody></table></div>` : `<div class="empty">이체 기록이 없어요. 적금 납입·통장 간 이동은 여기에 기록하세요.</div>`}</div>`;
}

// ───────────────────────── 예산 ─────────────────────────
function budget() {
  const ym = ui.ym, b = C.budgetSheet(S, ym), has = !!(S.months[ym] && S.months[ym].budget && S.months[ym].budget.lines);
  const cols = b.cols;
  const groups = M().budgetGroups || [];
  const sumCol = (key, lines) => lines.reduce((s, l) => s + (Number(l[key]) || 0), 0);
  const flex = groups.filter((g) => !g.fixed);
  const ana = Object.fromEntries(C.budgetAnalysis(S, ym).map((r) => [r.id, r]));
  return `<h2 class="page">${ymLabel(ym)} 예산</h2>
  ${!has ? `<div class="alert info"><span>이 달 예산표가 아직 없어서 <b>기본 예산</b>을 보여주고 있어요. 칸을 고치면 이 달 예산이 따로 저장돼요.</span><span class="spacer"></span><button class="btn sm" data-act="copyPrevBudget">지난달 예산 복사</button></div>` : ""}
  <div class="card"><h3>월급 배분 <span class="muted">수입은 이 달 '급여·상여' 기록에서 자동 계산</span></h3>
  <div class="tbl-wrap"><table class="tbl"><thead><tr><th></th>${cols.map((c) => `<th class="num">${esc(c.name)}</th>`).join("")}</tr></thead><tbody>
    <tr><td>급여</td>${cols.map((c) => `<td class="num">${won(b.inc[c.key])}</td>`).join("")}</tr>
    <tr><td>상여</td>${cols.map((c) => `<td class="num">${won(b.bonus[c.key])}</td>`).join("")}</tr>
    <tr><td>상여 공제 <span class="muted">(개인 몫, 설정의 공제율 표)</span></td>${cols.map((c) => `<td class="num">${won(b.deduct[c.key])}</td>`).join("")}</tr>
    <tr><td>고정 지출 예산</td>${cols.map((c) => `<td class="num">${won(b.fixed[c.key])}</td>`).join("")}</tr>
    <tr class="grp"><td>공용 통장 이체 금액</td>${cols.map((c) => `<td class="num">${c.key === "common" ? "" : won(b.toCommon[c.key])}</td>`).join("")}</tr>
  </tbody></table></div></div>
  ${fixedBudgetTable(ym, b)}
  <div class="card" style="margin-top:14px"><h3>변동 예산 <span class="muted">소비 분석에 쓰이는 예산</span></h3>
  <div class="tbl-wrap"><table class="tbl"><thead><tr><th>항목</th><th class="num">이 달 예산</th><th class="num">실제</th><th class="num">남음</th></tr></thead><tbody>
  <tr><td>변동지출 전체 <span class="muted">(월별 내역의 변동지출 예산 잔액)</span></td><td class="num"><input class="cell" inputmode="numeric" data-keep="varb" data-change="varBudget" value="${C.variableBudget(S, ym) ? won(C.variableBudget(S, ym)) : ""}"></td><td class="num">${won(C.monthSummary(S, ym).variable)}</td><td class="num">${won(C.variableBudget(S, ym) - C.monthSummary(S, ym).variable)}</td></tr>
  ${flex.map((g) => { const a = ana[g.id]; return `<tr><td>${esc(g.name)}</td><td class="num"><input class="cell" inputmode="numeric" data-keep="gb-${g.id}" data-change="groupBudget" data-id="${g.id}" value="${a.budget ? won(a.budget) : ""}"></td><td class="num">${won(a.actual)}</td><td class="num ${a.remain < 0 ? "neg" : ""}">${a.budget ? won(a.remain) : "—"}</td></tr>`; }).join("")}
  </tbody></table></div></div>`;
}

function fixedBudgetTable(ym, b) {
  const cols = b.cols, A = C.budgetActuals(S, ym);
  const sum = (key, arr) => arr.reduce((t, x) => t + (Number(x[key]) || 0), 0);
  const diffCell = (bud, act) => `<td class="num ${bud - act < 0 ? "neg" : act ? "pos" : ""}">${bud || act ? wonS(bud - act) : ""}</td>`;
  const linkBtn = (l, r) => `<button class="btn sm ${r.linked ? "" : "ghost"}" data-act="editLink" data-id="${l.id}" title="내역과 연결">${r.auto ? `🔗 자동: ${esc(l.name)}` : r.linked ? `🔗 ${esc(C.linkTokens(l.link).join(", "))}` : "직접 입력"}</button>`;
  let gBud = Object.fromEntries(cols.map((c) => [c.key, 0])), gAct = { ...gBud };
  const body = b.groups.map((g) => {
    const lines = b.lines.filter((l) => l.group === g.id), un = A.unlinked[g.id];
    const act = Object.fromEntries(cols.map((c) => [c.key, sum(c.key, lines.map((l) => A.byLine[l.id])) + (un ? un[c.key] : 0)]));
    const actT = cols.reduce((t, c) => t + act[c.key], 0), budT = lines.reduce((t, l) => t + C.lineTotal(l), 0);
    cols.forEach((c) => { gBud[c.key] += sum(c.key, lines); gAct[c.key] += act[c.key]; });
    return `<tr class="grp"><td>${esc(g.name)}</td>${cols.map((c) => `<td class="num">${won(sum(c.key, lines))}</td>`).join("")}<td class="num">${won(budT)}</td>
      ${cols.map((c) => `<td class="num">${act[c.key] ? won(act[c.key]) : ""}</td>`).join("")}<td class="num">${won(actT)}</td>${diffCell(budT, actT)}</tr>
    ${lines.map((l) => { const r = A.byLine[l.id];
      return `<tr><td class="bname"><div class="bn"><input class="cell name" data-change="budgetCell" data-id="${l.id}" data-col="name" value="${esc(l.name)}"><button class="btn sm ghost del" data-act="delBudgetLine" data-id="${l.id}" aria-label="삭제" title="항목 삭제">✕</button></div>${linkBtn(l, r)}</td>
      ${cols.map((c) => `<td class="num"><input class="cell" inputmode="numeric" data-change="budgetCell" data-id="${l.id}" data-col="${c.key}" value="${l[c.key] ? won(l[c.key]) : ""}"></td>`).join("")}
      <td class="num">${won(C.lineTotal(l))}</td>
      ${r.linked ? cols.map((c) => `<td class="num c-lav">${r[c.key] ? won(r[c.key]) : ""}</td>`).join("")
        : cols.map((c) => `<td class="num"><input class="cell" inputmode="numeric" data-change="actualCell" data-id="${l.id}" data-col="${c.key}" value="${(l.actual || {})[c.key] ? won(l.actual[c.key]) : ""}" placeholder="—"></td>`).join("")}
      <td class="num">${r.linked ? `<button class="btn sm ghost tot" data-act="lineEntries" data-id="${l.id}" title="연결된 내역 보기">${won(r.total)}<small>${r.entries.length}건</small></button>` : won(r.total)}</td>
      ${diffCell(C.lineTotal(l), r.total)}</tr>`; }).join("")}
    ${un && un.total ? `<tr class="click" data-act="lineEntries" data-g="${g.id}"><td class="muted">↳ 연결 안 된 지출 ${un.entries.length}건 <span class="only-pc">(눌러서 보기)</span></td>${cols.map(() => "<td></td>").join("")}<td></td>${cols.map((c) => `<td class="num muted">${un[c.key] ? won(un[c.key]) : ""}</td>`).join("")}<td class="num muted">${won(un.total)}</td><td></td></tr>` : ""}`;
  }).join("");
  const tb = cols.reduce((t, c) => t + gBud[c.key], 0), ta = cols.reduce((t, c) => t + gAct[c.key], 0);
  return `<div class="card" style="margin-top:14px"><h3>고정 지출 예산표 <span class="row"><button class="btn sm" data-act="addBudgetLine">+ 항목 추가</button><button class="btn sm ghost" data-act="suggestLinks">연결 추천 채우기</button><button class="btn sm ghost" data-act="saveTemplate">이 예산을 기본값으로 저장</button></span></h3>
  <p class="muted" style="margin-top:-4px">🔗 연결: 항목에 소분류나 내용 키워드를 연결하면 이번 달 내역에서 실제 금액이 자동으로 채워져요 (보라색). 연결하지 않은 항목은 실제 칸에 직접 적으세요. 사람별 실제 금액은 결제수단의 주인 기준이에요.</p>
  <div class="tbl-wrap"><table class="tbl bud" style="--bc:${cols.length + 1}"><colgroup><col class="c-name">${Array(cols.length * 2 + 3).fill("<col>").join("")}</colgroup><thead>
  <tr><th rowspan="2">항목 · 연결</th><th colspan="${cols.length + 1}" style="text-align:center;background:var(--bg)">예산</th><th colspan="${cols.length + 1}" data-short="실제" style="text-align:center;background:var(--lav)">이번 달 실제</th><th rowspan="2" class="num" title="예산 − 실제">차이</th></tr>
  <tr>${cols.map((c) => `<th class="num">${esc(c.name)}</th>`).join("")}<th class="num">합계</th>${cols.map((c) => `<th class="num">${esc(c.name)}</th>`).join("")}<th class="num">합계</th></tr></thead>
  <tbody>${body}</tbody>
  <tfoot><tr><td>합계</td>${cols.map((c) => `<td class="num">${won(gBud[c.key])}</td>`).join("")}<td class="num">${won(tb)}</td>${cols.map((c) => `<td class="num">${won(gAct[c.key])}</td>`).join("")}<td class="num">${won(ta)}</td>${diffCell(tb, ta)}</tr></tfoot></table></div></div>`;
}
function saveLineField(id, field, value) { // 연결은 같은 이름의 항목 전체(모든 달)에 공통으로 저장
  if (field === "link") { const l = C.budgetLines(S, ui.ym).find((x) => x.id === id); if (!l) return; return store.setMaster(["budgetLinks", C.lineKey(l.name)], value); }
  const lines = ensureMonthLines(); if (!lines[id]) return;
  lines[id][field] = value;
  const ps = [store.setMonth(ui.ym, ["budget", "lines"], lines)];
  if (field === "link") { const tpl = (M().budgetTemplate || []).map((l) => (l.id === id ? { ...l, link: value } : l)); ps.push(store.setMaster(["budgetTemplate"], tpl)); }
  return Promise.all(ps);
}
function linkModal(id) {
  const l = C.budgetLines(S, ui.ym).find((x) => x.id === id); if (!l) return;
  modal = { kind: "link", id, value: modal && modal.kind === "link" && modal.id === id ? modal.value : (l.link || "") };
  const toks = C.linkTokens(modal.value), sug = C.suggestLink(M(), l.name);
  const accs = M().accounts || {};
  const g = (M().budgetGroups || []).find((x) => x.id === l.group);
  const pool = g && g.match && g.match.field !== "none" ? C.groupEntries(S, ui.ym, g).map((x) => x.e) : C.entriesOf(S, ui.ym).filter((e) => e.type === "expense" || e.type === "transfer");
  let hits = toks.length ? pool.filter((e) => toks.some((t) => e.minor === t || (e.memo || "").includes(t) || (e.toId && accs[e.toId] && accs[e.toId].name.includes(t)))) : [];
  if (toks.length && g && g.match && g.match.field === "major") { const ids = new Set(hits.map((e) => e.id)); hits = hits.concat(C.entriesOf(S, ui.ym).filter((e) => e.type === "expense" && !ids.has(e.id) && toks.includes(e.minor))); }
  openModal(`<h3>'${esc(l.name)}' 내역 연결 <button class="btn sm ghost" data-act="close">닫기</button></h3>
  <p class="muted">'${esc(g ? g.name : "")}' 그룹에 들어가는 이번 달 내역 중 <b>소분류가 같거나</b>, <b>내용·적립 계좌 이름에 키워드가 들어간</b> 것을 이 항목의 실제 금액으로 계산해요. 여러 개는 쉼표(,)로 구분해요.</p>
  <div class="field"><label>연결할 소분류·키워드</label><input data-change="linkValue" value="${esc(modal.value)}" placeholder="예: 월세 / SH / 청년도약"><div class="help">같은 이름('${esc(l.name)}')의 예산 항목은 모든 달에 이 연결이 함께 적용돼요.</div></div>
  ${sug && !toks.includes(sug) ? `<div class="row" style="margin:6px 0"><span class="muted">추천:</span><button class="btn sm" data-act="linkAdd" data-v="${esc(sug)}">+ ${esc(sug)}</button></div>` : ""}
  <div class="muted" style="margin:10px 0 4px">이번 달 미리보기 ${hits.length}건${hits.length ? ` · ${won(hits.reduce((t, e) => t + (e.type === "expense" ? C.consume(e) : Number(e.amount)), 0))}원` : ""} <span>(위 항목이 먼저 가져간 내역은 실제 계산에서 빠질 수 있어요)</span></div>
  ${hits.length ? `<table class="tbl" style="font-size:13px"><tbody>${hits.slice(0, 15).map((e) => `<tr><td>${md(e.date)}</td><td>${esc(e.memo || e.minor)}</td><td class="muted">${esc(e.minor || "")}</td><td class="num">${won(e.type === "expense" ? C.consume(e) : e.amount)}</td></tr>`).join("")}</tbody></table>` : ""}
  <div class="actions"><button class="btn primary" data-act="saveLink">저장</button>${l.link ? `<button class="btn ghost" data-act="clearLink">연결 해제 (직접 입력으로)</button>` : ""}<span class="spacer"></span><button class="btn ghost" data-act="close">취소</button></div>`);
}
// 그래프·표를 누르면 그 안의 내역 보기
function entriesFor(kind, yms) {
  const m = M(), accs = m.accounts || {}, out = [];
  const [k, v] = kind.split(":");
  for (const ym of yms) {
    if (k === "group") { const g = (m.budgetGroups || []).find((x) => x.id === v); if (g) out.push(...C.groupEntries(S, ym, g).map((x) => x.e)); continue; }
    for (const e of C.entriesOf(S, ym)) {
      const ex = C.reportExcluded(m, e);
      if (k === "income" && e.type === "income" && !ex) out.push(e);
      else if (k === "consume" && e.type === "expense" && e.section !== "saving" && !ex) out.push(e);
      else if (k === "saving" && ((e.type === "expense" && e.section === "saving" && !ex) || (e.type === "transfer" && C.isSavingsKind(accs[e.toId]) && !C.isSavingsKind(accs[e.fromId])))) out.push(e);
      else if (k === "major" && e.type === "expense" && e.section !== "saving" && !ex && (e.major || "미분류") === v) out.push(e);
      else if (k === "method" && e.type === "expense" && e.methodId === v) out.push(e);
      else if (k === "day" && e.date === v) out.push(e);
      else if (k === "all" && !ex && (e.type === "income" || e.type === "expense" || (e.type === "transfer" && C.isSavingsKind(accs[e.toId]) && !C.isSavingsKind(accs[e.fromId])))) out.push(e);
    }
  }
  return out;
}
const yearYms = (y) => Array.from({ length: 12 }, (_, i) => `${y}-${String(i + 1).padStart(2, "0")}`);
const showAttr = (kind, yms, title) => `data-act="showEntries" data-k="${esc(kind)}" data-yms="${yms.join(",")}" data-title="${esc(title)}"`;
function entriesListModal(title, entries, noTotal = false, gross = false) {
  const amt = (e) => (e.type === "expense" && !gross ? C.consume(e) : Number(e.amount) || 0);
  ui.listOpen = null;
  openModal(`<h3>${esc(title)} <button class="btn sm ghost" data-act="close">닫기</button></h3>
  ${entries.length ? `<table class="tbl"><tbody>${C.sortByDate(entries).map((e) => { const k = C.entryOwnerKey(M(), e); const on = k === "common" ? "공용" : (M().members.find((m) => m.id === k) || {}).name;
    return `<tr class="click" data-act="editEntry" data-ym="${e.date.slice(0, 7)}" data-id="${e.id}"><td>${esc(e.date)}</td><td>${ownerChip(on)}</td><td>${esc(e.memo || e.minor)}</td><td class="muted">${esc(e.minor || "")}</td><td class="num">${won(amt(e))}${e.discount && e.type === "expense" ? `<div class="muted" style="font-size:11px">할인 ${won(e.discount)}</div>` : ""}</td></tr>`; }).join("")}</tbody></table>
  <p class="muted" style="margin-top:8px">${entries.length}건${noTotal ? "" : ` · 합계 ${won(entries.reduce((t, e) => t + amt(e), 0))}원`} · 줄을 누르면 수정할 수 있어요.</p>` : `<div class="empty">내역이 없어요</div>`}`, true);
}

// ───────────────────────── 계좌·적금 ─────────────────────────
// 계좌 정렬: 기본 = 구분 > 종류 > 은행 > 이름 (가나다). 만료·사용 안 함은 항상 맨 뒤.
// 머리글을 눌러 바꾼 정렬은 이 화면에만 적용되고 저장되지 않아요 (새로고침하면 기본으로).
const isExpired = (a) => a.active === false || (a.kind === "적금" && ["만기", "해지"].includes((a.savings || {}).status));
const ko = (x, y) => String(x ?? "").localeCompare(String(y ?? ""), "ko");
const ACC_SORT_DEFAULT = ["owner", "kind", "bank", "name"];
function sortAccounts(list, sort, valOf) {
  const val = (a, k) => (valOf && valOf[k] ? valOf[k](a) : k === "name" ? stripOwner(a.name) : a[k]); // 이름은 (준희) 같은 앞머리 빼고 비교
  const cmp = (a, b, k) => { const x = val(a, k), y = val(b, k); return typeof x === "number" || typeof y === "number" ? (Number(x) || 0) - (Number(y) || 0) : ko(x, y); };
  return list.slice().sort((a, b) => (isExpired(a) - isExpired(b))
    || (sort ? cmp(a, b, sort.key) * (sort.dir === "desc" ? -1 : 1) : 0)
    || ACC_SORT_DEFAULT.reduce((r, k) => r || cmp(a, b, k), 0));
}
const sortTh = (table, key, label, num) => { const st = ui.sorts && ui.sorts[table], on = st && st.key === key;
  return `<th class="sortable ${num ? "num" : ""} ${on ? "on" : ""}" data-act="sortBy" data-t="${table}" data-k="${key}" title="눌러서 정렬 (나만 보기, 저장 안 됨)">${label}${on ? (st.dir === "desc" ? " ▼" : " ▲") : ""}</th>`; };
function assets() {
  const as = C.assetSummary(S);
  const accs = C.accountsList(M());
  const balOf = Object.fromEntries(as.list.map((a) => [a.id, a.balance]));
  ui.sorts = ui.sorts || {};
  const aw = ui.assetOwner || "", mine = (a) => !aw || ownerKeyOfName(a.owner) === aw;
  const normal = sortAccounts(accs.filter((a) => a.kind !== "적금" && mine(a)), ui.sorts.acc, { balance: (a) => balOf[a.id] ?? 0, opening: (a) => Number(a.opening) || 0 });
  const savOf = (a) => C.savingsInfo(S, a);
  const savings = sortAccounts(accs.filter((a) => a.kind === "적금" && mine(a)), ui.sorts.sav, { balance: (a) => savOf(a).balance, end: (a) => (a.savings || {}).end || "9999", monthly: (a) => Number((a.savings || {}).monthly) || 0 });
  const awName = aw ? (ownerKeys().find((o) => o.key === aw) || {}).name : "";
  return `<h2 class="page">계좌별 잔액 <span class="spacer"></span>${ownerFilter("assetOwner", aw)}</h2>
  ${aw ? `<p class="muted" style="margin:-4px 0 10px"><b>${esc(awName)}</b> 계좌·적금만 보는 중이에요. 위 요약 카드는 우리 집 전체 금액이에요.</p>` : ""}
  <div class="grid g4">${kpi("사용 가능한 현금", as.cash, "입출금 합계", "t-sky")}${kpi("적금·예금", as.savings, "", "t-lav")}${kpi("투자", as.invest, "", "t-peach")}${kpi("합계", as.total, owners().map((o) => `${o} ${won(as.byOwner[o] || 0)}`).join(" · ") + (as.other ? ` · 기타 자산 ${won(as.other)} 별도` : ""), "t-mint")}</div>
  <div class="card" style="margin-top:14px"><h3>입출금·투자·기타 자산 계좌 <button class="btn sm" data-act="editAccount" data-new="1">+ 계좌 추가</button></h3>
  <div class="mlist only-m"><div class="sav-sort" style="margin:0 0 6px"><span class="muted">정렬</span><select data-sortsel="acc" title="나만 보기, 저장 안 됨">${opt([["", "기본 (구분 › 종류 › 은행)"], ["owner", "구분"], ["kind", "종류"], ["bank", "은행"], ["name", "계좌명"], ["balance:desc", "잔액 많은 순"], ["balance", "잔액 적은 순"]], ui.sorts.acc ? ui.sorts.acc.key + (ui.sorts.acc.dir === "desc" ? ":desc" : "") : "")}</select></div>
  ${normal.map((a) => `<div class="mrow acc click ${isExpired(a) ? "expired" : ""}" data-act="editAccount" data-id="${a.id}"><div class="mm"><div class="mt">${ownerChip(a.owner)} ${esc(a.name)}</div><div class="ms">${[a.kind, a.bank, a.purpose].filter(Boolean).map(esc).join(" · ")}</div></div>
    <div class="ma"><b class="${(balOf[a.id] ?? 0) < 0 ? "neg" : ""}">${a.active === false ? "사용 안 함" : won(balOf[a.id])}</b><div class="mu"><button class="btn sm ghost" data-act="history" data-id="${a.id}">내역</button></div></div></div>`).join("")}</div>
  <div class="tbl-wrap only-pc"><table class="tbl"><thead><tr>${sortTh("acc", "owner", "구분")}${sortTh("acc", "kind", "종류")}${sortTh("acc", "bank", "은행")}${sortTh("acc", "name", "계좌명")}${sortTh("acc", "purpose", "용도")}${sortTh("acc", "note", "비고")}${sortTh("acc", "opening", "기초잔액 (기준월)", true)}${sortTh("acc", "balance", "현재 잔액", true)}<th>${ui.sorts.acc ? `<button class="btn sm ghost" data-act="sortReset" data-t="acc">기본 정렬</button>` : ""}</th></tr></thead><tbody>
  ${normal.map((a) => `<tr class="click ${isExpired(a) ? "expired" : ""}" data-act="editAccount" data-id="${a.id}"><td>${ownerChip(a.owner)}</td><td>${esc(a.kind)}</td><td>${esc(a.bank)}</td><td><b>${esc(a.name)}</b></td><td>${esc(a.purpose)}</td><td class="muted">${esc(a.note)}</td><td class="num muted">${won(a.opening)} (${esc(a.openingMonth || "")})</td><td class="num"><b class="${(balOf[a.id] ?? 0) < 0 ? "neg" : ""}">${a.active === false ? "사용 안 함" : won(balOf[a.id])}</b></td><td><button class="btn sm ghost" data-act="history" data-id="${a.id}">내역</button></td></tr>`).join("")}
  </tbody></table></div><p class="muted">잔액 = 기초잔액 + 입금 − 출금(실지출) ± 이체. 기초잔액은 '기준월' 1일 시점의 실제 통장 잔액을 넣어주세요.<br>보증금·빌려준 돈처럼 돌려받을 돈은 종류를 '기타 자산'으로 만들어 두세요. 맡길 때와 돌려받을 때 모두 <b>이체</b>로 기록하면 수입·지출로 잡히지 않고, 현금성 자산 합계에서도 빠져요.</p></div>
  <h2 class="page">적금·예금 <button class="btn sm" data-act="editAccount" data-new="1" data-kind="적금">+ 적금 추가</button>
  <span class="sav-sort"><span class="muted">정렬</span><select data-sortsel="sav" title="나만 보기, 저장 안 됨">${opt([["", "기본 (구분 › 은행)"], ["owner", "구분"], ["bank", "은행"], ["name", "이름"], ["balance:desc", "잔액 많은 순"], ["monthly:desc", "월 납입액 많은 순"], ["end", "만기일 빠른 순"]], ui.sorts.sav ? ui.sorts.sav.key + (ui.sorts.sav.dir === "desc" ? ":desc" : "") : "")}</select></span></h2>
  <div class="grid g3">${savings.map(savingCard).join("") || `<div class="empty card">보여줄 적금이 없어요</div>`}</div>`;
}
function savingCard(a) {
  const i = C.savingsInfo(S, a), sv = a.savings || {};
  const status = sv.status || "진행";
  const tone = status === "해지" || status === "만기" ? "gray" : i.alerts.length ? "m0" : "공용";
  return `<div class="card sav ${isExpired(a) ? "expired" : ""}">
    <div class="row"><span class="chip ${tone}">${esc(i.matured && status === "진행" ? "만기 확인" : status)}</span>${i.flex ? `<span class="chip t-sky c-sky">잔액 관리</span>` : ""}${ownerChip(a.owner)}<span class="muted">${esc(a.bank)}</span><span class="spacer"></span><button class="btn sm ghost" data-act="editAccount" data-id="${a.id}">수정</button></div>
    <div><b>${esc(a.name)}</b><div class="muted">${esc(a.note || a.purpose || "")}</div></div>
    <div class="big">${won(i.balance)}<span class="muted">원</span></div>
    ${i.flex ? `<div class="kv"><span>기준 이후 넣은 돈</span><span class="pos">+${won(i.inflow)}</span><span>꺼낸 돈</span><span class="neg">−${won(i.outflow)}</span></div>
    <div class="row muted" style="margin-top:2px"><span>최근 입출금</span><span class="spacer"></span><button class="btn sm ghost" data-act="history" data-id="${a.id}">내역 전체 →</button></div>
    ${i.moves.length ? `<table class="tbl" style="font-size:13px"><tbody>${i.moves.slice(-4).reverse().map((m) => `<tr class="click" data-act="editEntry" data-ym="${m.ym}" data-id="${m.e.id}"><td>${md(m.date)}</td><td>${esc(m.label)}</td><td class="num ${m.sign > 0 ? "pos" : "neg"}">${m.sign > 0 ? "+" : "−"}${won(m.amount)}</td></tr>`).join("")}</tbody></table>` : `<div class="muted">기준월 이후 입출금 기록이 없어요</div>`}
    <div class="row"><button class="btn sm" data-act="payDeposit" data-id="${a.id}" data-ym="${C.todayStr().slice(0, 7)}" data-amt="${sv.monthly || 0}" data-today="1">+ 넣기</button><button class="btn sm" data-act="flexOut" data-id="${a.id}">− 통장으로 꺼내기</button><button class="btn sm" data-act="flexSpend" data-id="${a.id}">− 여기서 바로 지출</button></div>`
    : i.total ? `${bar(i.elapsed / i.total)}<div class="muted">${i.elapsed}/${i.total}개월 (${i.term}) · 남은 ${i.remain}개월</div>` : `<div class="muted">자유 납입</div>`}
    <div class="kv"><span>월 납입액</span><span>${won(sv.monthly)}원 · 매월 ${esc(sv.payDay || "-")}일</span>${sv.rate ? `<span>이율</span><span>${pct(sv.rate)} ${esc(sv.method || "")} · 과세 ${pct(sv.tax)}</span>` : ""}
    <span>기간</span><span>${esc(sv.start || "")} ~ ${esc(sv.end || "자유")}</span>${i.expected ? `<span>만기 예상 수령액</span><span>${won(i.expected)}원 (세후이자 ${won(i.afterTax)})</span>` : ""}</div>
    ${i.alerts.slice(-3).map((x) => `<div class="alert" style="margin:0">${Number(x.ym.slice(5))}월 ${won(x.need)}원 납입 기록 없음<span class="spacer"></span><button class="btn sm" data-act="payDeposit" data-id="${a.id}" data-ym="${x.ym}" data-amt="${x.need}">기록</button></div>`).join("")}
    ${i.alerts.length > 3 ? `<div class="muted">외 ${i.alerts.length - 3}건 더</div>` : ""}
    <div class="row">${status !== "만기" && status !== "해지" ? `<button class="btn sm ${i.matured ? "" : "ghost"}" data-act="closeSav" data-id="${a.id}">만기·해지 처리</button>` : ""}<span class="spacer"></span>${i.flex ? "" : `<button class="btn sm ghost" data-act="history" data-id="${a.id}">입출금 내역</button>`}</div>
  </div>`;
}

// ───────────────────────── 카드·연말정산 ─────────────────────────
function cards() {
  const ym = ui.ym, year = ym.slice(0, 4), co = ui.cardOwner || "";
  const rows = C.cardPerformance(S, ym).filter((c) => !co || ownerKeyOfName(c.owner) === co);
  const mem = M().members.filter((m) => !co || m.id === co);
  return `<h2 class="page">${ymLabel(ym)} 카드별 실적 <span class="spacer"></span>${ownerFilter("cardOwner", co)}</h2>
  <div class="card"><div class="tbl-wrap"><table class="tbl"><thead><tr><th>결제수단</th><th>구분</th><th>유형</th><th>결제 계좌</th><th class="num">실적 (결제금액)</th><th class="num">미지급</th><th class="num">실적 목표</th><th style="width:16%">달성률</th><th class="num">목표 대비</th><th></th></tr></thead><tbody>
  ${rows.map((c) => `<tr><td><b>${esc(c.name)}</b></td><td>${ownerChip(c.owner)}</td><td>${MTYPES[c.type] || c.type}</td><td>${esc(accName(c.accountId))}</td><td class="num">${won(c.spent)}</td><td class="num c-peach">${c.unpaid ? won(c.unpaid) : ""}</td><td class="num">${c.target ? won(c.target) : "—"}</td><td>${c.target ? bar(c.spent / c.target, c.spent >= c.target ? "ok" : "") : ""}</td><td class="num ${c.target && c.gap < 0 ? "neg" : "pos"}">${c.target ? wonS(c.gap) : ""}</td>
  <td>${c.unpaid ? `<button class="btn sm" data-act="clearMethod" data-id="${c.id}">미지급 모두 결제완료</button>` : ""}</td></tr>`).join("")}
  </tbody></table></div><p class="muted">'결제완료'를 누르면 미지급이 0이 되고, 그만큼 결제 계좌 잔액에서 빠져요. 실적 목표·결제 계좌는 설정 > 결제수단에서 바꿀 수 있어요.</p></div>
  <h2 class="page">${year}년 연말정산 (사람별)</h2>
  <div class="grid g2">${mem.map((m) => taxCard(year, m)).join("") || `<div class="empty card">연말정산은 사람별로 계산해요. 공용은 해당 없어요.</div>`}</div>
  <p class="muted">2026년 귀속 기준으로 만든 참고용 계산이에요. 공제율: 신용 15%, 체크·현금영수증 30%, 도서·공연 등 30%(총급여 7천만 원 이하), 대중교통 40%. 기본 한도는 300만 원(총급여 7천만 원 초과 시 250만 원)이고, 추가 한도가 따로 있어요. 문턱인 총급여의 25%는 신용카드 사용분부터 채워요. 자녀 수에 따른 한도 증가와 전통시장 공제는 반영하지 않았어요. 정확한 금액은 홈택스 연말정산 미리보기로 확인해 주세요.</p>`;
}
function taxCard(year, m) {
  const u = C.taxUsage(S, year, m.name), salary = ((M().tax || {}).salary || {})[m.id] || 0;
  const d = C.taxDeduction(u, salary);
  return `<div class="card"><h3>${ownerChip(m.name)} 연간 사용액 <span class="muted">${year}년</span></h3>
  <div class="kv"><span>신용카드</span><span>${won(u.credit)}</span><span>체크카드</span><span>${won(u.debit)}</span><span>현금영수증</span><span>${won(u.cash)}</span>
  <span>대중교통</span><span>${won(u.transit)}</span><span>도서·공연·영화</span><span>${won(u.culture)}</span><span>공제 제외 (관리비·통신비 등)</span><span>${won(u.excluded)}</span><span>계좌이체·포인트</span><span>${won(u.other)}</span></div>
  <div class="field" style="margin-top:12px"><label>${esc(m.name)} 총급여 (연, 세전)</label><input inputmode="numeric" data-keep="sal-${m.id}" data-change="salary" data-id="${m.id}" value="${salary ? won(salary) : ""}" placeholder="예: 48,000,000"></div>
  ${d ? `<div class="kv" style="margin-top:6px"><span>공제 대상 사용액</span><span>${won(d.totalUse)}</span><span>문턱 (총급여 25%)</span><span>${won(d.threshold)}</span>
  ${d.short > 0 ? `<span>문턱까지 남은 금액</span><span class="neg">${won(d.short)}</span>` : ""}
  <span>기본 공제 (한도 ${won(d.basicLimit)})</span><span>${won(d.basic)}</span><span>추가 공제 (교통·문화)</span><span>${won(d.extra)}</span>
  <span><b>소득공제 예상액</b></span><span><b class="c-lav">${won(d.total)}원</b></span></div>
  <p class="muted">${d.short > 0 ? "아직 문턱을 넘지 않았어요. 문턱까지는 혜택 좋은 신용카드를 쓰는 게 유리해요." : "문턱을 넘었어요. 이제부터는 공제율이 높은 체크카드·현금영수증이 유리해요."}</p>` : `<p class="muted">총급여를 입력하면 공제 예상액을 계산해요.</p>`}</div>`;
}

// ───────────────────────── 연간 리포트 ─────────────────────────
// 연도별 리포트: 몇 년치를 볼지는 이 기기에만 저장 (다른 사람 화면엔 영향 없음)
const YEARS_KEY = "gagyebu-report-years";
function reportYears() { try { const v = Number(localStorage.getItem(YEARS_KEY)); return [3, 5, 7, 10].includes(v) ? v : 5; } catch (e) { return 5; } }
function yearTotals(year) {
  const y = C.yearly(S, String(year)), t = { year, income: 0, consume: 0, saving: 0, months: 0 };
  y.sums.forEach((m, i) => { const has = C.entriesOf(S, y.months[i]).length > 0; if (has) t.months++;
    t.income += m.income || 0; t.consume += m.consume || 0; t.saving += m.savingTotal || 0; });
  t.left = t.income - t.consume - t.saving;   // 저축하고도 남은 돈
  t.growth = t.income - t.consume;            // 우리 돈이 늘어난 양 = 저축 + 남은 돈
  t.rate = t.income ? t.saving / t.income : 0;
  return t;
}
function multiYearView() {
  const end = Number(ui.ym.slice(0, 4)), n = reportYears();
  const rows = Array.from({ length: n }, (_, i) => yearTotals(end - n + 1 + i));
  let cum = 0; rows.forEach((r, i) => { cum += r.growth; r.cum = cum; r.prev = i ? rows[i - 1] : null; });
  const withData = rows.filter((r) => r.months);
  const max = Math.max(1, ...rows.map((r) => Math.max(r.income, r.consume + r.saving)));
  const minCum = Math.min(0, ...rows.map((r) => r.cum)), maxCum = Math.max(1, ...rows.map((r) => r.cum));
  const W = 680, H = 200, slot = (W - 40) / n, bw = Math.min(34, slot / 3);
  const cy = (v) => 10 + (H - 10) * (1 - (v - minCum) / (maxCum - minCum || 1));
  const pts = rows.map((r, i) => [40 + slot * i + slot / 2, cy(r.cum)]);
  const chart = `<svg viewBox="0 0 ${W} ${H + 30}" width="100%" role="img" aria-label="연도별 수입·소비·저축과 누적 증가">
    ${rows.map((r, i) => { const x = 40 + slot * i + slot / 2 - bw - 2; const hi = (Math.max(0, r.income) / max) * H, hc = (Math.max(0, r.consume) / max) * H, hs = (Math.max(0, r.saving) / max) * H;
      const yms = yearYms(r.year);
      return `<rect class="hit pad" ${showAttr("income", yms, `${r.year}년 수입`)} x="${x - 4}" y="0" width="${bw + 6}" height="${H}" fill="transparent"/><rect class="hit pad" ${showAttr("consume", yms, `${r.year}년 소비`)} x="${x + bw + 2}" y="0" width="${bw + 8}" height="${H}" fill="transparent"/>
      <rect class="hit" ${showAttr("income", yms, `${r.year}년 수입`)} x="${x}" y="${H - hi}" width="${bw}" height="${hi}" rx="4" fill="#A8E0BF"><title>${r.year}년 수입 ${won(r.income)} (눌러서 내역 보기)</title></rect>
      <rect class="hit" ${showAttr("saving", yms, `${r.year}년 저축`)} x="${x + bw + 4}" y="${H - hc - hs}" width="${bw}" height="${hs}" rx="4" fill="#C9B6EF"><title>저축 ${won(r.saving)} (눌러서 내역 보기)</title></rect>
      <rect class="hit" ${showAttr("consume", yms, `${r.year}년 소비`)} x="${x + bw + 4}" y="${H - hc}" width="${bw}" height="${hc}" rx="4" fill="#F7B9CC"><title>소비 ${won(r.consume)} (눌러서 내역 보기)</title></rect>
      <text x="${x + bw + 2}" y="${H + 20}" font-size="14" text-anchor="middle" fill="#7C7A90">${r.year}</text>`; }).join("")}
    <polyline points="${pts.map((p) => p.join(",")).join(" ")}" fill="none" stroke="#7A62B8" stroke-width="2.5" stroke-linejoin="round"/>
    ${pts.map((p, i) => `<circle cx="${p[0]}" cy="${p[1]}" r="4" fill="#fff" stroke="#7A62B8" stroke-width="2"><title>${rows[i].year}년까지 누적 증가 ${won(rows[i].cum)}</title></circle>`).join("")}
  </svg><div class="row muted" style="flex-wrap:wrap;gap:12px">${[["#A8E0BF", "수입"], ["#F7B9CC", "소비"], ["#C9B6EF", "저축"], ["#7A62B8", "누적 증가 (선)"]].map(([c, t]) => `<span><i style="display:inline-block;width:10px;height:10px;background:${c};border-radius:3px"></i> ${t}</span>`).join("")}</div>`;
  const yoy = (r, k) => (r.prev && r.prev.months && r.months ? `<div class="yoy ${r[k] - r.prev[k] >= 0 ? "pos" : "neg"}">${wonS(r[k] - r.prev[k])}</div>` : "");
  const tot = withData.reduce((t, r) => ({ income: t.income + r.income, consume: t.consume + r.consume, saving: t.saving + r.saving, growth: t.growth + r.growth }), { income: 0, consume: 0, saving: 0, growth: 0 });
  const avg = withData.length ? tot.growth / withData.length : 0;
  return `<div class="grid g4">${kpi(`${n}년 동안 늘어난 돈`, tot.growth, `수입 − 소비 (저축 포함)`, "t-lav")}${kpi("한 해 평균 증가", Math.round(avg), `기록 있는 ${withData.length}년 기준`, "t-mint")}
    ${kpi(`${n}년 총수입`, tot.income, "", "t-sky")}${kpi(`${n}년 총소비`, tot.consume, `저축 ${won(tot.saving)}원 별도`, "t-pink")}</div>
  <div class="card" style="margin-top:14px"><h3>연도별 흐름</h3>${chart}</div>
  <div class="card" style="margin-top:14px"><h3>연도별 결산 <span class="muted">전년 대비는 작은 글씨</span></h3><div class="tbl-wrap"><table class="tbl yrs"><thead><tr><th>연도</th><th class="num">총수입</th><th class="num">총소비</th><th class="num">저축</th><th class="num">남은 돈</th><th class="num">늘어난 돈</th><th class="num">누적</th><th class="num">저축률</th></tr></thead><tbody>
  ${rows.map((r) => r.months ? `<tr><td><b>${r.year}년</b>${r.months < 12 ? ` <span class="muted">(${r.months}개월 기록)</span>` : ""}</td>
    <td class="num">${won(r.income)}${yoy(r, "income")}</td><td class="num">${won(r.consume)}${yoy(r, "consume")}</td><td class="num">${won(r.saving)}${yoy(r, "saving")}</td>
    <td class="num ${r.left < 0 ? "neg" : ""}">${won(r.left)}</td><td class="num"><b class="${r.growth < 0 ? "neg" : "pos"}">${won(r.growth)}</b>${yoy(r, "growth")}</td><td class="num">${won(r.cum)}</td><td class="num">${r.income ? pct(r.rate) : ""}</td></tr>`
    : `<tr class="expired"><td><b>${r.year}년</b></td><td class="span" colspan="7"><span class="muted">기록 없음</span></td></tr>`).join("")}
  </tbody></table></div>
  <p class="muted">늘어난 돈 = 그해 총수입 − 총소비예요. 저축(적금 납입 등)은 우리 돈이 다른 통장으로 옮겨간 것이라 늘어난 돈에 포함돼요. 누적은 화면에 보이는 첫해부터 더한 값이에요.</p></div>`;
}
function yearlyView() {
  const tabs = `<div class="row" style="flex-wrap:wrap;gap:8px;margin:18px 0 6px"><div class="seg">${[["month", `${ui.ym.slice(0, 4)}년 월별`], ["years", "연도별"]].map(([k, t]) => `<button class="${(ui.yearTab || "month") === k ? "on" : ""}" data-act="yearTab" data-k="${k}">${t}</button>`).join("")}</div>
    ${ui.yearTab === "years" ? `<span class="spacer"></span><label class="sav-sort"><span class="muted">기간</span><select data-yearsel="1" title="이 기기에만 저장돼요">${opt([3, 5, 7, 10].map((v) => [v, `최근 ${v}년`]), reportYears())}</select></label>` : ""}</div>`;
  if (ui.yearTab === "years") return `<h2 class="page">${Number(ui.ym.slice(0, 4)) - reportYears() + 1}~${ui.ym.slice(0, 4)}년 연도별 리포트</h2>${tabs}${multiYearView()}`;
  return yearlyMonthView(tabs);
}
function yearlyMonthView(tabs) {
  const year = ui.ym.slice(0, 4), y = C.yearly(S, year);
  const max = Math.max(1, ...y.sums.map((s) => Math.max(s.income, s.consume + s.savingTotal)));
  const W = 680, H = 200, bw = 20;
  const chart = `<svg viewBox="0 0 ${W} ${H + 30}" width="100%" role="img" aria-label="월별 수입과 지출">
    ${y.sums.map((s, i) => { const x = 30 + i * 54; const hi = (Math.max(0, s.income) / max) * H, hc = (Math.max(0, s.consume) / max) * H, hs = (Math.max(0, s.savingTotal) / max) * H;
      const ym = y.months[i], lb = `${year}년 ${i + 1}월`;
      return `<rect class="hit pad" ${showAttr("income", [ym], `${lb} 수입`)} x="${x - 3}" y="0" width="${bw + 4}" height="${H}" fill="transparent"/><rect class="hit pad" ${showAttr("consume", [ym], `${lb} 소비`)} x="${x + bw + 1}" y="0" width="${bw + 6}" height="${H}" fill="transparent"/>
      <rect class="hit" ${showAttr("income", [ym], `${lb} 수입`)} x="${x}" y="${H - hi}" width="${bw}" height="${hi}" rx="4" fill="#A8E0BF"><title>${i + 1}월 수입 ${won(s.income)} (눌러서 내역 보기)</title></rect>
      <rect class="hit" ${showAttr("saving", [ym], `${lb} 저축`)} x="${x + bw + 3}" y="${H - hc - hs}" width="${bw}" height="${hs}" rx="4" fill="#C9B6EF"><title>저축 ${won(s.savingTotal)} (눌러서 내역 보기)</title></rect>
      <rect class="hit" ${showAttr("consume", [ym], `${lb} 소비`)} x="${x + bw + 3}" y="${H - hc}" width="${bw}" height="${hc}" rx="4" fill="#F7B9CC"><title>소비 ${won(s.consume)} (눌러서 내역 보기)</title></rect>
      <text x="${x + bw}" y="${H + 18}" font-size="12" text-anchor="middle" fill="#7C7A90">${i + 1}월</text>`; }).join("")}
  </svg><div class="row muted"><span><i style="display:inline-block;width:10px;height:10px;background:#A8E0BF;border-radius:3px"></i> 수입</span><span><i style="display:inline-block;width:10px;height:10px;background:#F7B9CC;border-radius:3px"></i> 소비</span><span><i style="display:inline-block;width:10px;height:10px;background:#C9B6EF;border-radius:3px"></i> 저축</span></div>`;
  const row = (label, vals, cls = "", kind = "") => `<tr class="${cls}"><td>${esc(label)}</td>${vals.map((v, i) => `<td class="num${kind && v ? " hitc" : ""}" ${kind && v ? showAttr(kind, [y.months[i]], `${year}년 ${i + 1}월 · ${label}`) : ""}>${v ? won(v) : ""}</td>`).join("")}<td class="num"><b>${won(vals.reduce((a, b) => a + b, 0))}</b></td></tr>`;
  const head = `<thead><tr><th></th>${y.months.map((m) => `<th class="num">${Number(m.slice(5))}월</th>`).join("")}<th class="num">합계</th></tr></thead>`;
  return `<h2 class="page">${year}년 연간 리포트</h2>${tabs}
  <div class="card">${chart}</div>
  <div class="card" style="margin-top:14px"><h3>월별 결산</h3><div class="tbl-wrap"><table class="tbl">${head}<tbody>
  ${row("수입", y.sums.map((s) => s.income), "grp", "income")}${row("소비", y.sums.map((s) => s.consume), "", "consume")}${row("저축", y.sums.map((s) => s.savingTotal), "", "saving")}${row("남은 돈", y.sums.map((s) => s.left), "grp")}
  <tr><td>저축률</td>${y.sums.map((s) => `<td class="num">${s.income ? pct(s.savingRate) : ""}</td>`).join("")}<td></td></tr></tbody></table></div></div>
  <div class="card" style="margin-top:14px"><h3>항목별 소비</h3><div class="tbl-wrap"><table class="tbl">${head}<tbody>${y.byMajor.map((r) => row(r.name, r.vals, "", "major:" + r.name)).join("")}</tbody></table></div></div>
  <div class="card" style="margin-top:14px"><h3>항목별 수입</h3><div class="tbl-wrap"><table class="tbl">${head}<tbody>${Object.entries(y.incomeBy).map(([k, v]) => row(k, v)).join("") || `<tr><td colspan="14" class="empty">기록 없음</td></tr>`}</tbody></table></div></div>
  <div class="card" style="margin-top:14px"><h3>결제수단별 지출</h3><div class="tbl-wrap"><table class="tbl">${head}<tbody>${Object.entries(y.methodBy).map(([k, v]) => row(meth(k) ? meth(k).name : k, v, "", "method:" + k)).join("") || `<tr><td colspan="14" class="empty">기록 없음</td></tr>`}</tbody></table></div></div>`;
}

// ───────────────────────── 설정 ─────────────────────────
function settings() {
  const m = M(), g = m.goals || {}, t = m.tax || {};
  const accOpts = [["", "(없음)"], ...C.accountsList(m).filter((a) => a.kind !== "적금").map((a) => [a.id, a.name])];
  return `<h2 class="page">설정</h2>
  <div class="card acct"><div class="acct-who"><b>${esc(user.displayName || "")}</b><span class="muted">${esc(user.email || "")}</span></div>
    <span class="spacer"></span><button class="btn" data-act="openColors">🎨 색상 설정</button>${isDemo ? `<button class="btn ghost" data-act="resetDemo">데모 초기화</button>` : `<button class="btn ghost" data-act="logout">로그아웃</button>`}</div>
  <details class="set" ${setOpen("members")}><summary>가구원과 목표</summary>
    <div class="form">${m.members.map((x, i) => `<div class="field"><label>가구원 ${i + 1} 이름</label><input data-change="memberName" data-i="${i}" value="${esc(x.name)}"></div>`).join("")}
    <div class="field"><label>월 목표 저축액</label><input inputmode="numeric" data-change="goalNum" data-k="monthlySaving" value="${won(g.monthlySaving)}"></div>
    <div class="field"><label>월 목표 저축률 (%)</label><input inputmode="decimal" data-change="goalRate" value="${Math.round((g.savingRate || 0) * 100)}"></div>
    <div class="field full"><label>리포트에서 뺄 기록 (소분류·대분류 이름이나 내용에 들어간 단어, 쉼표로 구분)</label><input data-change="reportExclude" value="${esc(C.reportExcludeKeys(m).join(", "))}" placeholder="예: 이월, 보증금, 페이머니 충전"><div class="help">여기 해당하는 수입·지출은 대시보드·월별 요약·연간·연도별 리포트·무지출 달력에서 빠져요. 계좌 잔액에는 그대로 반영돼요.</div></div>
    <div class="field full"><label>올해 재무 목표 (한 줄에 하나)</label><textarea class="note" data-change="goalList" data-k="yearly">${esc((g.yearly || []).join("\n"))}</textarea></div>
    <div class="field full"><label>재무 일정 (한 줄에 하나)</label><textarea class="note" data-change="goalList" data-k="schedule">${esc((g.schedule || []).join("\n"))}</textarea></div></div>
    <p class="muted">가구원 이름을 바꾸면 '(이름)급여' 같은 수입 소분류와 결제수단의 구분도 같은 이름으로 맞춰주세요.</p>
  </details>
  <details class="set" ${setOpen("methods")}><summary>결제수단 (구분) · 카드 실적 목표</summary>
    <div class="tbl-wrap"><div class="row" style="margin-bottom:8px"><label class="check"><input type="checkbox" data-change="selAllMethods" ${ui.selMethods.size && ui.selMethods.size === C.methodsList(m).length ? "checked" : ""}> 전체 선택</label>
    <button class="btn sm danger" data-act="delMethods" ${ui.selMethods.size ? "" : "disabled"}>선택 삭제${ui.selMethods.size ? ` (${ui.selMethods.size})` : ""}</button>
    <button class="btn sm" data-act="offMethods" ${ui.selMethods.size ? "" : "disabled"}>선택한 것 사용 안 함</button>
    <span class="muted">기록에 쓰인 결제수단은 삭제 대신 '사용 안 함'으로 두면 목록에서 숨겨지고 지난 기록은 그대로 남아요.</span></div>
    <table class="tbl"><thead><tr><th></th><th>이름</th><th>구분</th><th>유형</th><th>결제 계좌</th><th class="num">월 실적 목표</th><th>사용</th><th></th></tr></thead><tbody data-sort="methods">
    ${C.methodsList(m).map((x) => `<tr data-sid="${x.id}" style="${x.active === false ? "opacity:.5" : ""}"><td class="dh"><span class="drag-h" title="끌어서 순서 바꾸기" aria-label="순서 바꾸기">⠿</span><input type="checkbox" data-change="selMethod" data-id="${x.id}" ${ui.selMethods.has(x.id) ? "checked" : ""} aria-label="선택"></td><td><div class="row" style="flex-wrap:nowrap;gap:4px">${x.owner && x.owner !== "공용" ? `<span class="chip ${ownerCls(x.owner)}">(${esc(x.owner)})</span>` : ""}<input class="cell name" data-change="method" data-id="${x.id}" data-k="name" value="${esc(stripOwner(x.name))}" placeholder="예: 현대 신용"></div></td>
    <td><select data-change="method" data-id="${x.id}" data-k="owner">${opt(owners().map((o) => [o, o]), x.owner)}</select></td>
    <td><select data-change="method" data-id="${x.id}" data-k="type">${opt(Object.entries(MTYPES), x.type)}</select></td>
    <td><select data-change="method" data-id="${x.id}" data-k="accountId">${opt(accOpts, x.accountId)}</select></td>
    <td class="num"><input class="cell" inputmode="numeric" data-change="method" data-id="${x.id}" data-k="target" value="${x.target ? won(x.target) : ""}"></td>
    <td><input type="checkbox" data-change="method" data-id="${x.id}" data-k="active" ${x.active !== false ? "checked" : ""}></td>
    <td><button class="btn sm ghost" data-act="delMethod" data-id="${x.id}" aria-label="삭제" title="삭제">✕</button></td></tr>`).join("")}
    </tbody></table></div><div class="row" style="margin-top:8px"><button class="btn sm" data-act="addMethod">+ 결제수단 추가</button><span class="muted">이름 앞의 (준희)·(창민)은 구분에 맞춰 자동으로 붙어요. 결제 계좌를 정해두면 지출 입력 때 자동으로 채워져요.</span></div>
  </details>
  <details class="set" ${setOpen("banks")}><summary>은행 목록</summary>
    <p class="muted">계좌를 추가·수정할 때 고르는 은행이에요. 지운 은행을 쓰던 계좌는 이름이 그대로 남아요.</p>
    <div class="row chips-sort" data-sort="banks" style="flex-wrap:wrap;gap:6px">${bankList().map((b, i) => `<span class="chip gray bank-chip" data-sid="${i}"><span class="drag-h" title="끌어서 순서 바꾸기" aria-label="순서 바꾸기">⠿</span>${esc(b)}<button class="x" data-act="delBank" data-i="${i}" aria-label="${esc(b)} 삭제">✕</button></span>`).join("")}</div>
    <div class="row" style="margin-top:10px;gap:6px"><input class="bank-new" data-keep="bank-new" placeholder="새 은행 이름" style="max-width:200px;padding:7px 10px;border:1px solid var(--line);border-radius:10px"><button class="btn sm" data-act="addBank">+ 추가</button></div>
  </details>
  <details class="set" ${setOpen("cats")}><summary>분류 (대분류·소분류)</summary>
    <p class="muted">소분류는 쉼표(,)로 구분해요. 기본 구분은 지출 입력 시 처음 선택되는 값이에요.</p>
    <div class="field"><label>수입 소분류 <button class="btn sm ghost" data-act="editSubs" data-i="inc">${ui.editSubs === "inc" ? "칩으로 보기" : "✎ 글자로 편집"}</button></label>
      ${ui.editSubs === "inc" ? `<textarea class="note" data-change="incomeSubs">${esc(((m.categories.income || [])[0] || { subs: [] }).subs.join(", "))}</textarea>` : subChips("inc", ((m.categories.income || [])[0] || { subs: [] }).subs)}</div>
    <div class="tbl-wrap"><table class="tbl cats"><thead><tr><th>지출 대분류</th><th>기본 구분</th><th>소분류 <span class="muted" style="font-weight:400">끌어서 순서 변경</span></th><th></th></tr></thead><tbody data-sort="cats">
    ${m.categories.expense.map((c, i) => `<tr data-sid="${i}"><td class="dh"><span class="drag-h" title="끌어서 순서 바꾸기" aria-label="순서 바꾸기">⠿</span><input class="cell name" data-change="cat" data-i="${i}" data-k="name" value="${esc(c.name)}"></td>
    <td><select data-change="cat" data-i="${i}" data-k="section">${opt(Object.entries(SECTIONS), c.section)}</select></td>
    <td class="subs-cell">${ui.editSubs === String(i) ? `<input class="cell name" style="width:100%" data-change="cat" data-i="${i}" data-k="subs" value="${esc(c.subs.join(", "))}">` : subChips(String(i), c.subs)}
      <button class="btn sm ghost" data-act="editSubs" data-i="${i}">${ui.editSubs === String(i) ? "칩으로 보기" : "✎"}</button></td>
    <td><button class="btn sm ghost" data-act="delCat" data-i="${i}">✕</button></td></tr>`).join("")}
    </tbody></table></div><button class="btn sm" data-act="addCat" style="margin-top:8px">+ 대분류 추가</button>
  </details>
  <details class="set" ${setOpen("groups")}><summary>예산 그룹 (소비 분석 행)</summary>
    <p class="muted">기준: 대분류/소분류/결제계좌 이름/저축(저축성지출+적금·투자 이체)/없음. 값은 쉼표로 구분. '고정'에 체크한 그룹은 예산표의 고정 지출에 들어가요.</p>
    <div class="tbl-wrap"><table class="tbl"><thead><tr><th>이름</th><th>기준</th><th>값</th><th>고정</th><th class="num">기본 예산(고정 아님)</th><th></th></tr></thead><tbody data-sort="groups">
    ${(m.budgetGroups || []).map((x, i) => `<tr data-sid="${i}"><td class="dh"><span class="drag-h" title="끌어서 순서 바꾸기" aria-label="순서 바꾸기">⠿</span><input class="cell name" data-change="grp" data-i="${i}" data-k="name" value="${esc(x.name)}"></td>
    <td><select data-change="grp" data-i="${i}" data-k="field">${opt([["major", "대분류"], ["minor", "소분류"], ["account", "결제계좌"], ["saving", "저축"], ["section", "구분"], ["none", "없음"]], x.match.field)}</select></td>
    <td><input class="cell name" data-change="grp" data-i="${i}" data-k="values" value="${esc((x.match.values || []).join(", "))}"></td>
    <td><input type="checkbox" data-change="grp" data-i="${i}" data-k="fixed" ${x.fixed ? "checked" : ""}></td>
    <td class="num"><input class="cell" inputmode="numeric" data-change="grp" data-i="${i}" data-k="defaultBudget" value="${x.defaultBudget ? won(x.defaultBudget) : ""}"></td>
    <td><button class="btn sm ghost" data-act="delGrp" data-i="${i}">✕</button></td></tr>`).join("")}
    </tbody></table></div><button class="btn sm" data-act="addGrp" style="margin-top:8px">+ 그룹 추가</button>
    <div class="field" style="margin-top:12px;max-width:280px"><label>기본 변동지출 예산 (월)</label><input inputmode="numeric" data-change="defaultVar" value="${m.defaultVariableBudget ? won(m.defaultVariableBudget) : ""}"></div>
  </details>
  <details class="set" ${setOpen("bonus")}><summary>상여 공제율 표</summary>
    <p class="muted">상여금 구간별로 개인 몫(공용 통장으로 보내지 않는 금액)을 정해요. 마지막 행은 '그 이상일 때 고정 금액'이에요.</p>
    <div class="tbl-wrap"><table class="tbl"><thead><tr><th class="num">상여금 ~까지</th><th class="num">공제율(%)</th><th class="num">고정 금액</th></tr></thead><tbody>
    ${(m.bonusTable || []).map((b, i) => `<tr><td class="num">${b.upTo == null ? "그 이상" : `<input class="cell" inputmode="numeric" data-change="bonus" data-i="${i}" data-k="upTo" value="${won(b.upTo)}">`}</td><td class="num">${b.upTo == null ? "" : `<input class="cell" data-change="bonus" data-i="${i}" data-k="rate" value="${Math.round(b.rate * 100)}">`}</td><td class="num">${b.upTo == null ? `<input class="cell" inputmode="numeric" data-change="bonus" data-i="${i}" data-k="fixed" value="${won(b.fixed)}">` : ""}</td></tr>`).join("")}
    </tbody></table></div>
  </details>
  <details class="set" ${setOpen("tax")}><summary>연말정산 분류 기준</summary>
    <div class="form">
    <div class="field full"><label>대중교통(40%)으로 볼 소분류</label><input data-change="taxList" data-k="transitMinors" value="${esc((t.transitMinors || []).join(", "))}"></div>
    <div class="field full"><label>도서·공연(30%)으로 볼 소분류</label><input data-change="taxList" data-k="cultureMinors" value="${esc((t.cultureMinors || []).join(", "))}"></div>
    <div class="field full"><label>공제 제외 소분류</label><textarea class="note" data-change="taxList" data-k="excludedMinors">${esc((t.excludedMinors || []).join(", "))}</textarea></div>
    <div class="field full"><label>공제 제외 대분류</label><input data-change="taxList" data-k="excludedMajors" value="${esc((t.excludedMajors || []).join(", "))}"></div></div>
  </details>
  <details class="set" ${setOpen("data")}><summary>데이터 백업·불러오기</summary>
    <div class="row"><button class="btn" data-act="downloadTemplate">엑셀 양식 다운로드</button><label class="btn primary">엑셀에서 과거 내역 가져오기<input type="file" accept=".xlsx,.xlsm" data-change="importLedger" hidden></label>
    <span class="muted">양식은 지금 설정된 결제수단·계좌·분류로 드롭다운이 채워져요. 엑셀 가계부의 1월~12월 시트(12월 시트 형식)를 읽어 내역으로 넣어요. 넣기 전에 미리보기로 확인해요.</span></div>
    <div class="row" style="margin-top:10px"><button class="btn" data-act="exportAll">전체 백업 파일 받기 (.json)</button>
    <label class="btn ghost">초기 데이터 다시 불러오기 (마스터만 덮어쓰기)<input type="file" accept=".json" data-change="importSeed" hidden></label></div>
    <p class="muted">백업 파일에는 모든 내역이 들어 있어요. 안전한 곳에 보관하세요.</p>
  </details>`;
}

// ───────────────────────── 입력 모달 ─────────────────────────
let modal = null;
function openModal(html, wide) {
  $("#modal-root").innerHTML = `<div class="modal-bg" data-act="closeBg"><div class="modal ${wide ? "wide" : ""}" role="dialog" aria-modal="true">${html}</div></div>`;
  labelTables($("#modal-root"));
  const f = $("#modal-root input:not([type=hidden]):not([type=checkbox]), #modal-root select");
  if (f && window.innerWidth > 700) f.focus();
}
// 팝업이 열려 있는 동안 뒤 화면이 스크롤되지 않게 (아이폰 포함)
let lockY = null;
function syncScrollLock() {
  const open = !!$("#modal-root").firstElementChild;
  if (open && lockY === null) { lockY = window.scrollY; document.body.style.top = `-${lockY}px`; document.body.classList.add("modal-open"); }
  else if (!open && lockY !== null) { document.body.classList.remove("modal-open"); document.body.style.top = ""; window.scrollTo(0, lockY); lockY = null; }
}
new MutationObserver(syncScrollLock).observe(document.getElementById("modal-root"), { childList: true });
// ───────── 끌어서 순서 바꾸기 (마우스·손가락 모두) ─────────
function getSubs(key) { const m = M(); return key === "inc" ? [...(((m.categories.income || [])[0] || { subs: [] }).subs)] : [...m.categories.expense[Number(key)].subs]; }
function setSubs(key, subs) {
  if (key === "inc") return store.setMaster(["categories", "income"], [{ ...((M().categories.income || [])[0] || { name: "수입" }), subs }]);
  const c = M().categories.expense.map((x) => ({ ...x })); c[Number(key)].subs = subs; return store.setMaster(["categories", "expense"], c);
}
function applyOrder(key, sids) {
  const m = M(), byIdx = (arr) => sids.map((i) => arr[Number(i)]);
  undo.pending = { label: "순서 변경", ops: null };
  if (key === "methods") { const ms = {}; sids.forEach((id, i) => { ms[id] = { ...m.methods[id], order: i }; }); for (const [id, x] of Object.entries(m.methods)) if (!ms[id]) ms[id] = x; return run(store.setMaster(["methods"], ms), "순서를 바꿨어요"); }
  if (key === "banks") return run(store.setMaster(["banks"], byIdx(bankList())), "순서를 바꿨어요");
  if (key === "cats") return run(store.setMaster(["categories", "expense"], byIdx(m.categories.expense)), "순서를 바꿨어요");
  if (key === "groups") return run(store.setMaster(["budgetGroups"], byIdx(m.budgetGroups || [])), "순서를 바꿨어요");
  if (key.startsWith("subs:")) { const k = key.slice(5); return run(setSubs(k, byIdx(getSubs(k))), "순서를 바꿨어요"); }
}
const drag = { el: null, box: null, id: null, moved: false };
document.addEventListener("pointerdown", (ev) => {
  const h = ev.target.closest(".drag-h"); if (!h) return;
  const el = h.closest("[data-sid]"), box = el && el.parentElement.closest("[data-sort]");
  if (!el || !box || el.parentElement !== box) return;
  ev.preventDefault(); h.setPointerCapture(ev.pointerId);
  Object.assign(drag, { el, box, id: ev.pointerId, moved: false, before: [...box.children].filter((c) => c.dataset.sid != null).map((c) => c.dataset.sid).join(",") });
  el.classList.add("dragging"); document.body.classList.add("is-dragging");
});
document.addEventListener("pointermove", (ev) => {
  if (!drag.el || ev.pointerId !== drag.id) return;
  ev.preventDefault();
  const t = document.elementFromPoint(ev.clientX, ev.clientY), over = t && t.closest("[data-sid]");
  if (!over || over === drag.el || over.parentElement !== drag.box) return;
  const r = over.getBoundingClientRect(), horiz = drag.box.classList.contains("chips-sort");
  const after = horiz ? (ev.clientY > r.bottom ? true : ev.clientY < r.top ? false : ev.clientX > r.left + r.width / 2) : ev.clientY > r.top + r.height / 2;
  drag.box.insertBefore(drag.el, after ? over.nextSibling : over); drag.moved = true;
  if (!horiz && ev.clientY < 60) window.scrollBy(0, -12); else if (!horiz && ev.clientY > window.innerHeight - 90) window.scrollBy(0, 12);
}, { passive: false });
function endDrag(ev) {
  if (!drag.el || (ev && ev.pointerId !== drag.id)) return;
  const { el, box } = drag; el.classList.remove("dragging"); document.body.classList.remove("is-dragging");
  const ids = [...box.children].filter((c) => c.dataset.sid != null).map((c) => c.dataset.sid);
  drag.el = null;
  if (ids.join(",") !== drag.before) applyOrder(box.dataset.sort, ids);
}
document.addEventListener("pointerup", endDrag); document.addEventListener("pointercancel", endDrag);
// 소분류 추가: 입력 후 Enter
document.addEventListener("keydown", (ev) => {
  const el = ev.target; if (ev.key !== "Enter" || !el.dataset || el.dataset.subadd == null || ev.isComposing) return;
  ev.preventDefault(); const nm = el.value.trim(); if (!nm) return;
  const subs = getSubs(el.dataset.subadd); if (subs.includes(nm)) return toast("이미 있는 소분류예요");
  undo.pending = { label: "소분류 추가", ops: null }; el.value = ""; run(setSubs(el.dataset.subadd, [...subs, nm]), "추가했어요");
});
function closeModal() { $("#modal-root").innerHTML = ""; modal = null; ui.unpaidOpen = false; ui.colorOpen = false; }

function entryModal(entry, isNew) {
  modal = { kind: "entry", e: { ...entry }, isNew, prevYm: isNew ? null : entry.date.slice(0, 7) };
  drawEntryModal();
}
function drawEntryModal(errors = {}) {
  const e = modal.e, m = M();
  modal.prevMethod = e.methodId;
  const cats = m.categories.expense;
  const cat = cats.find((c) => c.name === e.major);
  const accAll = C.accountsList(m).filter((a) => a.active !== false || a.id === e.accountId || a.id === e.fromId || a.id === e.toId);
  const accOpts = [["", "선택"], ...accAll.map((a) => [a.id, `${a.name}${a.kind === "적금" ? " (적금)" : ""}`])];
  const methods = C.methodsList(m).filter((x) => x.active !== false || x.id === e.methodId);
  const er = (k) => `<div class="err">${errors[k] || ""}</div>`;
  const typeSeg = `<div class="seg">${[["expense", "지출"], ["income", "수입"], ["transfer", "이체"]].map(([k, t]) => `<button type="button" class="${e.type === k ? "on" : ""}" data-act="mType" data-k="${k}">${t}</button>`).join("")}</div>`;
  let body = "";
  if (e.type === "expense") {
    body = `<div class="field full"><label>구분</label><div class="seg">${Object.entries(SECTIONS).map(([k, t]) => `<button type="button" class="${e.section === k ? "on" : ""}" data-act="mSection" data-k="${k}">${t}</button>`).join("")}</div></div>
    <div class="field"><label>날짜</label><input type="date" name="date" value="${esc(e.date)}">${er("date")}</div>
    <div class="field"><label>결제수단 (카드)</label><select name="methodId" data-mchange="method">${opt([["", "선택"], ...methods.map((x) => [x.id, x.name])], e.methodId)}</select>${er("methodId")}</div>
    <div class="field"><label>대분류</label><select name="major" data-mchange="major">${opt([["", "선택"], ...cats.map((c) => [c.name, c.name])], e.major)}</select>${er("major")}</div>
    <div class="field"><label>소분류</label><select name="minor">${opt([["", "선택"], ...((cat && cat.subs) || []).map((s) => [s, s])], e.minor)}</select>${er("minor")}</div>
    <div class="field full"><label>지출 내용</label><input name="memo" value="${esc(e.memo)}" placeholder="예: 마트 장보기" data-mchange="memo"></div>
    <div class="field"><label>결제금액</label><input name="amount" inputmode="numeric" value="${e.amount ? won(e.amount) : ""}" data-mchange="amount">${er("amount")}</div>
    <div class="field"><label>할인</label><input name="discount" inputmode="numeric" value="${e.discount ? won(e.discount) : ""}" data-mchange="amount"></div>
    <div class="field"><label>미지급 (아직 계좌에서 안 빠진 돈)</label><input name="unpaid" inputmode="numeric" value="${e.unpaid ? won(e.unpaid) : ""}">${er("unpaid")}
      <div class="row" style="margin-top:4px"><button type="button" class="btn sm" data-act="mUnpaidAll">전액 미지급</button><button type="button" class="btn sm ghost" data-act="mUnpaidZero">결제완료(0)</button></div></div>
    <div class="field"><label>결제 계좌 (돈이 빠지는 통장 · 선택)</label><select name="accountId">${opt([["", "나중에 정하기"], ...accOpts.slice(1)], e.accountId)}</select>${er("accountId")}</div>
    ${e.section === "saving" ? `<div class="field full"><label>적립 계좌 (돈이 들어간 적금·투자)</label><select name="toId">${opt([["", "(적금·투자로 가지 않음 — 예: 퇴직연금)"], ...accAll.filter((a) => a.kind === "적금" || a.kind === "투자").map((a) => [a.id, `${a.name} (${a.kind})`])], e.toId)}</select>${er("toId")}<div class="help">지정하면 그 계좌 잔액이 늘고, 적금 납입 확인에도 반영돼요.</div></div>` : ""}
    <div class="field full"><label>비고</label><input name="note" value="${esc(e.note)}"></div>`;
  } else if (e.type === "income") {
    const subs = ((m.categories.income || [])[0] || { subs: [] }).subs;
    body = `<div class="field full"><label>구분</label><div class="seg">${[["fixed", "고정수입"], ["extra", "부가수입"]].map(([k, t]) => `<button type="button" class="${e.section === k ? "on" : ""}" data-act="mSection" data-k="${k}">${t}</button>`).join("")}</div></div>
    <div class="field"><label>날짜</label><input type="date" name="date" value="${esc(e.date)}">${er("date")}</div>
    <div class="field"><label>소분류</label><select name="minor" data-mchange="minor">${opt([["", "선택"], ...subs.map((s) => [s, s])], e.minor)}</select>${er("minor")}</div>
    ${C.SAVINGS_CLOSE_MINORS.includes(e.minor) ? `<div class="alert warn full" style="margin:0">적금 해지금은 내 돈이 통장끼리 옮겨지는 거라 수입이 아니에요.<span class="spacer"></span><button type="button" class="btn sm" data-act="mToTransfer">이체로 바꾸기</button></div>` : ""}
    <div class="field"><label>입금 계좌 (선택)</label><select name="accountId">${opt([["", "나중에 정하기"], ...accOpts.slice(1)], e.accountId)}</select>${er("accountId")}</div>
    <div class="field"><label>금액</label><input name="amount" inputmode="numeric" value="${e.amount ? won(e.amount) : ""}">${er("amount")}</div>
    <div class="field full"><label>내용</label><input name="memo" value="${esc(e.memo)}" placeholder="예: 12월 월급"></div>`;
  } else {
    body = `<div class="field"><label>날짜</label><input type="date" name="date" value="${esc(e.date)}">${er("date")}</div>
    <div class="field"><label>금액</label><input name="amount" inputmode="numeric" value="${e.amount ? won(e.amount) : ""}">${er("amount")}</div>
    <div class="field"><label>보내는 계좌</label><select name="fromId">${opt(accOpts, e.fromId)}</select>${er("fromId")}</div>
    <div class="field"><label>받는 계좌</label><select name="toId">${opt(accOpts, e.toId)}</select>${er("toId")}</div>
    <div class="field full"><label>내용</label><input name="memo" value="${esc(e.memo)}" placeholder="예: 청년도약 납입, 생활비 충전"></div>
    <div class="field full help muted">적금 계좌로 보내면 '저축'으로, 적금에서 꺼내면 저축 감소로 집계돼요. 소비 통계에는 들어가지 않아요.</div>`;
  }
  const recent = modal.isNew ? recentOfType(e.type) : [];
  const recentSel = recent.length ? `<div class="field full" style="margin-bottom:6px"><label>최근 기록 불러오기 (선택하면 내용이 채워져요)</label><select data-mchange="copyFrom"><option value="">— 직접 입력 —</option>${recent.map((r) => { const label = e.type === "transfer" ? `${accName(r.fromId)} → ${accName(r.toId)}` : (r.memo || r.minor || ""); return `<option value="${esc(r.date.slice(0, 7))}|${esc(r.id)}">${md(r.date)} · ${esc(label)} · ${won(r.amount)}원${r.type === "expense" && meth(r.methodId) ? " · " + esc(meth(r.methodId).name) : ""}</option>`; }).join("")}</select></div>` : "";
  const html = `<form data-form="entry"><h3>${modal.isNew ? "새 기록" : "기록 수정"} ${typeSeg}</h3>${recentSel}<div class="form">${body}</div>
  <div class="actions"><button class="btn primary" type="submit">저장</button><button class="btn ghost" type="button" data-act="close">취소</button><span class="spacer"></span>${modal.isNew ? "" : `<button class="btn ghost" type="button" data-act="dupEntry">복사해서 새로 만들기</button><button class="btn danger" type="button" data-act="delEntry">삭제</button>`}</div></form>`;
  if ($("#modal-root .modal")) { $("#modal-root .modal").innerHTML = html; } else openModal(html);
}
function readEntryForm() {
  const f = $("form[data-form=entry]"); if (!f) return;
  const e = modal.e;
  for (const el of f.elements) {
    if (!el.name) continue;
    e[el.name] = ["amount", "discount", "unpaid"].includes(el.name) ? toNum(el.value) : el.value;
  }
}
function validateEntry(e) {
  const er = {};
  if (!/^\d{4}-\d{2}-\d{2}$/.test(e.date || "")) er.date = "날짜를 선택하세요";
  if (!(e.amount > 0)) er.amount = "금액을 입력하세요";
  if (e.type === "expense") {
    if (!e.methodId) er.methodId = "결제수단을 선택하세요";
    if (!e.major) er.major = "대분류를 선택하세요";
    if (!e.minor) er.minor = "소분류를 선택하세요";
    if ((e.unpaid || 0) > (e.amount || 0) - (e.discount || 0)) er.unpaid = "결제금액−할인보다 클 수 없어요";
    if (e.section === "saving" && e.toId && e.toId === e.accountId) er.toId = "결제 계좌와 같은 계좌예요";
  } else if (e.type === "income") {
    if (!e.minor) er.minor = "소분류를 선택하세요";
    if (C.SAVINGS_CLOSE_MINORS.includes(e.minor)) er.minor = "적금 해지금은 수입이 아니라 이체로 기록해요 (수입이 부풀려지지 않게)";
  } else {
    if (!e.fromId) er.fromId = "보내는 계좌를 선택하세요";
    if (!e.toId) er.toId = "받는 계좌를 선택하세요";
    if (e.fromId && e.fromId === e.toId) er.toId = "같은 계좌로는 이체할 수 없어요";
  }
  return er;
}
function cleanEntry(e) {
  const base = { id: e.id, type: e.type, date: e.date, memo: e.memo || "", amount: e.amount, by: e.by || (user.displayName || user.email), createdAt: e.createdAt || new Date().toISOString() };
  if (e.type === "expense") return { ...base, section: e.section || "variable", methodId: e.methodId, accountId: e.accountId, major: e.major, minor: e.minor, discount: e.discount || 0, unpaid: e.unpaid || 0, note: e.note || "", ...(e.section === "saving" && e.toId ? { toId: e.toId } : {}) };
  if (e.type === "income") return { ...base, section: e.section || "fixed", major: "수입", minor: e.minor, accountId: e.accountId };
  return { ...base, fromId: e.fromId, toId: e.toId };
}
function copyOf(src) {
  const today = C.todayStr();
  const date = today.slice(0, 7) === ui.ym ? today : src.date.slice(0, 7) === ui.ym ? src.date : `${ui.ym}-${src.date.slice(8, 10)}`;
  const { id, createdAt, imported, by, ...rest } = src;
  return { ...rest, id: newId(), date };
}
function recentOfType(type) { // 최근 기록 (같은 내용은 하나만)
  const seen = new Set(), out = [];
  for (const e of C.allEntries(S).sort((a, b) => (b.date + (b.createdAt || "")).localeCompare(a.date + (a.createdAt || "")))) {
    if (e.type !== type) continue;
    const k = [e.memo, e.minor, e.methodId, e.accountId, e.fromId, e.toId, e.amount].join("|");
    if (seen.has(k)) continue; seen.add(k); out.push(e);
    if (out.length >= 30) break;
  }
  return out;
}
function newEntryDefaults(type = "expense", section) {
  const today = C.todayStr();
  const date = today.slice(0, 7) === ui.ym ? today : `${ui.ym}-01`;
  return { id: newId(), type, date, section: section || (type === "income" ? "fixed" : "variable"), amount: 0, discount: 0, unpaid: 0, memo: "" };
}

// 계좌 편집 모달
function accountModal(id, kind) {
  const a = id ? JSON.parse(JSON.stringify({ id, ...acc(id) })) : { id: "a" + newId(), name: "", owner: "공용", kind: kind || "입출금", bank: "", number: "", purpose: "", note: "", opening: 0, openingMonth: ui.ym, active: true, order: 999 };
  modal = { kind: "account", a, isNew: !id };
  drawAccountModal();
}
function readAccountForm() {
  const f = $("form[data-form=account]"), a = modal.a;
  for (const el of f.elements) {
    if (!el.name) continue;
    if (el.name.startsWith("sv.")) {
      if (!a.savings) continue;
      const k = el.name.slice(3);
      if (el.type === "checkbox") { a.savings[k] = el.checked; continue; }
      a.savings[k] = ["monthly", "payDay"].includes(k) ? toNum(el.value) : k === "rate" || k === "tax" ? toNum(el.value) / 100 : el.value;
    } else if (el.name === "active") a.active = el.checked;
    else a[el.name] = el.name === "opening" ? toNum(el.value) : el.value;
  }
  return a;
}
function drawAccountModal() {
  const a = modal.a, id = modal.isNew ? null : a.id;
  if (a.kind === "적금" && !a.savings) a.savings = { start: C.todayStr(), end: "", monthly: 0, rate: 0, tax: 0.154, method: "단리", payDay: 1, status: "진행" };
  const sv = a.savings || {};
  openModal(`<form data-form="account"><h3>${id ? "계좌 수정" : "계좌 추가"}</h3><div class="form">
  <div class="field"><label>구분</label><select name="owner" data-achange="owner">${opt(owners().map((o) => [o, o]), a.owner)}</select></div>
  <div class="field"><label>계좌명</label><div class="row" style="flex-wrap:nowrap;gap:6px">${a.owner && a.owner !== "공용" ? `<span class="chip ${ownerCls(a.owner)}">(${esc(a.owner)})</span>` : ""}<input name="name" value="${esc(stripOwner(a.name))}" placeholder="예: 빙고 적금" style="flex:1"></div><div class="err" id="err-name"></div></div>
  <div class="field"><label>종류</label><select name="kind" data-achange="kind">${opt(KINDS.map((k) => [k, k]), a.kind)}</select></div>
  <div class="field"><label>은행</label><select name="bank" data-bank="1">${opt([["", "선택"], ...[...new Set([...bankList(), ...(a.bank ? [a.bank] : [])])].map((b) => [b, b]), ["__new", "+ 새 은행 추가…"]], a.bank || "")}</select></div>
  <div class="field"><label>계좌번호 (선택)</label><input name="number" value="${esc(a.number)}"></div>
  <div class="field"><label>용도</label><input name="purpose" value="${esc(a.purpose)}"></div>
  <div class="field full"><label>비고</label><input name="note" value="${esc(a.note)}"></div>
  <div class="field"><label>${a.kind === "적금" ? "보정 금액 (기준월 이전까지 넣은 돈)" : a.kind === "기타 자산" ? "맡긴 금액 (예: 보증금)" : "기초 잔액"}</label><input name="opening" inputmode="numeric" value="${won(a.opening)}"></div>
  <div class="field"><label>${a.kind === "적금" ? "기록 시작월 (이 달부터 납입 기록)" : "기준월 (이 달 1일 잔액)"}</label><input type="month" name="openingMonth" value="${esc(a.openingMonth || ui.ym)}"></div>
  ${a.kind === "적금" ? `
  <div class="field"><label>가입일</label><input type="date" name="sv.start" value="${esc(sv.start)}"></div>
  <div class="field"><label>만기일 (비우면 자유 납입)</label><input type="date" name="sv.end" value="${esc(sv.end)}"></div>
  <div class="field"><label>월 납입액</label><input name="sv.monthly" inputmode="numeric" value="${won(sv.monthly)}"></div>
  <div class="field"><label>매월 납입일</label><input name="sv.payDay" inputmode="numeric" data-plain="1" value="${esc(sv.payDay)}"></div>
  <div class="field"><label>연 이율 (%)</label><input name="sv.rate" inputmode="decimal" value="${Math.round((sv.rate || 0) * 10000) / 100}"></div>
  <div class="field"><label>이자 과세 (%)</label><input name="sv.tax" inputmode="decimal" value="${Math.round((sv.tax || 0) * 1000) / 10}"></div>
  <div class="field"><label>방식</label><select name="sv.method">${opt([["단리", "단리"], ["월복리", "월복리"]], sv.method)}</select></div>
  <label class="check full"><input type="checkbox" name="sv.flex" ${(sv.flex != null ? sv.flex : sv.openEnded) ? "checked" : ""}> <b>잔액 관리형</b> (넣고 꺼내 쓰는 통장)</label>
  <div class="field"><label>상태</label><select name="sv.status">${opt([["진행", "진행"], ["만기확인", "만기 확인 필요"], ["만기", "만기 (수령 완료)"], ["해지", "해지"]], sv.status || "진행")}</select></div>` : ""}
  <label class="check full"><input type="checkbox" name="active" ${a.active !== false ? "checked" : ""}> 사용 중인 계좌</label>
  </div><div class="actions"><button class="btn primary" type="submit">저장</button><button class="btn ghost" type="button" data-act="close">취소</button><span class="spacer"></span>${id ? `<button class="btn danger" type="button" data-act="delAccount">삭제</button>` : ""}</div></form>`);
}

function importModal() {
  const im = modal;
  const parsed = parseLedger(im.sheets, im.year);
  const res = resolve(parsed, M());
  im.parsed = parsed; im.res = res;
  const yms = Object.keys(parsed.months).sort();
  for (const ym of yms) if (!(ym in im.include)) im.include[ym] = true;
  const ms = res.missing;
  const list = (set) => [...set].map((x) => `<span class="chip gray">${esc(x)}</span>`).join(" ");
  const sum = (es, t) => es.filter((e) => e.type === t).reduce((a, e) => a + e.amount, 0);
  const cnt = (es, t) => es.filter((e) => e.type === t).length;
  const warns = yms.flatMap((ym) => parsed.months[ym].entries.filter((e) => e.warn.length).map((e) => `${Number(ym.slice(5))}월 ${e.row}행: ${e.warn.join(", ")}`));
  const total = yms.filter((ym) => im.include[ym]).reduce((a, ym) => a + parsed.months[ym].entries.length, 0);
  const years = Array.from({ length: 5 }, (_, i) => Number(C.todayStr().slice(0, 4)) - 3 + i);
  openModal(`<h3>엑셀 과거 내역 가져오기 <button class="btn sm ghost" data-act="close">닫기</button></h3>
  <div class="row"><span class="muted">파일: <b>${esc(im.fileName)}</b></span><span class="spacer"></span><label class="muted">이 엑셀의 연도</label><select data-change="importYear">${opt(years.map((y) => [y, y + "년"]), im.year)}</select></div>
  ${yms.length ? `<div class="tbl-wrap" style="margin-top:10px"><table class="tbl"><thead><tr><th>포함</th><th>월</th><th class="num">수입</th><th class="num">지출</th><th class="num">웹에 이미 있는 기록</th></tr></thead><tbody>
  ${yms.map((ym) => { const es = parsed.months[ym].entries; const ex = C.entriesOf(S, ym); const manual = ex.filter((e) => !e.imported).length, prevImp = ex.length - manual;
    return `<tr><td><input type="checkbox" data-change="importInclude" data-ym="${ym}" ${im.include[ym] ? "checked" : ""}></td><td><b>${ymLabel(ym)}</b> <span class="muted">(${esc(parsed.months[ym].sheet)} 시트)</span></td>
    <td class="num">${cnt(es, "income")}건 · ${won(sum(es, "income"))}원</td><td class="num">${cnt(es, "expense")}건 · ${won(sum(es, "expense"))}원</td>
    <td class="num">${ex.length ? `${prevImp ? `가져온 기록 ${prevImp}건(덮어씀)` : ""}${prevImp && manual ? " · " : ""}${manual ? `<span class="c-peach">직접 입력 ${manual}건</span>` : ""}` : "—"}</td></tr>`; }).join("")}
  </tbody></table></div>` : `<div class="empty">가져올 내역이 없어요. 시트 이름이 '1월'~'12월'이고 12월 시트와 같은 형식인지 확인해 주세요.</div>`}
  ${ms.methods.size ? `<div class="alert info" style="display:block"><b>새로 추가될 결제수단 ${ms.methods.size}개</b> (설정에서 결제 계좌·유형을 확인하세요)<div style="margin-top:6px">${list(ms.methods)}</div></div>` : ""}
  ${ms.accounts.size ? `<div class="alert info" style="display:block"><b>새로 추가될 계좌 ${ms.accounts.size}개</b> (입출금 계좌로 추가돼요)<div style="margin-top:6px">${list(ms.accounts)}</div></div>` : ""}
  ${ms.majors.size || ms.minors.size ? `<div class="alert warn" style="display:block"><b>분류 목록에 없는 이름</b> — 그대로 저장되고 통계에도 들어가요. 필요하면 설정 > 분류에 추가하세요.<div style="margin-top:6px">${list(ms.majors)} ${list(ms.minors)}</div></div>` : ""}
  ${ms.closing ? `<div class="alert info">엑셀에 수입으로 적힌 '예/적금 해지' ${ms.closing}건은 <b>이체</b>(적금 → 받은 통장)로 들어가요. 수입이 부풀려지지 않아요.</div>` : ""}
  ${ms.saving ? `<div class="alert info">저축성지출 ${ms.saving}건 중 <b>${ms.savingLinked || 0}건</b>은 지출 내용으로 적립 계좌(적금·투자)를 찾아 연결해요. 연결되지 않은 건은 나중에 눌러서 '적립 계좌'를 지정할 수 있어요.</div>` : ""}
  ${ms.noMethod || ms.noAccount ? `<div class="alert warn">결제수단이 빈 지출 ${ms.noMethod}건 · 계좌가 빈 기록 ${ms.noAccount}건은 그대로 들어가요. 나중에 눌러서 채울 수 있어요.</div>` : ""}
  ${warns.length ? `<details style="margin:8px 0"><summary class="muted">확인 필요 ${warns.length}건 (날짜·음수 금액)</summary><div class="muted" style="margin-top:6px">${warns.map(esc).join("<br>")}</div></details>` : ""}
  ${parsed.skipped.length ? `<details style="margin:8px 0"><summary class="muted">건너뛴 시트 ${parsed.skipped.length}개</summary><div class="muted" style="margin-top:6px">${parsed.skipped.map(esc).join("<br>")}</div></details>` : ""}
  <p class="muted">같은 파일을 다시 가져와도 같은 행은 덮어써져서 중복되지 않아요. 계좌 잔액에는 각 계좌의 기준월 이후 기록만 반영돼서, 기준월 이전의 과거 내역은 통계·리포트에만 쓰여요.</p>
  <div class="actions"><button class="btn primary" data-act="doImport" ${total ? "" : "disabled"}>${total}건 가져오기</button><button class="btn ghost" data-act="close">취소</button></div>`, true);
}
function colorModal() {
  ui.colorOpen = true;
  const owners = ownerKeys(), tab = ui.colorTab || "owner";
  const swatchRow = (act, o, cur, withSame) => `<div class="swatches">${withSame ? `<button class="swatch same ${!cur ? "on" : ""}" data-act="${act}" data-owner="${o.key}" data-k="" title="구분 색과 같게">=</button>` : ""}
    ${Object.entries(OWNER_PALETTE).map(([k, [label, bg, fg]]) => `<button class="swatch ${k === cur ? "on" : ""}" style="background:${bg};color:${fg}" data-act="${act}" data-owner="${o.key}" data-k="${k}" title="${label}" aria-label="${esc(o.name)} ${label}">${k === cur ? "✓" : ""}</button>`).join("")}
    <label class="swatch custom ${isHex(cur) ? "on" : ""}" title="직접 고르기" style="${isHex(cur) ? `background:${cur}` : ""}">${isHex(cur) ? "✓" : "＋"}<input type="color" data-change="${act === "pickColor" ? "ownerHex" : "payHex"}" data-owner="${o.key}" value="${isHex(cur) ? cur : "#cccccc"}"></label></div>`;
  let body = "";
  if (tab === "owner") body = `<p class="muted">공용·${owners.slice(1).map((o) => esc(o.name)).join("·")}을 구분하는 색이에요. 이름표 색에 쓰여요.</p>
    ${owners.map((o, i) => { const cur = ownerColor(o.key, i);
      return `<div class="color-row"><div class="color-head"><span class="chip ${o.cls}">${esc(o.name)}</span><span class="muted">${OWNER_PALETTE[cur] ? OWNER_PALETTE[cur][0] : "직접 고른 색"}</span></div>${swatchRow("pickColor", o, cur, false)}</div>`; }).join("")}
    <div class="actions"><button class="btn ghost" data-act="resetColors">기본 색으로</button></div>`;
  else if (tab === "pay") body = `<p class="muted">미지급 '결제완료' 버튼 색이에요. 기록의 결제수단(없으면 계좌) 주인에 따라 색이 달라져요. '='를 고르면 구분 색과 같아요.</p>
    ${owners.map((o, i) => { const cur = payColor(o.key, i);
      return `<div class="color-row"><div class="color-head"><span class="btn sm pay ${o.cls}">결제완료</span><b>${esc(o.name)}</b><span class="muted">${!cur ? "구분 색과 같음" : OWNER_PALETTE[cur] ? OWNER_PALETTE[cur][0] : "직접 고른 색"}</span></div>${swatchRow("pickPay", o, cur, true)}</div>`; }).join("")}
    <div class="actions"><button class="btn ghost" data-act="resetPay">구분 색과 같게</button></div>`;
  else if (tab === "theme") body = `<p class="muted">화면 전체에 쓰이는 색이에요. 색 칸을 눌러 바꿔요.</p>
    <div class="theme-grid">${THEME_COLORS.map(([v, name, use]) => `<label class="theme-item"><input type="color" data-change="themeColor" data-var="${v}" value="${themeColor(v)}"><span><b>${name}</b><span class="muted">${use}</span></span></label>`).join("")}</div>
    <div class="actions"><button class="btn ghost" data-act="resetTheme">기본 색으로</button></div>`;
  else body = `<p class="muted">대시보드·리포트 원형 차트의 조각 색이에요. 순서대로 쓰여요.</p>
    <div class="chart-cols">${chartColors().map((c, i) => `<label class="theme-item mini"><input type="color" data-change="chartColor" data-i="${i}" value="${c}"><span class="muted">${i + 1}</span></label>`).join("")}</div>
    <div class="actions"><button class="btn ghost" data-act="resetChart">기본 색으로</button></div>`;
  openModal(`<h3>색상 설정 <button class="btn sm ghost" data-act="close">닫기</button></h3>
  <div class="seg">${[["owner", "구분 색"], ["pay", "결제완료 버튼"], ["theme", "화면 색"], ["chart", "차트 색"]].map(([k, t]) => `<button class="${k === tab ? "on" : ""}" data-act="colorTab" data-k="${k}">${t}</button>`).join("")}</div>
  <p class="muted" style="font-size:12px">바꾸면 두 사람 화면에 함께 적용돼요.</p>${body}`);
}
function closeSavingsModal(id) {
  const a = { id, ...acc(id) }, i = C.savingsInfo(S, a), sv = a.savings || {};
  const targets = C.accountsList(M()).filter((x) => x.kind !== "적금" && x.active !== false);
  modal = { kind: "closeSav", id };
  openModal(`<form data-form="closeSav"><h3>${esc(a.name)} 만기·해지 처리</h3>
  <p class="muted">원금은 이 적금에서 받는 통장으로 가는 <b>이체</b>로, 이자만 <b>수입</b>으로 기록돼요. 그래서 그 달 수입이 부풀려지지 않아요.</p>
  <div class="form">
  <div class="field"><label>날짜</label><input type="date" name="date" value="${C.todayStr()}"></div>
  <div class="field"><label>처리</label><select name="status">${opt([["만기", "만기 수령"], ["해지", "중도 해지"]], i.matured ? "만기" : "해지")}</select></div>
  <div class="field full"><label>받는 통장</label><select name="toId">${opt([["", "선택"], ...targets.map((x) => [x.id, x.name])], "")}</select><div class="err" id="err-close"></div></div>
  <div class="field"><label>원금 (지금 적금 잔액)</label><input name="principal" inputmode="numeric" value="${won(Math.max(0, i.balance))}"></div>
  <div class="field"><label>이자 (세후, 실제 받은 금액)</label><input name="interest" inputmode="numeric" value="${i.matured && i.afterTax ? won(Math.round(i.afterTax)) : ""}"><div class="help">${i.afterTax ? `만기 예상 세후 이자 ${won(i.afterTax)}원` : "없으면 비워두세요"}</div></div>
  </div><div class="actions"><button class="btn primary" type="submit">처리하기</button><button class="btn ghost" type="button" data-act="close">취소</button></div></form>`);
}
function historyModal(id) {
  const a = { id, ...acc(id) }, moves = C.accountMovements(S, a).slice().reverse();
  const bal = C.accountBalance(S, a);
  const pending = C.unpaidList(S).filter((e) => e.accountId === id && e.date.slice(0, 7) >= (a.openingMonth || "0000-00"));
  const pendSum = pending.reduce((t, e) => t + (Number(e.unpaid) || 0), 0);
  const baseLabel = a.kind === "적금" ? "보정 금액" : a.kind === "기타 자산" ? "맡긴 금액" : "기초 잔액";
  openModal(`<h3>${esc(a.name)} 입출금 내역 <button class="btn sm ghost" data-act="close">닫기</button></h3>
  <div class="row" style="margin-bottom:6px"><span class="chip gray">${esc(a.kind)}</span>${ownerChip(a.owner)}<span class="muted">${esc(a.bank || "")}</span><span class="spacer"></span><span>현재 잔액 <b class="${bal < 0 ? "neg" : ""}">${won(bal)}원</b></span></div>
  <p class="muted">${baseLabel} ${won(a.opening)}원 (${esc(a.openingMonth || "")}부터 기록). 행을 누르면 수정할 수 있어요.</p>
  ${pendSum ? `<div class="alert warn" style="display:block"><b>결제 예정 ${won(pendSum)}원</b> — 아직 이 통장에서 빠져나가지 않은 카드값(미지급) ${pending.length}건이에요. 결제완료하면 잔액에서 빠져요. 빠진 뒤 예상 잔액: <b>${won(bal - pendSum)}원</b></div>` : ""}
  ${moves.length ? `<div class="tbl-wrap"><table class="tbl"><thead><tr><th>날짜</th><th>내용</th><th>종류</th><th class="num">금액</th><th class="num">잔액</th></tr></thead><tbody>
  ${moves.map((m) => `<tr class="click" data-act="editEntry" data-ym="${m.ym}" data-id="${m.e.id}"><td>${esc(m.date)}</td><td>${esc(m.label)}</td><td class="muted">${m.e.type === "transfer" ? "이체" : m.e.type === "income" ? "수입" : SECTIONS[m.e.section] || "지출"}</td><td class="num ${m.sign > 0 ? "pos" : "neg"}">${m.sign > 0 ? "+" : "−"}${won(m.amount)}</td><td class="num">${won(m.balance)}</td></tr>`).join("")}
  </tbody></table></div>` : `<div class="empty">기준월 이후 입출금 기록이 없어요</div>`}`, true);
}
function unpaidModal() {
  ui.unpaidOpen = true;
  const list = C.unpaidList(S);
  const sum = (es) => es.reduce((t, e) => t + Number(e.unpaid), 0);
  const people = ownerKeys().map((o) => ({ ...o, es: list.filter((e) => ownerOfEntry(e).key === o.key) })).filter((o) => o.es.length);
  const methodBlock = (es) => { const by = {}; for (const e of es) (by[e.methodId] = by[e.methodId] || []).push(e);
    return Object.entries(by).map(([mid, ms]) => `<div class="unpaid-m"><div class="row"><b>${esc(meth(mid) ? meth(mid).name : "미지정")}</b><span class="spacer"></span><span>${won(sum(ms))}원</span>${ms.length > 1 ? `<button class="btn sm ghost" data-act="clearMethod" data-id="${mid}" data-all="1">이 카드 모두</button>` : ""}</div>
    <table class="tbl unp"><tbody>${ms.map((e) => `<tr><td class="ud">${md(e.date)}</td><td class="um" title="${esc(e.memo || e.minor)}">${esc(e.memo || e.minor)}</td><td class="muted">${esc(accName(e.accountId))}</td><td class="num">${won(e.unpaid)}</td><td>${payBtn(e, e.date.slice(0, 7))}</td></tr>`).join("")}</tbody></table></div>`).join(""); };
  openModal(`<h3>미지급 목록 <button class="btn sm ghost" data-act="close">닫기</button></h3>
  <p class="muted">카드값이 실제로 빠져나가면 '결제완료'를 눌러주세요. 그때 결제 계좌 잔액에서 빠져요. 사람별로 한 번에 처리할 수도 있어요.</p>
  ${people.map((o) => `<div class="card unpaid-p" style="box-shadow:none;border:1px solid var(--line);margin-bottom:10px"><h3><span class="chip ${o.cls}">${esc(o.name)}</span> <span class="row"><b>${won(sum(o.es))}원 · ${o.es.length}건</b><button class="btn sm pay ${o.cls}" data-act="clearOwner" data-owner="${o.key}">${esc(o.name)} 모두 결제완료</button></span></h3>
  ${methodBlock(o.es)}</div>`).join("") || `<div class="empty">미지급이 없어요 🎉</div>`}`, true);
}

// ───────────────────────── 이벤트 ─────────────────────────
// 창 바깥 클릭으로 닫기: 누른 곳과 뗀 곳이 모두 바깥일 때만 (입력칸에서 드래그하다 바깥에서 떼면 닫히지 않게)
let pressedOnBg = false, pressAt = null;
document.addEventListener("pointerdown", (ev) => { pressedOnBg = !!(ev.target.classList && ev.target.classList.contains("modal-bg")); pressAt = [ev.clientX, ev.clientY]; }, true);
const dragged = (ev) => pressAt && Math.hypot(ev.clientX - pressAt[0], ev.clientY - pressAt[1]) > 6;
const ROW_ACTS = new Set(["editEntry", "editAccount", "history"]);
// ───────────────────────── 되돌리기 ─────────────────────────
// 저장하기 직전의 값을 기억해 두었다가 거꾸로 다시 저장. 한 번의 클릭·입력·저장에서 생긴 변경은 한 단계로 묶음.
const undo = { stack: [], pending: null, busy: false };
const clone = (v) => (v === undefined ? undefined : JSON.parse(JSON.stringify(v)));
const getPath = (obj, path) => path.reduce((o, k) => (o == null ? undefined : o[k]), obj);
const findEntry = (id) => { for (const [ym, m] of Object.entries(S.months || {})) if (m.entries && m.entries[id]) return { ym, e: m.entries[id] }; return null; };
const raw = { ...store };
function record(inv) {
  if (undo.busy || !undo.pending) return;
  if (!undo.pending.ops) { undo.pending.ops = []; undo.stack.push(undo.pending); if (undo.stack.length > 30) undo.stack.shift(); }
  undo.pending.ops.push(inv);
}
store.saveEntry = (entry, prevYm) => { const old = findEntry(entry.id), ym = entry.date.slice(0, 7);
  record(old ? () => raw.saveEntry(clone(old.e), ym) : () => raw.deleteEntry(ym, entry.id)); return raw.saveEntry(entry, prevYm); };
store.deleteEntry = (ym, id) => { const old = getPath(S.months, [ym, "entries", id]);
  if (old) { const o = clone(old); record(() => raw.saveEntry(o, null)); } return raw.deleteEntry(ym, id); };
store.setMonth = (ym, path, value) => { const old = clone(getPath(S.months, [ym, ...path])); record(() => raw.setMonth(ym, path, old)); return raw.setMonth(ym, path, value); };
store.setMaster = (path, value) => { const old = clone(getPath(S.master, path)); record(() => raw.setMaster(path, old)); return raw.setMaster(path, value); };
store.replaceMaster = (obj) => { if (S.master) { const old = clone(S.master); record(() => raw.replaceMaster(old)); } return raw.replaceMaster(obj); };
store.importMonth = (ym, entries) => { const olds = Object.keys(entries).map((id) => [id, clone(getPath(S.months, [ym, "entries", id]))]);
  record(async () => { for (const [id, o] of olds) await (o ? raw.saveEntry(o, null) : raw.deleteEntry(ym, id)); }); return raw.importMonth(ym, entries); };
const ACT_LABELS = { delEntry: "기록 삭제", clearUnpaid: "결제완료", clearMethod: "결제완료", clearOwner: "사람별 결제완료", pickPay: "색상 변경", resetPay: "색상 초기화", resetTheme: "색상 초기화", resetChart: "색상 초기화", delAccount: "계좌 삭제", copyPrevBudget: "지난달 예산 복사", addBudgetLine: "예산 항목 추가",
  delBudgetLine: "예산 항목 삭제", saveTemplate: "기본 예산 저장", addMethod: "결제수단 추가", delMethod: "결제수단 삭제", delMethods: "결제수단 삭제", offMethods: "결제수단 사용 안 함",
  addCat: "분류 추가", addBank: "은행 추가", delBank: "은행 삭제", delCat: "분류 삭제", addGrp: "예산 그룹 추가", delGrp: "예산 그룹 삭제", pickColor: "색상 변경", resetColors: "색상 초기화", doImport: "엑셀 가져오기",
  saveLink: "예산 연결", clearLink: "예산 연결 해제", suggestLinks: "연결 추천 채우기" };
const FORM_LABELS = { entry: "기록 저장", account: "계좌 저장", closeSav: "만기·해지 처리" };
function beginAction(ev) {
  if (undo.busy) return;
  const f = ev.type === "submit" ? ev.target : null, a = ev.type === "click" && ev.target.closest && ev.target.closest("[data-act]");
  const c = !f && ev.type === "change" && ev.target.dataset && ev.target.dataset.change;
  if (a && a.dataset.act === "undo") return;
  const label = f ? FORM_LABELS[f.dataset.form] : a ? ACT_LABELS[a.dataset.act] : c ? (c === "note" ? "메모 수정" : c.startsWith("budget") || c === "actualCell" || c === "varBudget" || c === "groupBudget" ? "예산 수정" : c === "importSeed" ? "초기 데이터 불러오기" : /Hex$|Color$/.test(c) ? "색상 변경" : "설정 변경") : null;
  undo.pending = { label: label || "변경", ops: null };
}
["click", "change", "submit"].forEach((t) => document.addEventListener(t, beginAction, true));
async function doUndo() {
  const step = undo.stack.pop(); if (!step) return;
  undo.busy = true;
  try { for (const inv of step.ops.slice().reverse()) await inv(); toast(`'${step.label}'을(를) 되돌렸어요`); }
  catch (e) { console.error(e); toast("되돌리기 실패: " + (e.code || e.message)); }
  finally { undo.busy = false; render(); }
}

document.addEventListener("click", async (ev) => {
  if (ui.monthPicker && !ev.target.closest(".month-nav")) { ui.monthPicker = false; render(); }
  const el = ev.target.closest("[data-act]"); if (!el) return;
  const act = el.dataset.act, d = el.dataset;
  if (act === "closeBg" && (ev.target !== el || !pressedOnBg)) return;
  // 표의 글자를 드래그로 선택한 경우엔 행 클릭(수정 창 열기)으로 보지 않음
  if (ROW_ACTS.has(act) && el.tagName === "TR" && dragged(ev)) return;
  switch (act) {
    case "login": return run(store.login());
    case "logout": return run(store.logout());
    case "resetDemo": if (confirm("데모 데이터를 처음 상태로 되돌릴까요?")) store.resetDemo(); return;
    case "toggleMonthPicker": ui.monthPicker = !ui.monthPicker; ui.pickYear = Number(ui.ym.slice(0, 4)); return render();
    case "pickYear": ui.pickYear += Number(d.k); return render();
    case "pickMonth": ui.ym = d.ym; ui.monthPicker = false; return render();
    case "prevMonth": ui.ym = C.addMonths(ui.ym, -1); return render();
    case "nextMonth": ui.ym = C.addMonths(ui.ym, 1); return render();
    case "ledgerTab": ui.ledgerTab = d.k; return render();
    case "close": case "closeBg": return closeModal();
    case "newEntry": return entryModal(newEntryDefaults(d.type || "expense", d.section), true);
    case "copyEntry": { ev.stopPropagation(); const e = S.months[d.ym].entries[d.id]; return entryModal(copyOf(e), true); }
    case "dupEntry": { readEntryForm(); const src = { ...modal.e }; closeModal(); return entryModal(copyOf(src), true); }
    case "editEntry": { const e = S.months[d.ym].entries[d.id]; return entryModal(e, false); }
    case "mType": readEntryForm(); modal.e.type = d.k; modal.e.section = d.k === "income" ? "fixed" : d.k === "expense" ? "variable" : undefined; return drawEntryModal();
    case "mToTransfer": { readEntryForm(); const e = modal.e;
      modal.e = { id: e.id, type: "transfer", date: e.date, amount: e.amount, toId: e.accountId || "", fromId: C.matchSavings(M(), [e.memo], "") || "", memo: e.memo || "적금 해지" }; return drawEntryModal(); }
    case "mSection": readEntryForm(); modal.e.section = d.k; return drawEntryModal();
    case "mUnpaidAll": readEntryForm(); modal.e.unpaid = Math.max(0, (modal.e.amount || 0) - (modal.e.discount || 0)); return drawEntryModal();
    case "mUnpaidZero": readEntryForm(); modal.e.unpaid = 0; return drawEntryModal();
    case "delEntry": if (confirm("이 기록을 삭제할까요?")) { await run(store.deleteEntry(modal.prevYm, modal.e.id), "삭제했어요"); closeModal(); } return;
    case "clearUnpaid": ev.stopPropagation(); { const e = S.months[d.ym].entries[d.id]; await run(store.saveEntry({ ...e, unpaid: 0 }, d.ym), "결제완료 처리했어요"); } return;
    case "clearMethod": {
      const end = `${ui.ym}-31`;
      const targets = C.unpaidList(S).filter((e) => e.methodId === d.id && (d.all || e.date <= end));
      if (!targets.length) return;
      if (!confirm(`${targets.length}건, 미지급 ${won(targets.reduce((s, e) => s + Number(e.unpaid), 0))}원을 결제완료 처리할까요?`)) return;
      for (const e of targets) await store.saveEntry({ ...e, unpaid: 0 }, e.date.slice(0, 7));
      toast("결제완료 처리했어요"); return;
    }
    case "clearOwner": {
      const o = ownerKeys().find((x) => x.key === d.owner);
      const targets = C.unpaidList(S).filter((e) => ownerOfEntry(e).key === d.owner);
      if (!o || !targets.length) return;
      if (!confirm(`${o.name}의 미지급 ${targets.length}건, ${won(targets.reduce((t, e) => t + Number(e.unpaid), 0))}원을 모두 결제완료 처리할까요?`)) return;
      for (const e of targets) await store.saveEntry({ ...e, unpaid: 0 }, e.date.slice(0, 7));
      toast(`${o.name} 결제완료 처리했어요`); return;
    }
    case "sortBy": { const cur = ui.sorts[d.t]; ui.sorts[d.t] = cur && cur.key === d.k ? (cur.dir === "asc" ? { key: d.k, dir: "desc" } : null) : { key: d.k, dir: "asc" }; return render(); }
    case "sortReset": ui.sorts[d.t] = null; return render();
    case "yearTab": ui.yearTab = d.k; return render();
    case "ledOwner": ui.ledOwner = d.k; return render();
    case "cardOwner": ui.cardOwner = d.k; return render();
    case "editSubs": ui.editSubs = ui.editSubs === String(d.i) ? null : String(d.i); return render();
    case "delSub": { const subs = getSubs(d.i); const x = subs[Number(d.j)]; if (!confirm(`소분류 '${x}'을(를) 지울까요? (기존 기록은 그대로 남아요)`)) return; subs.splice(Number(d.j), 1); return run(setSubs(d.i, subs), "지웠어요"); }
    case "addBank": { const inp = $("input.bank-new"); const nm = (inp && inp.value || "").trim(); if (!nm) return toast("은행 이름을 적어주세요");
      const list = bankList(); if (list.includes(nm)) return toast("이미 있는 은행이에요"); return run(store.setMaster(["banks"], [...list, nm]), "추가했어요"); }
    case "delBank": { const list = bankList(), b = list[Number(d.i)]; if (!b || !confirm(`'${b}'을(를) 은행 목록에서 지울까요?`)) return;
      return run(store.setMaster(["banks"], list.filter((_, i) => i !== Number(d.i))), "지웠어요"); }
    case "assetOwner": ui.assetOwner = d.k; return render();
    case "goView": location.hash = "#/" + d.k; return;
    case "showEntries": return entriesListModal(d.title, entriesFor(d.k, d.yms.split(",")), d.k === "all", /^(group|method):/.test(d.k));
    case "openUnpaid": return unpaidModal();
    case "history": return historyModal(d.id);
    case "closeSav": return closeSavingsModal(d.id);
    case "flexOut": { const a = acc(d.id); return entryModal({ ...newEntryDefaults("transfer"), fromId: d.id, memo: `${a.name}에서 꺼냄` }, true); }
    case "flexSpend": {
      const a = acc(d.id);
      const mm = C.methodsList(M()).find((x) => x.name === `(${a.owner})계좌이체`) || C.methodsList(M()).find((x) => x.type === "transfer");
      return entryModal({ ...newEntryDefaults("expense", "variable"), methodId: mm ? mm.id : "", accountId: d.id }, true);
    }
    case "openColors": return colorModal();
    case "undo": return doUndo();
    case "downloadTemplate": {
      el.disabled = true; const label = el.textContent; el.textContent = "만드는 중…";
      try {
        const { buildTemplate } = await import("./template.js");
        const blob = await buildTemplate(M());
        const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = "가계부_업로드_양식.xlsx"; a.click();
        setTimeout(() => URL.revokeObjectURL(a.href), 5000); toast("양식을 내려받았어요");
      } catch (e) { console.error(e); alert("양식을 만들지 못했어요: " + e.message); }
      el.disabled = false; el.textContent = label; return;
    }
    case "doImport": {
      const im = modal; if (!im || im.kind !== "import") return;
      const built = buildImport(im.parsed, M(), im.res, user.displayName || user.email);
      el.disabled = true; el.textContent = "가져오는 중…";
      try {
        for (const [id, m] of Object.entries(built.newAccounts)) await store.setMaster(["accounts", id], m);
        for (const [id, m] of Object.entries(built.newMethods)) await store.setMaster(["methods", id], m);
        let n = 0;
        for (const [ym, es] of Object.entries(built.entries)) { if (!im.include[ym]) continue; await store.importMonth(ym, es); n += Object.keys(es).length; }
        closeModal(); toast(`${n}건을 가져왔어요`); ui.view = "yearly"; location.hash = "#/yearly"; render();
      } catch (e) { console.error(e); alert("가져오기 실패: " + (e.code || e.message)); el.disabled = false; el.textContent = "다시 시도"; }
      return;
    }
    case "pickColor": return run(store.setMaster(["ownerColors", d.owner], d.k));
    case "pickPay": return run(store.setMaster(["payColors", d.owner], d.k || undefined));
    case "colorTab": ui.colorTab = d.k; return colorModal();
    case "resetPay": if (!confirm("결제완료 버튼 색을 모두 구분 색과 같게 되돌릴까요?")) return; return run(store.setMaster(["payColors"], {}), "되돌렸어요");
    case "resetTheme": if (!confirm("화면 색을 모두 기본 색으로 되돌릴까요?")) return; return run(store.setMaster(["themeColors"], {}), "기본 색으로 되돌렸어요");
    case "resetChart": if (!confirm("차트 색을 모두 기본 색으로 되돌릴까요?")) return; return run(store.setMaster(["chartColors"], []), "기본 색으로 되돌렸어요");
    case "resetColors": if (!confirm("지정한 색을 모두 지우고 기본 색으로 되돌릴까요?")) return; return run(store.setMaster(["ownerColors"], {}), "기본 색으로 되돌렸어요");
    case "payDeposit": {
      const a = acc(d.id), sv = a.savings || {};
      const day = String(Math.min(Number(sv.payDay) || 1, 28)).padStart(2, "0");
      const mm = C.methodsList(M()).find((x) => x.name === `(${a.owner})계좌이체`) || C.methodsList(M()).find((x) => x.type === "transfer");
      const minor = a.kind === "투자" ? "투자" : /청약/.test(a.name) ? "주택청약" : "예/적금";
      return entryModal({ ...newEntryDefaults("expense", "saving"), date: d.today ? C.todayStr() : `${d.ym}-${day}`, toId: d.id, amount: Number(d.amt), memo: `${a.name} 납입`, major: "저축성지출", minor, methodId: mm ? mm.id : "", accountId: mm && mm.accountId ? mm.accountId : "" }, true);
    }
    case "editAccount": return accountModal(d.new ? null : d.id, d.kind);
    case "delAccount": {
      const used = C.allEntries(S).some((e) => [e.accountId, e.fromId, e.toId].includes(modal.a.id)) || C.methodsList(M()).some((x) => x.accountId === modal.a.id);
      if (used) { alert("이 계좌를 쓰는 기록이나 결제수단이 있어서 삭제할 수 없어요. 대신 '사용 중인 계좌' 체크를 해제하세요."); return; }
      if (confirm("계좌를 삭제할까요?")) { await run(store.setMaster(["accounts", modal.a.id], undefined), "삭제했어요"); closeModal(); } return;
    }
    case "copyPrevBudget": {
      const prev = C.budgetLines(S, C.addMonths(ui.ym, -1));
      return run(store.setMonth(ui.ym, ["budget", "lines"], Object.fromEntries(prev.map(({ actual, ...l }, i) => [l.id, { ...l, order: i }]))), "지난달 예산을 복사했어요");
    }
    case "editLink": return linkModal(d.id);
    case "linkAdd": modal.value = [...C.linkTokens(modal.value), d.v].join(", "); return linkModal(modal.id);
    case "saveLink": { const v = C.linkTokens(modal.value).join(", "); const id = modal.id; closeModal(); return run(saveLineField(id, "link", v), v ? "연결했어요" : "연결을 해제했어요"); }
    case "clearLink": { if (!confirm("이 항목의 연결을 해제할까요? 같은 이름의 항목은 모든 달에서 해제되고, 실제 금액은 직접 입력으로 바뀌어요.")) return; const id = modal.id; closeModal(); return run(saveLineField(id, "link", ""), "연결을 해제했어요"); }
    case "lineEntries": {
      const A = C.budgetActuals(S, ui.ym);
      if (d.g) { const g = (M().budgetGroups || []).find((x) => x.id === d.g); return entriesListModal(`${g ? g.name : ""} · 연결 안 된 지출`, A.unlinked[d.g].entries, false, true); }
      const l = C.budgetLines(S, ui.ym).find((x) => x.id === d.id); return entriesListModal(`${l ? l.name : ""} · 연결된 내역`, A.byLine[d.id].entries, false, true);
    }
    case "suggestLinks": {
      const lines = ensureMonthLines(); let n = 0;
      for (const l of Object.values(lines)) if (!C.linkTokens(l.link).length && !(l.actual && Object.values(l.actual).some(Boolean))) { const sgt = C.suggestLink(M(), l.name); if (sgt) { l.link = sgt; n++; } }
      if (!n) return toast("추천할 항목이 없어요");
      if (!confirm(`연결이 없는 ${n}개 항목에 이름으로 추천 연결을 채울까요? (같은 이름의 항목은 모든 달에 함께 적용돼요)`)) return;
      const bl = { ...(M().budgetLinks || {}) };
      for (const l of Object.values(lines)) if (C.linkTokens(l.link).length) bl[C.lineKey(l.name)] = l.link;
      await run(store.setMaster(["budgetLinks"], bl), `${n}개 항목을 연결했어요. 결과를 확인해 주세요`); return;
    }
    case "addBudgetLine": {
      const groups = (M().budgetGroups || []).filter((g) => g.fixed);
      const gname = prompt(`어느 그룹에 추가할까요?\n${groups.map((g) => g.name).join(", ")}`, groups[0] && groups[0].name);
      const g = groups.find((x) => x.name === (gname || "").trim()); if (!g) { if (gname) alert("그룹 이름을 정확히 입력해 주세요."); return; }
      const lines = ensureMonthLines();
      const id = "b" + newId(); lines[id] = { id, group: g.id, name: "새 항목", common: 0, junhee: 0, changmin: 0, order: Object.keys(lines).length };
      return run(store.setMonth(ui.ym, ["budget", "lines"], lines));
    }
    case "delBudgetLine": { const lines = ensureMonthLines(); const l = lines[d.id]; if (!l || !confirm(`예산 항목 '${l.name}'을(를) 이 달 예산표에서 삭제할까요?`)) return; delete lines[d.id]; return run(store.setMonth(ui.ym, ["budget", "lines"], lines), "삭제했어요"); }
    case "saveTemplate": if (confirm("이 달 예산표를 앞으로의 기본 예산으로 저장할까요?")) return run(store.setMaster(["budgetTemplate"], C.budgetLines(S, ui.ym).map(({ order, actual, ...l }) => l)), "기본 예산으로 저장했어요"); return;
    case "delMethod": return deleteMethods([d.id]);
    case "delMethods": return deleteMethods([...ui.selMethods]);
    case "offMethods": {
      const ids = [...ui.selMethods].filter((id) => M().methods[id]); if (!ids.length) return;
      for (const id of ids) await store.setMaster(["methods", id, "active"], false);
      ui.selMethods = new Set(); toast(`${ids.length}개를 사용 안 함으로 바꿨어요`); return render();
    }
    case "addMethod": { const id = "m" + newId(); return run(store.setMaster(["methods", id], { name: "새 결제수단", owner: "공용", type: "credit", accountId: "", target: 0, order: 99, active: true })); }
    case "addCat": { const c = [...M().categories.expense, { name: "새 분류", subs: ["기타"], section: "variable" }]; return run(store.setMaster(["categories", "expense"], c)); }
    case "delCat": if (confirm("이 대분류를 삭제할까요? (기존 기록은 그대로 남아요)")) { const c = M().categories.expense.filter((_, i) => i !== Number(d.i)); return run(store.setMaster(["categories", "expense"], c)); } return;
    case "addGrp": { const g = [...(M().budgetGroups || []), { id: "g" + newId(), name: "새 그룹", match: { field: "major", values: [] }, fixed: false, defaultBudget: 0 }]; return run(store.setMaster(["budgetGroups"], g)); }
    case "delGrp": if (confirm("이 그룹을 삭제할까요?")) { return run(store.setMaster(["budgetGroups"], M().budgetGroups.filter((_, i) => i !== Number(d.i)))); } return;
    case "exportAll": {
      const blob = new Blob([JSON.stringify(S, null, 1)], { type: "application/json" });
      const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = `가계부_백업_${C.todayStr()}.json`; a.click(); return;
    }
  }
});
async function deleteMethods(ids) {
  ids = ids.filter((id) => M().methods[id]); if (!ids.length) return;
  const uses = {}; for (const e of C.allEntries(S)) if (e.methodId) uses[e.methodId] = (uses[e.methodId] || 0) + 1;
  const used = ids.filter((id) => uses[id]), free = ids.filter((id) => !uses[id]);
  const nm = (id) => M().methods[id].name;
  let msg = free.length ? `${free.map(nm).join(", ")}\n\n위 ${free.length}개를 삭제할까요?` : "";
  if (used.length) msg += `${msg ? "\n\n" : ""}기록에 쓰인 ${used.length}개는 삭제하지 않아요 (지난 기록의 카드 정보가 사라지지 않게):\n${used.map((id) => `${nm(id)} (${uses[id]}건)`).join(", ")}\n→ '사용 안 함'으로 두면 목록에서 숨겨져요.`;
  if (!free.length) { alert(msg); ui.selMethods = new Set(); return render(); }
  if (!confirm(msg)) return;
  for (const id of free) await store.setMaster(["methods", id], undefined);
  ui.selMethods = new Set();
  toast(`${free.length}개를 삭제했어요`); render();
}
function ensureMonthLines() {
  return Object.fromEntries(C.budgetLines(S, ui.ym).map((l, i) => [l.id, { ...l, order: l.order ?? i }]));
}
document.addEventListener("change", async (ev) => {
  const el = ev.target;
  if (redrawing) return;
  if (el.dataset.bank && modal && modal.kind === "account" && el.value === "__new") { // 새 은행: 목록에 추가하고 바로 선택
    const nm = (prompt("추가할 은행 이름을 적어주세요 (예: 케이뱅크)") || "").trim();
    readAccountForm();
    if (nm) { modal.a.bank = nm; const list = bankList(); if (!list.includes(nm)) await run(store.setMaster(["banks"], [...list, nm])); }
    else modal.a.bank = modal.a.bank === "__new" ? "" : modal.a.bank;
    redrawing = true; try { $("#modal-root").innerHTML = ""; drawAccountModal(); } finally { redrawing = false; } return;
  }
  if (el.dataset.achange && modal && modal.kind === "account") { redrawing = true; try { readAccountForm(); $("#modal-root").innerHTML = ""; drawAccountModal(); } finally { redrawing = false; } return; }
  if (el.dataset.mchange === "memo" && modal && modal.kind === "entry") { // 다시 그리지 않고 적립 계좌만 추천
    readEntryForm();
    const sel = $("form[data-form=entry] select[name=toId]");
    if (sel && !sel.value) { const m = meth(modal.e.methodId); const id = C.matchSavings(M(), [modal.e.memo, modal.e.minor], m && m.owner); if (id) { sel.value = id; modal.e.toId = id; } }
    return;
  }
  if (el.dataset.mchange === "amount" && modal && modal.kind === "entry") { // 다시 그리지 않고 미지급만 채움
    readEntryForm();
    const m = meth(modal.e.methodId), up = $("form[data-form=entry] input[name=unpaid]");
    if (m && m.type === "credit" && modal.isNew && up) { modal.e.unpaid = Math.max(0, (modal.e.amount || 0) - (modal.e.discount || 0)); up.value = modal.e.unpaid ? won(modal.e.unpaid) : ""; }
    return;
  }
  if (el.dataset.mchange === "copyFrom" && modal && modal.kind === "entry") {
    if (!el.value) return;
    const [ym, id] = el.value.split("|"); const src = S.months[ym] && S.months[ym].entries[id]; if (!src) return;
    modal.e = copyOf(src);
    redrawing = true; try { drawEntryModal(); } finally { redrawing = false; } return;
  }
  if (el.dataset.mchange && modal && modal.kind === "entry") {
    readEntryForm();
    if (el.dataset.mchange === "method") { const m = meth(modal.e.methodId), prev = meth(modal.prevMethod); if (m && m.accountId && (!modal.e.accountId || (prev && prev.accountId === modal.e.accountId))) modal.e.accountId = m.accountId; if (m && m.type === "credit" && modal.isNew) modal.e.unpaid = Math.max(0, (modal.e.amount || 0) - (modal.e.discount || 0)); }
    if (el.dataset.mchange === "major") { modal.e.minor = ""; const c = M().categories.expense.find((x) => x.name === modal.e.major); if (c && modal.isNew) modal.e.section = c.section || modal.e.section; }
    if (modal.e.section === "saving" && !modal.e.toId && ["method", "major"].includes(el.dataset.mchange)) {
      const m = meth(modal.e.methodId); modal.e.toId = C.matchSavings(M(), [modal.e.memo, modal.e.minor], m && m.owner);
    }
    if (el.dataset.mchange === "amount") { const m = meth(modal.e.methodId); if (m && m.type === "credit" && modal.isNew) modal.e.unpaid = Math.max(0, (modal.e.amount || 0) - (modal.e.discount || 0)); }
    redrawing = true; try { drawEntryModal(); } finally { redrawing = false; } return;
  }
  if (el.dataset.ledsort) { ui.ledSort = el.value; return render(); }
  if (el.dataset.yearsel) { try { localStorage.setItem(YEARS_KEY, el.value); } catch (e) { /* 저장 불가 */ } return render(); }
  if (el.dataset.sortsel) { const [key, dir] = el.value.split(":"); ui.sorts[el.dataset.sortsel] = key ? { key, dir: dir || "asc" } : null; return render(); }
  const k = el.dataset.change; if (!k) return;
  const d = el.dataset, m = M();
  const list = (v) => v.split(/[,\n]/).map((s) => s.trim()).filter(Boolean);
  switch (k) {
    case "reportExclude": return run(Promise.all([store.setMaster(["reportExclude"], el.value.split(/[,\n]/).map((x) => x.trim()).filter(Boolean)), store.setMaster(["reportExcludeVer"], 2)]), "저장했어요");
    case "ownerHex": return run(store.setMaster(["ownerColors", el.dataset.owner], el.value.toUpperCase()));
    case "payHex": return run(store.setMaster(["payColors", el.dataset.owner], el.value.toUpperCase()));
    case "themeColor": return run(store.setMaster(["themeColors", el.dataset.var], el.value.toUpperCase()));
    case "chartColor": { const c = chartColors(); c[Number(el.dataset.i)] = el.value.toUpperCase(); return run(store.setMaster(["chartColors"], c)); }
    case "note": return run(store.setMonth(ui.ym, ["notes", d.key], el.value), "저장했어요");
    case "budgetCell": {
      const lines = ensureMonthLines(); const l = lines[d.id]; if (!l) return;
      l[d.col] = d.col === "name" ? el.value : toNum(el.value);
      return run(store.setMonth(ui.ym, ["budget", "lines"], lines));
    }
    case "actualCell": {
      const lines = ensureMonthLines(); const l = lines[d.id]; if (!l) return;
      l.actual = { ...(l.actual || {}), [d.col]: toNum(el.value) };
      return run(store.setMonth(ui.ym, ["budget", "lines"], lines));
    }
    case "linkValue": if (modal && modal.kind === "link") { modal.value = el.value; linkModal(modal.id); } return;
    case "varBudget": return run(store.setMonth(ui.ym, ["budget", "variable"], toNum(el.value)));
    case "groupBudget": return run(store.setMonth(ui.ym, ["budget", "groupBudget", d.id], toNum(el.value)));
    case "salary": return run(store.setMaster(["tax", "salary", d.id], toNum(el.value)), "저장했어요");
    case "memberName": { const mem = m.members.map((x, i) => (i === Number(d.i) ? { ...x, name: el.value.trim() } : x)); return run(store.setMaster(["members"], mem), "저장했어요"); }
    case "goalNum": return run(store.setMaster(["goals", d.k], toNum(el.value)), "저장했어요");
    case "goalRate": return run(store.setMaster(["goals", "savingRate"], toNum(el.value) / 100), "저장했어요");
    case "goalList": return run(store.setMaster(["goals", d.k], el.value.split("\n").map((s) => s.trim()).filter(Boolean)), "저장했어요");
    case "selMethod": el.checked ? ui.selMethods.add(d.id) : ui.selMethods.delete(d.id); return render();
    case "selAllMethods": ui.selMethods = el.checked ? new Set(C.methodsList(m).map((x) => x.id)) : new Set(); return render();
    case "method": {
      const cur = m.methods[d.id];
      if (d.k === "name" || d.k === "owner") { // 이름 앞 "(이름)"은 구분에 맞춰 자동으로 붙음
        const owner = d.k === "owner" ? el.value : cur.owner;
        const base = stripOwner(d.k === "name" ? el.value : cur.name).trim();
        if (!base) { alert("결제수단 이름을 입력하세요"); return render(); }
        const name = withOwner(owner, base);
        if (C.methodsList(m).some((x) => x.id !== d.id && x.name === name)) { alert(`'${name}' 결제수단이 이미 있어요`); return render(); }
        return run(store.setMaster(["methods", d.id], { ...cur, owner, name }), "저장했어요");
      }
      const v = el.type === "checkbox" ? el.checked : d.k === "target" ? toNum(el.value) : el.value;
      return run(store.setMaster(["methods", d.id, d.k], v), "저장했어요");
    }
    case "incomeSubs": return run(store.setMaster(["categories", "income"], [{ name: "수입", subs: list(el.value) }]), "저장했어요");
    case "cat": { const c = m.categories.expense.map((x) => ({ ...x })); c[d.i][d.k] = d.k === "subs" ? list(el.value) : el.value; return run(store.setMaster(["categories", "expense"], c), "저장했어요"); }
    case "grp": {
      const g = m.budgetGroups.map((x) => ({ ...x, match: { ...x.match } })); const x = g[d.i];
      if (d.k === "field") x.match.field = el.value; else if (d.k === "values") x.match.values = list(el.value);
      else if (d.k === "fixed") x.fixed = el.checked; else if (d.k === "defaultBudget") x.defaultBudget = toNum(el.value); else x[d.k] = el.value;
      return run(store.setMaster(["budgetGroups"], g), "저장했어요");
    }
    case "defaultVar": return run(store.setMaster(["defaultVariableBudget"], toNum(el.value)), "저장했어요");
    case "bonus": { const b = m.bonusTable.map((x) => ({ ...x })); b[d.i][d.k] = d.k === "rate" ? toNum(el.value) / 100 : toNum(el.value); return run(store.setMaster(["bonusTable"], b), "저장했어요"); }
    case "taxList": return run(store.setMaster(["tax", d.k], list(el.value)), "저장했어요");
    case "importLedger": {
      const file = el.files[0]; el.value = ""; if (!file) return;
      try {
        const sheets = await readWorkbook(file);
        modal = { kind: "import", sheets, fileName: file.name, year: Number(ui.ym.slice(0, 4)), include: {} };
        importModal();
      } catch (e) { console.error(e); alert("엑셀을 읽지 못했어요: " + e.message + "\n(.xlsx 또는 .xlsm 파일만 가능해요. 예전 .xls라면 엑셀에서 다른 이름으로 저장 > .xlsx로 저장해 주세요)"); }
      return;
    }
    case "importYear": if (modal && modal.kind === "import") { modal.year = Number(el.value); modal.include = {}; importModal(); } return;
    case "importInclude": if (modal && modal.kind === "import") { modal.include[d.ym] = el.checked; importModal(); } return;
    case "importSeed": {
      const file = el.files[0]; if (!file) return;
      try {
        const obj = JSON.parse(await file.text());
        const master = obj.master && obj.months ? obj.master : obj;
        if (!master.categories || !master.accounts) throw new Error("가계부 초기 데이터 형식이 아니에요");
        if (S.master && !confirm("기존 마스터 데이터(분류·계좌·결제수단·예산 기본값·설정)를 이 파일로 바꿀까요? 내역은 그대로 남아요.")) return;
        await store.replaceMaster(master); toast("초기 데이터를 불러왔어요");
      } catch (e) { alert("불러오기 실패: " + e.message); }
      return;
    }
  }
});
document.addEventListener("submit", async (ev) => {
  ev.preventDefault();
  const f = ev.target;
  if (f.dataset.form === "entry") {
    readEntryForm();
    const e = cleanEntry(modal.e), er = validateEntry({ ...modal.e, ...e });
    if (Object.keys(er).length) return drawEntryModal(er);
    await run(store.saveEntry(e, modal.prevYm), "저장했어요");
    ui.ym = e.date.slice(0, 7);
    closeModal(); render();
  }
  if (f.dataset.form === "closeSav") {
    const id = modal.id, a = acc(id), fd = Object.fromEntries(new FormData(f));
    const principal = toNum(fd.principal), interest = toNum(fd.interest);
    if (!fd.toId) { $("#err-close").textContent = "받는 통장을 선택하세요"; return; }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(fd.date)) { $("#err-close").textContent = "날짜를 확인하세요"; return; }
    const by = user.displayName || user.email, now = new Date().toISOString();
    if (principal > 0) await run(store.saveEntry({ id: newId(), type: "transfer", date: fd.date, fromId: id, toId: fd.toId, amount: principal, memo: `${a.name} ${fd.status === "만기" ? "만기" : "해지"} 원금`, by, createdAt: now }));
    if (interest > 0) await run(store.saveEntry({ id: newId(), type: "income", section: "extra", major: "수입", minor: "이자", date: fd.date, accountId: fd.toId, amount: interest, memo: `${a.name} ${fd.status === "만기" ? "만기" : "해지"} 이자`, by, createdAt: now }));
    await run(store.setMaster(["accounts", id, "savings", "status"], fd.status), `${fd.status} 처리했어요`);
    closeModal(); return;
  }
  if (f.dataset.form === "account") {
    const a = readAccountForm();
    if (!stripOwner(a.name).trim()) { $("#err-name").textContent = "계좌명을 입력하세요"; return; }
    a.name = withOwner(a.owner, stripOwner(a.name));
    if (C.accountsList(M()).some((x) => x.id !== a.id && x.name === a.name)) { $("#err-name").textContent = `'${a.name}' 계좌가 이미 있어요`; return; }
    if (a.kind === "적금" && !a.savings) a.savings = { start: C.todayStr(), end: "", monthly: 0, rate: 0, tax: 0.154, method: "단리", payDay: 1, status: "진행" };
    if (a.kind !== "적금") delete a.savings;
    if (a.savings) a.savings.openEnded = !a.savings.end;
    const { id, ...data } = a;
    if (data.savings === undefined) delete data.savings;
    await run(store.setMaster(["accounts", id], data), "저장했어요");
    closeModal();
  }
});
// 금액 칸: 입력하는 동안 천 단위 쉼표를 바로 찍음 (커서 위치 유지)
document.addEventListener("input", (ev) => {
  const el = ev.target;
  if (!el.matches || !el.matches('input[inputmode="numeric"]:not([data-plain])')) return;
  const v = el.value, pos = el.selectionStart ?? v.length;
  const before = v.slice(0, pos).replace(/[^0-9]/g, "").length;
  const neg = /^\s*-/.test(v), digits = v.replace(/[^0-9]/g, "").replace(/^0+(?=\d)/, "");
  const out = (neg ? "-" : "") + (digits ? digits.replace(/\B(?=(\d{3})+(?!\d))/g, ",") : "");
  if (out === v) return;
  el.value = out;
  let p = 0, seen = 0;
  while (p < out.length && seen < before) { if (/\d/.test(out[p])) seen++; p++; }
  if (neg && before === 0) p = 1;
  try { el.setSelectionRange(p, p); } catch (e) { /* 일부 브라우저 */ }
});
document.addEventListener("keydown", (ev) => {
  if (ev.key === "Escape" && ui.monthPicker) { ui.monthPicker = false; return render(); }
  if (ev.key === "Escape" && $("#modal-root .modal")) closeModal();
});

// 홈 화면 앱(PWA): 앱 파일을 저장해 두고 빠르게 열기. 새 버전은 인터넷이 될 때 자동으로 받아요.
if ("serviceWorker" in navigator && location.protocol === "https:") navigator.serviceWorker.register("sw.js").catch(() => {});
