// 모든 계산 로직 (엑셀 수식을 옮긴 부분)
// S = { master, months: { "2026-12": { entries:{}, budget:{}, notes:{} } } }

export const todayStr = () => {
  const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
  return d.toISOString().slice(0, 10);
};
export const ymOf = (date) => date.slice(0, 7);
export const addMonths = (ym, k) => {
  let [y, m] = ym.split("-").map(Number); m += k - 1;
  y += Math.floor(m / 12); m = ((m % 12) + 12) % 12;
  return `${y}-${String(m + 1).padStart(2, "0")}`;
};
export const monthsBetween = (a, b) => { // a..b 포함
  const out = []; let x = a; let guard = 0;
  while (x <= b && guard++ < 600) { out.push(x); x = addMonths(x, 1); }
  return out;
};
const n = (v) => Number(v) || 0;
// 엑셀 DATEDIF(a, b, "m")
export function datedifM(a, b) {
  const [ay, am, ad] = a.split("-").map(Number), [by, bm, bd] = b.split("-").map(Number);
  return (by - ay) * 12 + (bm - am) - (bd < ad ? 1 : 0);
}
const plusDay = (d) => { const x = new Date(d + "T00:00:00Z"); x.setUTCDate(x.getUTCDate() + 1); return x.toISOString().slice(0, 10); };

// ── 거래 단위 금액
// 소비액(통계·예산용) = 결제금액 − 할인       (미지급도 쓴 날 소비로 봄)
// 출금액(계좌 잔액용) = 결제금액 − 할인 − 미지급 (미지급을 지우면 계좌에서 빠짐)
// 충전식 결제수단(이름에 '(충전)')은 할인 칸에 적은 금액을 빼지 않고 결제금액 전체를 소비로 봐요.
// (충전해 둔 페이로 낸 돈 → 계좌에서는 안 빠지지만 소비는 맞음. 충전 자체는 '페이머니 충전'으로 리포트에서 빠짐)
let chargeIds = new Set();
export function configure(master) {
  chargeIds = new Set(Object.entries((master && master.methods) || {}).filter(([, m]) => String(m.name || "").includes("(충전)")).map(([id]) => id));
}
export const isChargeMethod = (id) => chargeIds.has(id);
export const consume = (e) => n(e.amount) - (chargeIds.has(e.methodId) ? 0 : n(e.discount));
export const cashOut = (e) => n(e.amount) - n(e.discount) - n(e.unpaid);

export function entriesOf(S, ym) {
  const m = S.months[ym];
  return m && m.entries ? Object.values(m.entries) : [];
}
export function allEntries(S) {
  return Object.keys(S.months).sort().flatMap((ym) => entriesOf(S, ym));
}
export const sortByDate = (arr) => arr.slice().sort((a, b) => (a.date + (a.createdAt || "")).localeCompare(b.date + (b.createdAt || "")));

export const accountsList = (M) => Object.entries(M.accounts || {}).map(([id, a]) => ({ id, ...a })).sort((a, b) => n(a.order) - n(b.order));
export const methodsList = (M) => Object.entries(M.methods || {}).map(([id, m]) => ({ id, ...m })).sort((a, b) => n(a.order) - n(b.order));
export const isSavingsKind = (a) => a && (a.kind === "적금" || a.kind === "투자");

// ── 계좌 잔액 (계좌현황!J열)
// = 기초잔액 + 입금(수입) − 출금(지출) + 이체 입금 − 이체 출금   (기초잔액 기준월 이후 기록만)
export function accountBalance(S, acc) {
  let bal = n(acc.opening);
  const from = acc.openingMonth || "0000-00";
  for (const ym of Object.keys(S.months)) {
    if (ym < from) continue;
    for (const e of entriesOf(S, ym)) {
      if (e.type === "income" && e.accountId === acc.id) bal += n(e.amount);
      else if (e.type === "expense") {
        if (e.accountId === acc.id) bal -= cashOut(e);
        if (e.toId === acc.id) bal += cashOut(e); // 저축성지출로 적금·투자에 넣은 돈
      }
      else if (e.type === "transfer") {
        if (e.toId === acc.id) bal += n(e.amount);
        if (e.fromId === acc.id) bal -= n(e.amount);
      }
    }
  }
  return bal;
}

// 계좌 하나의 입출금 내역 (기준월 이후, 오래된 순) — 잔액 관리용
export function accountMovements(S, acc) {
  const from = acc.openingMonth || "0000-00", out = [];
  for (const ym of Object.keys(S.months).sort()) {
    if (ym < from) continue;
    for (const e of entriesOf(S, ym)) {
      const push = (sign, amount, label) => { if (amount) out.push({ e, ym, date: e.date, sign, amount, label }); }; // 0원(전액 미지급)은 제외
      if (e.type === "income" && e.accountId === acc.id) push(1, n(e.amount), e.memo || e.minor || "수입");
      if (e.type === "expense" && e.accountId === acc.id) push(-1, cashOut(e), e.memo || e.minor || "지출");
      if (e.type === "expense" && e.toId === acc.id) push(1, cashOut(e), e.memo || "저축성지출");
      if (e.type === "transfer" && e.toId === acc.id) push(1, n(e.amount), e.memo || "이체 입금");
      if (e.type === "transfer" && e.fromId === acc.id) push(-1, n(e.amount), e.memo || "이체 출금");
    }
  }
  out.sort((a, b) => (a.date + (a.e.createdAt || "")).localeCompare(b.date + (b.e.createdAt || "")));
  let bal = n(acc.opening);
  for (const m of out) { bal += m.sign * m.amount; m.balance = bal; }
  return out;
}
export function assetSummary(S) {
  const res = { cash: 0, savings: 0, invest: 0, other: 0, byOwner: {}, list: [] };
  for (const a of accountsList(S.master)) {
    if (a.active === false) continue;
    const bal = accountBalance(S, a);
    res.list.push({ ...a, balance: bal });
    if (a.kind === "적금") res.savings += bal;
    else if (a.kind === "투자") res.invest += bal;
    else if (a.kind === "기타 자산") { res.other += bal; continue; } // 보증금 등: 현금성 자산에서 제외
    else res.cash += bal;
    res.byOwner[a.owner] = (res.byOwner[a.owner] || 0) + bal;
  }
  res.total = res.cash + res.savings + res.invest;
  return res;
}

// ── 적금 (적금관리 시트)
export function savingsInfo(S, acc, today = todayStr()) {
  const sv = acc.savings || {};
  const start = sv.start || today, end = sv.end || "";
  const nowYm = ymOf(today);
  const total = end ? datedifM(start, plusDay(end)) : null; // 가입기간(개월) = DATEDIF(가입일, 만기일+1, "m")
  const deposits = {}; // ym -> 납입액
  for (const ym of Object.keys(S.months)) {
    for (const e of entriesOf(S, ym)) {
      if (e.type === "transfer" && e.toId === acc.id) deposits[ym] = (deposits[ym] || 0) + n(e.amount);
      if (e.type === "income" && e.accountId === acc.id) deposits[ym] = (deposits[ym] || 0) + n(e.amount);
      if (e.type === "expense" && e.toId === acc.id) deposits[ym] = (deposits[ym] || 0) + cashOut(e);
    }
  }
  // 납입 누락 알림: 기준월(openingMonth)부터 이번 달까지, 납입일이 지났는데 기록이 없거나 부족한 달
  const alerts = [];
  const closed = sv.status === "해지" || sv.status === "만기";
  if (!closed && n(sv.monthly) > 0) {
    const lastYm = end ? (addMonths(ymOf(end), -1) < nowYm ? addMonths(ymOf(end), -1) : nowYm) : nowYm;
    for (const ym of monthsBetween(acc.openingMonth || ymOf(start), lastYm)) {
      const day = String(Math.min(n(sv.payDay) || 1, 28)).padStart(2, "0");
      const due = `${ym}-${day}`;
      if (due > today) continue;
      if (total != null && monthsBetween(ymOf(start), ym).length > total) continue; // 납입 횟수를 다 채운 뒤
      if (ym < ymOf(start)) continue;
      const paid = deposits[ym] || 0;
      if (paid < n(sv.monthly)) alerts.push({ ym, due, paid, need: n(sv.monthly) - paid });
    }
  }
  const balance = accountBalance(S, acc);
  const moves = accountMovements(S, acc);
  const inflow = moves.filter((m) => m.sign > 0).reduce((t, m) => t + m.amount, 0);
  const outflow = moves.filter((m) => m.sign < 0).reduce((t, m) => t + m.amount, 0);
  // 만기 예상 (엑셀 Q·R·S열과 동일한 공식)
  let interest = 0, principal = 0;
  if (total && n(sv.monthly)) {
    const r = n(sv.rate), k = n(sv.monthly);
    principal = k * total;
    if (sv.method === "월복리") {
      const i = r / 12; // -FV(i, n, k, 0, 1) - k*n  (기초 납입)
      interest = i ? k * ((Math.pow(1 + i, total) - 1) / i) * (1 + i) - principal : 0;
    } else {
      interest = k * ((total * (total + 1)) / 2) * (r / 12);
    }
  }
  const afterTax = interest * (1 - n(sv.tax));
  const elapsed = total ? Math.min(total, Math.max(0, total - (end < today ? 0 : datedifM(today, end)))) : null; // 엑셀: 가입기간 − 남은기간
  return {
    total, elapsed, remain: total != null ? Math.max(0, total - elapsed) : null,
    balance, deposits, alerts, principal, interest, afterTax, moves, inflow, outflow,
    flex: sv.flex != null ? !!sv.flex : !!sv.openEnded,
    expected: total ? principal + afterTax : null,
    term: total == null ? "자유" : total > 37 ? "장기" : total < 36 ? "단기" : "중기",
    matured: !!end && end < today,
  };
}

// ── 월 요약 (12월!C5~C7 + 대시보드)
// 리포트에서 뺄 기록: 이월·보증금처럼 실제 벌거나 쓴 돈이 아닌 것 (계좌 잔액에는 그대로 반영)
// 페이머니 충전: 은행 돈을 페이로 옮긴 것이라 수입·소비가 아님 (실제 사용은 페이로 결제한 기록에서 잡힘)
export const DEFAULT_REPORT_EXCLUDE = ["이월", "보증금", "페이머니 충전"];
export function reportExcludeKeys(master) {
  let keys = Array.isArray(master.reportExclude) ? master.reportExclude.slice() : DEFAULT_REPORT_EXCLUDE.slice();
  if (Array.isArray(master.reportExclude) && master.reportExcludeVer !== 2 && !keys.includes("페이머니 충전")) keys.push("페이머니 충전"); // 예전에 저장한 목록에도 추가
  return keys;
}
export function reportExcluded(master, e) {
  if (e.type === "transfer") return false;
  const keys = reportExcludeKeys(master).map((k) => String(k).trim()).filter(Boolean);
  return keys.some((k) => e.minor === k || e.major === k || String(e.memo || "").includes(k));
}
export function monthSummary(S, ym) {
  const accs = S.master.accounts || {};
  const r = { incomeFixed: 0, incomeExtra: 0, saving: 0, fixed: 0, variable: 0, unpaid: 0, transferSaving: 0, byMajor: {}, excludedIn: 0, excludedOut: 0 };
  for (const e of entriesOf(S, ym)) {
    if (reportExcluded(S.master, e)) { if (e.type === "income") r.excludedIn += n(e.amount); else r.excludedOut += consume(e); r.unpaid += n(e.unpaid); continue; }
    if (e.type === "income") { if (e.section === "extra") r.incomeExtra += n(e.amount); else r.incomeFixed += n(e.amount); }
    else if (e.type === "expense") {
      const c = consume(e);
      if (e.section === "saving") r.saving += c; else if (e.section === "fixed") r.fixed += c; else r.variable += c;
      r.unpaid += n(e.unpaid);
      if (e.section !== "saving") r.byMajor[e.major || "미분류"] = (r.byMajor[e.major || "미분류"] || 0) + c;
    } else if (e.type === "transfer") {
      const to = accs[e.toId], from = accs[e.fromId];
      if (isSavingsKind(to) && !isSavingsKind(from)) r.transferSaving += n(e.amount);
      // 적금·투자에서 꺼내는 이체(만기·해지·인출)는 리포트에 넣지 않음 — 잔액에만 반영
    }
  }
  r.income = r.incomeFixed + r.incomeExtra;
  r.consume = r.fixed + r.variable;           // 소비성 지출
  r.savingTotal = r.saving + r.transferSaving; // 저축 (저축성지출 + 적금·투자 이체)
  r.left = r.income - r.consume - r.savingTotal;
  r.savingRate = r.income ? r.savingTotal / r.income : 0;
  return r;
}

// ── 무지출 달력 (12월!B11:H28, 변동지출 기준)
export function calendar(S, ym, today = todayStr()) {
  const [y, m] = ym.split("-").map(Number);
  const first = new Date(y, m - 1, 1), days = new Date(y, m, 0).getDate();
  const byDay = {};
  for (const e of entriesOf(S, ym)) if (e.type === "expense" && e.section === "variable" && !reportExcluded(S.master, e)) byDay[e.date] = (byDay[e.date] || 0) + consume(e);
  const cells = [];
  for (let i = 0; i < first.getDay(); i++) cells.push(null);
  let noSpend = 0;
  for (let d = 1; d <= days; d++) {
    const ds = `${ym}-${String(d).padStart(2, "0")}`;
    const amt = byDay[ds] || 0;
    const ns = amt === 0 && ds < today;
    if (ns) noSpend++;
    cells.push({ d, ds, amt, noSpend: ns, future: ds > today });
  }
  return { cells, noSpend };
}

// ── 예산 그룹 매칭 (12월 '소비성 지출 분석' 표)
// 예산 그룹에 들어가는 내역 (금액 포함)
export function groupEntries(S, ym, g) {
  const accs = S.master.accounts || {};
  const mt = g.match || {}, v = mt.values || [], out = [];
  for (const e of entriesOf(S, ym)) {
    if (reportExcluded(S.master, e)) continue;
    if (mt.field === "saving") {
      if (e.type === "expense" && e.section === "saving") out.push({ e, amt: n(e.amount) });
      else if (e.type === "transfer" && isSavingsKind(accs[e.toId]) && !isSavingsKind(accs[e.fromId])) out.push({ e, amt: n(e.amount) });
      continue;
    }
    if (e.type !== "expense") continue;
    if ((mt.field === "major" && v.includes(e.major)) || (mt.field === "minor" && v.includes(e.minor)) ||
        (mt.field === "account" && accs[e.accountId] && v.includes(accs[e.accountId].name)) || (mt.field === "section" && v.includes(e.section))) out.push({ e, amt: n(e.amount) });
  }
  return out;
}
function groupActual(S, ym, g) { return groupEntries(S, ym, g).reduce((t, x) => t + x.amt, 0); }

// ── 예산 항목별 실제 금액 (연결된 소분류·키워드로 자동, 아니면 직접 입력)
export const linkTokens = (link) => String(link || "").split(",").map((t) => t.trim()).filter(Boolean);
export function entryOwnerKey(master, e) {
  const accs = master.accounts || {}, meths = master.methods || {};
  const owner = e.type === "transfer" ? (accs[e.fromId] || {}).owner : ((meths[e.methodId] || {}).owner || (accs[e.accountId] || {}).owner);
  const m = (master.members || []).find((x) => x.name === owner);
  return m ? m.id : "common";
}
function lineHit(master, tokens, e) {
  const accs = master.accounts || {};
  const toName = e.toId && accs[e.toId] ? accs[e.toId].name : "";
  return tokens.some((t) => e.minor === t || (e.memo || "").includes(t) || toName.includes(t));
}
export function budgetActuals(S, ym) {
  const M = S.master, lines = budgetLines(S, ym), keys = ["common", ...M.members.map((m) => m.id)];
  const accs = M.accounts || {};
  const cands = entriesOf(S, ym).filter((e) => e.type === "expense" || (e.type === "transfer" && isSavingsKind(accs[e.toId]) && !isSavingsKind(accs[e.fromId])));
  const amtOf = (e) => n(e.amount); // 예산 실적 = 결제금액 (할인은 빼지 않음)
  const taken = new Set(), byLine = {};
  const groupCands = {};
  for (const g of M.budgetGroups || []) if (g.match && g.match.field !== "none") groupCands[g.id] = groupEntries(S, ym, g).map((x) => x.e);
  const gById = Object.fromEntries((M.budgetGroups || []).map((g) => [g.id, g]));
  const take = (r, e) => { taken.add(e.id); const a = amtOf(e), k = entryOwnerKey(M, e); r[k in r ? k : "common"] += a; r.total += a; r.entries.push(e); };
  // 이름 비교는 띄어쓰기·대소문자 무시
  const nz = (v) => String(v || "").replace(/\s+/g, "").toLowerCase();
  const res = {};
  for (const l of lines) { const r = { linked: false, entries: [], total: 0 }; for (const k of keys) r[k] = 0; res[l.id] = r; }
  const isMajorGroup = (l) => { const g = gById[l.group]; return !!(g && g.match && g.match.field === "major"); };
  const hasManual = (l) => { const a = l.actual || {}; return keys.some((k) => a[k] != null && a[k] !== ""); };
  // 1) 직접 연결한 항목 (위에 있는 항목부터)
  for (const l of lines) {
    const toks = linkTokens(l.link); if (!toks.length) continue;
    const r = res[l.id], tz = toks.map(nz); r.linked = true;
    // 항목은 자기 그룹에 속한 내역 안에서 찾음 (예: 저축성지출 그룹의 '여행' → 여행적금 납입만)
    for (const e of groupCands[l.group] || cands) if (!taken.has(e.id) && (lineHit(M, toks, e) || tz.includes(nz(e.minor)))) take(r, e);
    // 대분류로 묶는 그룹은 연결한 소분류가 다른 대분류에 있어도 가져옴 (예: 교통비 → 유류교통비 › 버스/지하철)
    if (isMajorGroup(l)) for (const e of cands) if (!taken.has(e.id) && e.type === "expense" && tz.includes(nz(e.minor))) take(r, e);
  }
  // 2) 연결을 안 정한 항목: 이름 = 소분류인 지출 (예: '유독', '아이클라우드')
  const autoLines = lines.filter((l) => !linkTokens(l.link).length && !hasManual(l));
  for (const l of autoLines) {
    const nm = nz(l.name), r = res[l.id];
    const pool = isMajorGroup(l) ? cands : groupCands[l.group] || cands;
    for (const e of pool) if (!taken.has(e.id) && e.type === "expense" && nz(e.minor) === nm) take(r, e);
  }
  // 3) 그래도 남은 것: 이름 = 대분류인 지출 (예: '통신비') — 소분류로 먼저 가져간 건 빼고
  for (const l of autoLines) {
    const nm = nz(l.name), r = res[l.id];
    for (const e of groupCands[l.group] || cands) if (!taken.has(e.id) && e.type === "expense" && nz(e.major) === nm) take(r, e);
  }
  for (const l of autoLines) { const r = res[l.id]; if (r.entries.length) { r.linked = true; r.auto = true; } }
  for (const l of lines) {
    const r = res[l.id];
    if (!r.linked) {
      const act = l.actual || {};
      for (const k of keys) { r[k] = n(act[k]); r.total += r[k]; }
      r.manual = keys.some((k) => act[k] != null && act[k] !== "");
    }
    byLine[l.id] = r;
  }
  // 그룹 안에서 어느 항목에도 연결되지 않은 지출
  const unlinked = {};
  for (const g of M.budgetGroups || []) {
    if (!g.fixed || !g.match || g.match.field === "none") continue;
    const r = { total: 0, entries: [] }; for (const k of keys) r[k] = 0;
    for (const { e, amt } of groupEntries(S, ym, g)) {
      if (taken.has(e.id)) continue;
      const k = entryOwnerKey(M, e); r[k in r ? k : "common"] += amt; r.total += amt; r.entries.push(e);
    }
    unlinked[g.id] = r;
  }
  return { byLine, unlinked, keys };
}
// 항목 이름으로 연결 추천: 같은(포함되는) 소분류가 있으면 그것, 없으면 괄호를 뺀 이름
export function suggestLink(master, name) {
  const clean = String(name || "").replace(/\(.*?\)/g, "").replace(/통장|계좌$/g, "").trim();
  if (!clean) return "";
  const subs = (master.categories.expense || []).flatMap((c) => c.subs);
  const exact = subs.find((s2) => s2 === clean); if (exact) return exact;
  const part = subs.find((s2) => s2.length >= 2 && clean.includes(s2)); if (part) return part; // 예: 실손보험 → 보험
  // 적금·투자 계좌 이름과 겹치면 (예: 청년도약계좌 → '청년도약') 그 이름으로
  const acc = Object.values(master.accounts || {}).find((a) => (a.kind === "적금" || a.kind === "투자") && clean.length >= 2 && a.name.replace(/^\(.+?\)/, "").replace(/\s|계좌|통장/g, "").includes(clean.replace(/\s/g, "")));
  if (acc) return clean;
  return ""; // 단서가 없으면 추천하지 않음 (직접 입력으로 남김)
}
// 예산 항목 연결은 이름 기준으로 모든 달에 공통 (master.budgetLinks[이름]). 없으면 예전처럼 그 달 값.
export const lineKey = (name) => String(name || "").trim();
export function lineLink(master, l) {
  const bl = master.budgetLinks || {}, k = lineKey(l.name);
  return Object.prototype.hasOwnProperty.call(bl, k) ? bl[k] || "" : l.link || "";
}
export function budgetLines(S, ym) {
  const b = S.months[ym] && S.months[ym].budget;
  const raw = b && b.lines ? Object.values(b.lines).sort((x, y) => (x.order ?? 0) - (y.order ?? 0) || String(x.id).localeCompare(String(y.id)))
    : (S.master.budgetTemplate || []).map((l, i) => ({ ...l, order: i }));
  const bl = S.master.budgetLinks || {};
  return raw.map((l) => ({ ...l, link: lineLink(S.master, l), linkSet: Object.prototype.hasOwnProperty.call(bl, lineKey(l.name)) || !!l.link }));
}
export const lineTotal = (l) => n(l.common) + n(l.junhee) + n(l.changmin);
export function groupBudget(S, ym, g) {
  const b = S.months[ym] && S.months[ym].budget;
  if (b && b.groupBudget && b.groupBudget[g.id] != null) return n(b.groupBudget[g.id]);
  const lines = budgetLines(S, ym).filter((l) => l.group === g.id);
  if (lines.length) return lines.reduce((s, l) => s + lineTotal(l), 0);
  return n(g.defaultBudget);
}
export function budgetAnalysis(S, ym) {
  const prev = addMonths(ym, -1);
  return (S.master.budgetGroups || []).map((g) => {
    const actual = groupActual(S, ym, g), budget = groupBudget(S, ym, g), prevActual = groupActual(S, prev, g);
    return { ...g, actual, budget, remain: budget - actual, prevActual, diff: actual - prevActual };
  });
}
export function fixedBudgetTotal(S, ym) { // 12월!M61 총 예산 = 고정성 그룹(주거비·보험·기부·개인고정비 …)
  return (S.master.budgetGroups || []).filter((g) => g.fixed && g.match && g.match.field !== "saving" && g.match.field !== "none")
    .reduce((s, g) => s + groupBudget(S, ym, g), 0);
}
export function variableBudget(S, ym) {
  const b = S.months[ym] && S.months[ym].budget;
  return b && b.variable != null ? n(b.variable) : n(S.master.defaultVariableBudget);
}

// ── 예산표 (예산 시트: 공용·준희·창민)
export function bonusDeduction(table, bonus) {
  for (const t of table || []) {
    if (t.upTo == null) return n(t.fixed);
    if (bonus <= n(t.upTo)) return bonus * n(t.rate);
  }
  return 0;
}
export function budgetSheet(S, ym) {
  const M = S.master;
  const cols = [{ key: "common", name: "공용" }, ...M.members.map((m) => ({ key: m.id, name: m.name }))];
  const lines = budgetLines(S, ym);
  const groups = (M.budgetGroups || []).filter((g) => g.fixed);
  const inc = {}, bonus = {}, deduct = {}, fixed = {}, toCommon = {};
  for (const c of cols) { inc[c.key] = 0; bonus[c.key] = 0; }
  for (const e of entriesOf(S, ym)) {
    if (e.type !== "income") continue;
    for (const m of M.members) {
      if (e.minor === `(${m.name})급여`) inc[m.id] += n(e.amount);
      if (e.minor === `(${m.name})상여`) bonus[m.id] += n(e.amount);
    }
  }
  for (const c of cols) {
    fixed[c.key] = lines.filter((l) => groups.some((g) => g.id === l.group)).reduce((s, l) => s + n(l[c.key]), 0);
    deduct[c.key] = c.key === "common" ? 0 : bonusDeduction(M.bonusTable, bonus[c.key]);
    toCommon[c.key] = inc[c.key] + bonus[c.key] - deduct[c.key] - fixed[c.key];
  }
  return { cols, lines, groups, inc, bonus, deduct, fixed, toCommon };
}

// ── 카드 실적 (12월 '카드 실적' 표)
export function cardPerformance(S, ym) {
  const rows = methodsList(S.master).filter((m) => m.active !== false).map((m) => ({ ...m, spent: 0, unpaid: 0, count: 0 }));
  const idx = Object.fromEntries(rows.map((r) => [r.id, r]));
  for (const e of entriesOf(S, ym)) {
    if (e.type !== "expense" || !idx[e.methodId]) continue;
    idx[e.methodId].spent += n(e.amount); // 카드 실적 = 결제금액 총액 (할인은 빼지 않음, 엑셀 12월 시트와 동일)
    idx[e.methodId].unpaid += n(e.unpaid);
    idx[e.methodId].count++;
  }
  return rows.map((r) => ({ ...r, gap: r.spent - n(r.target) }));
}

// ── 연말정산: 사람별 연간 사용액 유형 합계 + 소득공제 예상 (2026년 귀속 기준, 참고용)
export function taxUsage(S, year, memberName) {
  const M = S.master, T = M.tax || {};
  const methods = M.methods || {};
  const u = { credit: 0, debit: 0, cash: 0, transit: 0, culture: 0, excluded: 0, other: 0 };
  for (const ym of Object.keys(S.months)) {
    if (!ym.startsWith(year)) continue;
    for (const e of entriesOf(S, ym)) {
      if (e.type !== "expense") continue;
      const m = methods[e.methodId];
      if (!m || m.owner !== memberName) continue;
      const amt = consume(e);
      if (reportExcluded(M, e)) { u.excluded += amt; continue; } // 페이머니 충전 등: 실제 사용은 충전금으로 결제할 때 잡힘
      if (!["credit", "debit", "cash"].includes(m.type)) { u.other += amt; continue; }
      if ((T.excludedMajors || []).includes(e.major) || (T.excludedMinors || []).includes(e.minor)) { u.excluded += amt; continue; }
      if ((T.transitMinors || []).includes(e.minor)) u.transit += amt;
      else if ((T.cultureMinors || []).includes(e.minor)) u.culture += amt;
      else u[m.type] += amt;
    }
  }
  return u;
}
export function taxDeduction(u, salary) {
  salary = n(salary);
  if (!salary) return null;
  const low = salary <= 70000000;
  const parts = [
    { k: "credit", amt: u.credit + (low ? 0 : 0), rate: 0.15 },
    { k: "debit", amt: u.debit + u.cash + (low ? 0 : u.culture), rate: 0.3 },
    { k: "culture", amt: low ? u.culture : 0, rate: 0.3 },
    { k: "transit", amt: u.transit, rate: 0.4 },
  ];
  const totalUse = parts.reduce((s, p) => s + p.amt, 0);
  let th = salary * 0.25;
  const threshold = th;
  for (const p of parts) { const used = Math.min(p.amt, th); p.rest = p.amt - used; th -= used; } // 신용카드부터 문턱 차감
  const raw = parts.reduce((s, p) => s + p.rest * p.rate, 0);
  const basicLimit = low ? 3000000 : 2500000, extraLimit = low ? 3000000 : 2000000;
  const basic = Math.min(raw, basicLimit);
  const extraBase = parts.filter((p) => p.k === "culture" || p.k === "transit").reduce((s, p) => s + p.rest * p.rate, 0);
  const extra = Math.max(0, Math.min(raw - basic, extraBase, extraLimit));
  return { totalUse, threshold, short: Math.max(0, threshold - totalUse), raw, basic, extra, total: basic + extra, basicLimit, extraLimit, parts };
}

// ── 연간 리포트 (연간_* 시트들)
export function yearly(S, year) {
  const months = Array.from({ length: 12 }, (_, i) => `${year}-${String(i + 1).padStart(2, "0")}`);
  const sums = months.map((ym) => monthSummary(S, ym));
  const majors = (S.master.categories.expense || []).map((c) => c.name).filter((x) => x !== "저축성지출");
  const byMajor = majors.map((name) => ({ name, vals: sums.map((s) => s.byMajor[name] || 0) }));
  const incomeBy = {};
  const methodBy = {};
  months.forEach((ym, i) => {
    for (const e of entriesOf(S, ym)) {
      if (reportExcluded(S.master, e)) continue;
      if (e.type === "income") { incomeBy[e.minor || "기타"] = incomeBy[e.minor || "기타"] || Array(12).fill(0); incomeBy[e.minor || "기타"][i] += n(e.amount); }
      if (e.type === "expense" && e.methodId) { methodBy[e.methodId] = methodBy[e.methodId] || Array(12).fill(0); methodBy[e.methodId][i] += consume(e); }
    }
  });
  return { months, sums, byMajor, incomeBy, methodBy };
}

// ── 미지급 목록
export function unpaidList(S) {
  return sortByDate(allEntries(S).filter((e) => e.type === "expense" && n(e.unpaid) > 0));
}

// 저축성지출의 '지출 내용'·소분류로 적립 계좌(적금·투자) 추측: 이름이 겹치고 주인이 같은 계좌가 하나일 때만
export function matchSavings(master, texts, owner) {
  const norm = (v) => String(v || "").replace(/^\(.+?\)/, "").replace(/\s|계좌|통장|적금/g, "");
  const cands = Object.entries(master.accounts || {}).filter(([, a]) => (a.kind === "적금" || a.kind === "투자") && a.active !== false);
  for (const t of texts) {
    const k = norm(t); if (k.length < 2) continue;
    let hit = cands.filter(([, a]) => { const an = norm(a.name); return an.length >= 2 && (an.includes(k) || k.includes(an)); });
    if (owner) { const own = hit.filter(([, a]) => a.owner === owner); if (own.length) hit = own; }
    if (hit.length === 1) return hit[0][0];
  }
  return "";
}

export const SAVINGS_CLOSE_MINORS = ["예/적금 해지"]; // 수입이 아니라 이체로 기록해야 하는 소분류
