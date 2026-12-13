// 엑셀 가계부(12월 시트 형식) → 웹 가계부 거래로 변환
// 월 시트 이름: "1월" ~ "12월"
// 수입: 날짜 · 대분류 · 소분류 · 계좌 · 내용 · 금액        (고정수입 / 부가수입 구역)
// 지출: 날짜 · 구분 · 결제 계좌 · 대분류 · 소분류 · 지출 내용 · 결제금액 · 미지급 · 할인 · 실지출 · 비고
//       (저축성지출 / 고정지출 / 변동지출 구역)
import { serialToDate } from "./xlsx.js";
import { matchSavings, SAVINGS_CLOSE_MINORS } from "./calc.js";

const SECTIONS = { "고정수입": ["income", "fixed"], "부가수입": ["income", "extra"], "저축성지출": ["expense", "saving"], "고정지출": ["expense", "fixed"], "변동지출": ["expense", "variable"] };
const ownerOf = (name) => { const m = /^\((.+?)\)/.exec(name || ""); return m ? m[1] : "공용"; };
const clean = (v) => (typeof v === "string" ? v.replace(/\s+/g, " ").trim() : v);
const num = (v) => (typeof v === "number" ? v : Number(String(v ?? "").replace(/[^0-9.-]/g, "")) || 0);

export function parseLedger(sheets, year) {
  const months = {}; const skipped = [];
  for (const sh of sheets) {
    const m = /^\s*(\d{1,2})\s*월\s*$/.exec(sh.name); if (!m) continue;
    const mon = Number(m[1]); if (mon < 1 || mon > 12) continue;
    const ym = `${year}-${String(mon).padStart(2, "0")}`;
    // 구역 제목 찾기 (B~Z열)
    const marks = [];
    for (let r = 1; r <= sh.maxRow; r++) for (let c = 1; c <= 26; c++) {
      const v = clean(sh.get(r, c)); if (typeof v === "string" && SECTIONS[v]) marks.push({ r, c, name: v });
    }
    if (!marks.length) { skipped.push(`${sh.name}: 구역 제목(고정수입·변동지출 등)을 찾지 못함`); continue; }
    // 각 구역의 머리글 행('날짜'로 시작) 찾아 열 위치 읽기
    const sections = [];
    for (const mk of marks) {
      let hr = null;
      for (let r = mk.r; r <= Math.min(mk.r + 4, sh.maxRow); r++) if (clean(sh.get(r, mk.c)) === "날짜") { hr = r; break; }
      if (!hr) continue;
      const col = {};
      for (let c = mk.c; c <= mk.c + 14; c++) { const h = clean(sh.get(hr, c)); if (typeof h === "string" && !(h in col)) col[h] = c; }
      sections.push({ ...mk, hr, col, kind: SECTIONS[mk.name] });
    }
    const isNew = sections.some((s) => s.kind[0] === "expense" && s.col["결제 계좌"]);
    if (!isNew) { skipped.push(`${sh.name}: 12월 시트와 형식이 달라 건너뜀 (결제 계좌 열 없음)`); continue; }
    const entries = [];
    for (const s of sections) {
      // 같은 열에서 다음 구역 제목 전까지가 이 구역
      const next = sections.filter((x) => x.c === s.c && x.r > s.r).map((x) => x.r).sort((a, b) => a - b)[0] || sh.maxRow + 1;
      const [type, section] = s.kind; const C = s.col;
      let lastDate = null;
      for (let r = s.hr + 1; r < next; r++) {
        const amt = num(sh.get(r, type === "income" ? C["금액"] : C["결제금액"]));
        const dv = sh.get(r, C["날짜"]);
        let date = typeof dv === "number" ? serialToDate(dv) : typeof dv === "string" && /^\d{4}-\d{2}-\d{2}/.test(dv) ? dv.slice(0, 10) : null;
        if (date) lastDate = date;
        if (!amt) continue;
        let dateGuess = false;
        if (!date) { date = lastDate || `${ym}-01`; dateGuess = true; }
        // 날짜의 연·월은 시트 기준으로 맞춤 (시트 월과 다른 날짜는 경고)
        const warn = [];
        if (date.slice(0, 7) !== ym) { warn.push(`날짜 ${date}가 ${mon}월 시트에 있음`); date = `${ym}-${date.slice(8, 10)}`; }
        if (dateGuess) warn.push("날짜 없음 → 앞 행 날짜 사용");
        if (amt < 0) warn.push(`금액이 음수(${amt.toLocaleString("ko-KR")}원)`);
        const id = `x${ym.replace("-", "")}${s.name === "고정수입" ? "a" : s.name === "부가수입" ? "b" : s.name === "저축성지출" ? "c" : s.name === "고정지출" ? "d" : "e"}${r}`;
        if (type === "income" && SAVINGS_CLOSE_MINORS.includes(clean(sh.get(r, C["소분류"])))) {
          // 엑셀에선 적금 해지금을 수입으로 적었지만, 웹에선 이체로 넣어 수입이 부풀려지지 않게 함
          entries.push({ id, type: "transfer", section: null, date, accountName: clean(sh.get(r, C["계좌"])) || "", memo: String(clean(sh.get(r, C["내용"])) ?? "") || "적금 해지", amount: amt, row: r, warn, closing: true });
        } else if (type === "income") {
          entries.push({ id, type, section, date, major: clean(sh.get(r, C["대분류"])) || "수입", minor: clean(sh.get(r, C["소분류"])) || "", accountName: clean(sh.get(r, C["계좌"])) || "", memo: String(clean(sh.get(r, C["내용"])) ?? ""), amount: amt, row: r, warn });
        } else {
          entries.push({ id, type, section, date, methodName: clean(sh.get(r, C["구분"])) || "", accountName: clean(sh.get(r, C["결제 계좌"])) || "", major: clean(sh.get(r, C["대분류"])) || "", minor: clean(sh.get(r, C["소분류"])) || "", memo: String(clean(sh.get(r, C["지출 내용"])) ?? ""), amount: amt, unpaid: num(sh.get(r, C["미지급"])), discount: num(sh.get(r, C["할인"])), note: String(clean(sh.get(r, C["비고"])) ?? ""), row: r, warn });
        }
      }
    }
    if (entries.length) months[ym] = { sheet: sh.name, entries };
  }
  return { months, skipped };
}

// 이름 → id 연결, 없는 결제수단·계좌·분류 찾기
export function resolve(parsed, master) {
  const accByName = {}, methByName = {};
  for (const [id, a] of Object.entries(master.accounts || {})) accByName[clean(a.name)] = id;
  for (const [id, m] of Object.entries(master.methods || {})) methByName[clean(m.name)] = id;
  const majors = new Set((master.categories.expense || []).map((c) => c.name));
  const subs = new Set((master.categories.expense || []).flatMap((c) => c.subs));
  const incomeSubs = new Set(((master.categories.income || [])[0] || { subs: [] }).subs);
  const missing = { methods: new Set(), accounts: new Set(), majors: new Set(), minors: new Set(), noAccount: 0, noMethod: 0 };
  for (const mo of Object.values(parsed.months)) for (const e of mo.entries) {
    if (e.accountName && !accByName[e.accountName]) missing.accounts.add(e.accountName);
    if (!e.accountName) missing.noAccount++;
    if (e.closing) { e.fromId = matchSavings(master, [e.memo], ""); missing.closing = (missing.closing || 0) + 1; }
    if (e.type === "expense" && e.section === "saving") {
      e.toId = matchSavings(master, [e.memo, e.minor], ownerOf(e.methodName));
      missing.saving = (missing.saving || 0) + 1; if (e.toId) missing.savingLinked = (missing.savingLinked || 0) + 1;
    }
    if (e.type === "expense") {
      if (e.methodName && !methByName[e.methodName]) missing.methods.add(e.methodName);
      if (!e.methodName) missing.noMethod++;
      if (e.major && !majors.has(e.major)) missing.majors.add(e.major);
      if (e.minor && !subs.has(e.minor)) missing.minors.add(e.minor);
    } else if (e.minor && !incomeSubs.has(e.minor)) missing.minors.add(e.minor);
  }
  return { accByName, methByName, missing };
}

const typeOf = (n) => (/계좌이체/.test(n) ? "transfer" : /신용/.test(n) ? "credit" : /체크/.test(n) ? "debit" : /현금영수증/.test(n) ? "cash" : /포인트/.test(n) ? "point" : "other");

// 새로 만들 결제수단·계좌 + 최종 거래 목록
export function buildImport(parsed, master, res, by) {
  const newMethods = {}, newAccounts = {};
  const accId = { ...res.accByName }, methId = { ...res.methByName };
  let k = 0;
  for (const n of res.missing.accounts) { const id = "ai" + Date.now().toString(36) + k++; newAccounts[id] = { name: n, owner: ownerOf(n), kind: "입출금", bank: "", number: "", purpose: "", note: "엑셀 가져오기로 추가", opening: 0, openingMonth: "2026-12", order: 900 + k, active: true }; accId[n] = id; }
  for (const n of res.missing.methods) { const id = "mi" + Date.now().toString(36) + k++; newMethods[id] = { name: n, owner: ownerOf(n), type: typeOf(n), accountId: "", target: 0, order: 900 + k, active: true }; methId[n] = id; }
  const out = {};
  for (const [ym, mo] of Object.entries(parsed.months)) {
    out[ym] = {};
    for (const e of mo.entries) {
      const base = { id: e.id, type: e.type, date: e.date, memo: e.memo || "", amount: e.amount, by, createdAt: `import-${e.date}-${String(e.row).padStart(4, "0")}`, imported: true };
      out[ym][e.id] = e.type === "transfer"
        ? { ...base, fromId: e.fromId || "", toId: accId[e.accountName] || "" }
        : e.type === "income"
        ? { ...base, section: e.section, major: "수입", minor: e.minor, accountId: accId[e.accountName] || "" }
        : { ...base, section: e.section, methodId: methId[e.methodName] || "", accountId: accId[e.accountName] || "", major: e.major, minor: e.minor, discount: e.discount || 0, unpaid: e.unpaid || 0, note: e.note || "", ...(e.toId ? { toId: e.toId } : {}) };
    }
  }
  return { newMethods, newAccounts, entries: out };
}
