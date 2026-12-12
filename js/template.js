// 업로드용 엑셀 양식 만들기 — 현재 가계부의 결제수단·계좌·분류로 드롭다운을 채움
// 월 시트 구조는 엑셀 가계부 12월 시트와 같음 (importer.js가 읽는 형식)
import { Workbook, colName } from "./xlsxwrite.js";

const INK = "36344A", SUB = "7C7A90", YEL = "FFF9DB", GRAY = "F1EFF5";
const MINT = "DDF3E6", LAV = "E6DDF7", SKY = "DDEEFC", PINK = "FCE1EA";
const INC_HDR = [[2, "날짜"], [3, "대분류"], [4, "소분류"], [5, "계좌"], [6, "내용"], [8, "금액"]];
const EXP_HDR = [[10, "날짜"], [11, "구분"], [12, "결제 계좌"], [13, "대분류"], [14, "소분류"], [15, "지출 내용"], [17, "결제금액"], [18, "미지급"], [19, "할인"], [20, "실지출"], [21, "비고"]];
const WIDTHS = { 1: 2, 2: 11, 3: 8, 4: 14, 5: 16, 6: 20, 7: 2, 8: 12, 9: 3, 10: 11, 11: 18, 12: 16, 13: 12, 14: 14, 15: 20, 16: 2, 17: 11, 18: 10, 19: 9, 20: 11, 21: 16 };
const INC = [["고정수입", 3, 20, MINT], ["부가수입", 26, 30, MINT]];
const EXP = [["저축성지출", 3, 20, LAV], ["고정지출", 26, 30, SKY], ["변동지출", 59, 200, PINK]];

export function buildTemplate(master) {
  const wb = new Workbook();
  const sorted = (obj) => Object.values(obj || {}).filter((v) => v.active !== false).sort((a, b) => (a.order ?? 0) - (b.order ?? 0)).map((v) => v.name);
  const meths = sorted(master.methods), accs = sorted(master.accounts);
  const incs = ((master.categories.income || [])[0] || { subs: [] }).subs;
  const exps = master.categories.expense || [];

  // 안내
  const g = wb.add("안내"); g.grid = false; g.width(1, 2); g.width(2, 16); g.width(3, 92);
  const rows = [
    ["우리집 가계부 – 엑셀 업로드 양식", null],
    ["", null],
    ["사용 방법", "1월~12월 시트의 노란 칸에 내역을 적은 뒤, 웹 가계부 > 설정 > 데이터 백업·불러오기 > '엑셀에서 과거 내역 가져오기'로 이 파일을 올리세요."],
    ["", "올릴 때 미리보기에서 '이 엑셀의 연도'를 맞게 골라주세요. 시트 이름(1월~12월)이 월이 돼요."],
    ["칸 구성", "수입: 날짜 · 대분류 · 소분류 · 계좌 · 내용 · 금액   (고정수입 / 부가수입 표)"],
    ["", "지출: 날짜 · 구분(결제수단) · 결제 계좌 · 대분류 · 소분류 · 지출 내용 · 결제금액 · 미지급 · 할인 · 비고   (저축성 / 고정 / 변동지출 표)"],
    ["", "실지출(회색 칸)은 자동 계산이라 비워두면 돼요. 실지출 = 결제금액 − 할인"],
    ["드롭다운", "구분·결제 계좌·대분류·소분류·수입 소분류는 목록에서 고르세요. 목록은 '목록' 시트에 있고, 내려받은 시점의 웹 가계부 설정과 같아요."],
    ["", "목록에 없는 결제수단·계좌를 적으면 가져올 때 새로 추가돼요. 소분류는 대분류를 먼저 고르면 해당 항목만 나와요."],
    ["미지급", "아직 계좌에서 안 빠져나간 카드값이에요. 이미 결제됐으면 비워두세요."],
    ["주의", "• 표 제목(고정수입·저축성지출 등)과 머리글 행(날짜·구분…)은 지우거나 옮기지 마세요. 이 글자로 표를 찾아요."],
    ["", "• 날짜를 비우면 바로 위 행의 날짜를 써요.  • 같은 파일을 다시 올려도 같은 행은 덮어써져서 중복되지 않아요."],
    ["", "• 이 파일에는 계좌 이름이 들어 있으니 GitHub 등 공개된 곳에 올리지 마세요."],
    ["", null],
    ["예시 (지출)", "날짜 2026-12-02 · 구분 (준희)현대 신용 · 결제 계좌 (준희)우리 · 대분류 식비 · 소분류 카페 · 지출 내용 커피 · 결제금액 5,500 · 미지급 5,500 · 할인 500"],
    ["예시 (수입)", "날짜 2026-12-25 · 대분류 수입 · 소분류 (창민)급여 · 계좌 (창민)기업 · 내용 12월 월급 · 금액 3,000,000"],
  ];
  rows.forEach(([a, b], i) => {
    g.set(i + 2, 2, a, { bold: true, size: i === 0 ? 14 : 10, color: INK });
    if (b) g.set(i + 2, 3, b, { color: INK, wrap: true });
  });

  // 목록
  const L = wb.add("목록"); L.freeze = 2;
  const lists = [["결제수단", meths], ["계좌", accs], ["수입 소분류", incs], ["지출 대분류", exps.map((c) => c.name)]];
  lists.forEach(([h, vals], j) => {
    L.set(1, j + 1, h, { bold: true, fill: LAV }); L.width(j + 1, 22);
    vals.forEach((v, i) => L.set(i + 2, j + 1, v));
  });
  const start = 6;
  exps.forEach((c, j) => {
    L.set(1, start + j, c.name, { bold: true, fill: MINT }); L.width(start + j, 14);
    c.subs.forEach((v, i) => L.set(i + 2, start + j, v));
  });
  const lastCol = colName(start + Math.max(exps.length, 1) - 1);
  const end = (arr) => Math.max(arr.length + 1, 2);

  // 월 시트
  for (let mon = 1; mon <= 12; mon++) {
    const ws = wb.add(`${mon}월`); ws.grid = false; ws.freeze = 3;
    for (const [c, w] of Object.entries(WIDTHS)) ws.width(Number(c), w);
    ws.set(1, 2, `${mon}월 가계부`, { bold: true, size: 14, color: INK });
    ws.set(1, 10, "노란 칸에 입력 · 회색 실지출은 자동 계산 · 표 제목과 머리글 행은 지우거나 옮기지 마세요", { color: SUB });
    const section = (title, r, count, color, hdr, isInc) => {
      const c0 = hdr[0][0];
      ws.set(r, c0, title, { bold: true, size: 11, color: INK, fill: color });
      for (const [c, h] of hdr) ws.set(r + 1, c, h, { bold: true, color: INK, fill: color, border: true, align: "center" });
      const H = Object.fromEntries(hdr.map(([c, h]) => [h, c]));
      for (let i = 0; i < count; i++) {
        const rr = r + 2 + i;
        for (const [c, h] of hdr) {
          if (h === "실지출") ws.set(rr, c, { f: `IF(Q${rr}="","",Q${rr}-S${rr})` }, { fill: GRAY, border: true, fmt: "#,##0" });
          else if (h === "날짜") ws.set(rr, c, null, { fill: YEL, border: true, fmt: "yyyy-mm-dd" });
          else if (["금액", "결제금액", "미지급", "할인"].includes(h)) ws.set(rr, c, null, { fill: YEL, border: true, fmt: "#,##0" });
          else ws.set(rr, c, null, { fill: YEL, border: true });
        }
      }
      const rng = (h) => `${colName(H[h])}${r + 2}:${colName(H[h])}${r + 1 + count}`;
      ws.validation(rng("날짜"), "date", "36526", { operator: "greaterThan", error: "날짜 형식(예: 2026-12-02)으로 입력하세요", errorTitle: "날짜" });
      const num = (h) => ws.validation(rng(h), "decimal", "-1000000000", { operator: "between", formula2: "10000000000", error: "숫자만 입력하세요" });
      if (isInc) {
        ws.validation(rng("대분류"), "list", '"수입"');
        ws.validation(rng("소분류"), "list", `'목록'!$C$2:$C$${end(incs)}`);
        ws.validation(rng("계좌"), "list", `'목록'!$B$2:$B$${end(accs)}`);
        num("금액");
      } else {
        ws.validation(rng("구분"), "list", `'목록'!$A$2:$A$${end(meths)}`);
        ws.validation(rng("결제 계좌"), "list", `'목록'!$B$2:$B$${end(accs)}`);
        ws.validation(rng("대분류"), "list", `'목록'!$D$2:$D$${end(exps)}`);
        const m = `$M${r + 2}`;
        ws.validation(rng("소분류"), "list", `OFFSET('목록'!$F$1,1,MATCH(${m},'목록'!$F$1:$${lastCol}$1,0)-1,COUNTA(OFFSET('목록'!$F$1,1,MATCH(${m},'목록'!$F$1:$${lastCol}$1,0)-1,30,1)),1)`);
        ["결제금액", "미지급", "할인"].forEach(num);
      }
      const sc = H[isInc ? "금액" : "결제금액"], L2 = colName(sc);
      ws.set(r, sc, { f: `SUM(${L2}${r + 2}:${L2}${r + 1 + count})` }, { bold: true, fill: color, fmt: "#,##0" });
    };
    for (const [t, r, cnt, col] of INC) section(t, r, cnt, col, INC_HDR, true);
    for (const [t, r, cnt, col] of EXP) section(t, r, cnt, col, EXP_HDR, false);
  }
  return wb.toBlob();
}
