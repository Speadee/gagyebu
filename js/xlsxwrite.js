// 아주 작은 엑셀(.xlsx) 만들기 도구 — 외부 라이브러리 없이 브라우저에서 동작
// 지원: 문자열·숫자·날짜·수식, 셀 서식(글꼴·채우기·테두리·숫자형식·정렬), 열 너비, 틀 고정, 데이터 유효성(드롭다운)

const enc = new TextEncoder();
const x = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
export const colName = (n) => { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
export const dateSerial = (iso) => (Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 86400000;

// ── 서식 등록
class Styles {
  constructor() {
    this.fonts = ['<font><sz val="10"/><name val="맑은 고딕"/><family val="2"/></font>'];
    this.fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
    this.borders = ["<border><left/><right/><top/><bottom/><diagonal/></border>"];
    this.numFmts = []; this.xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']; this.keys = { "": 0 };
  }
  idx(list, xml) { let i = list.indexOf(xml); if (i < 0) { list.push(xml); i = list.length - 1; } return i; }
  get(s = {}) {
    const key = JSON.stringify(s); if (key in this.keys) return this.keys[key];
    const font = this.idx(this.fonts, `<font>${s.bold ? "<b/>" : ""}<sz val="${s.size || 10}"/>${s.color ? `<color rgb="FF${s.color}"/>` : ""}<name val="맑은 고딕"/><family val="2"/></font>`);
    const fill = s.fill ? this.idx(this.fills, `<fill><patternFill patternType="solid"><fgColor rgb="FF${s.fill}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
    const side = '<{t} style="thin"><color rgb="FFE3DFEA"/></{t}>';
    const border = s.border ? this.idx(this.borders, `<border>${["left", "right", "top", "bottom"].map((t) => side.replace(/\{t\}/g, t)).join("")}<diagonal/></border>`) : 0;
    let numFmt = 0;
    if (s.fmt === "#,##0") numFmt = 3;
    else if (s.fmt) { let i = this.numFmts.indexOf(s.fmt); if (i < 0) { this.numFmts.push(s.fmt); i = this.numFmts.length - 1; } numFmt = 164 + i; }
    const align = s.align || s.wrap ? `<alignment${s.align ? ` horizontal="${s.align}"` : ""}${s.wrap ? ' wrapText="1" vertical="top"' : ""}/>` : "";
    this.xfs.push(`<xf numFmtId="${numFmt}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"${numFmt ? ' applyNumberFormat="1"' : ""}${font ? ' applyFont="1"' : ""}${fill ? ' applyFill="1"' : ""}${border ? ' applyBorder="1"' : ""}${align ? ' applyAlignment="1">' + align + "</xf>" : "/>"}`);
    return (this.keys[key] = this.xfs.length - 1);
  }
  xml() {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${this.numFmts.length ? `<numFmts count="${this.numFmts.length}">${this.numFmts.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${x(f)}"/>`).join("")}</numFmts>` : ""}<fonts count="${this.fonts.length}">${this.fonts.join("")}</fonts><fills count="${this.fills.length}">${this.fills.join("")}</fills><borders count="${this.borders.length}">${this.borders.join("")}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${this.xfs.length}">${this.xfs.join("")}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  }
}

// ── 시트
export class Sheet {
  constructor(name, book) { this.name = name; this.book = book; this.rows = new Map(); this.cols = {}; this.dvs = []; this.freeze = null; this.grid = true; }
  set(r, c, v, style) { // v: 문자열 | 숫자 | {f:"수식"} | null(서식만)
    if (!this.rows.has(r)) this.rows.set(r, new Map());
    this.rows.get(r).set(c, { v, s: style ? this.book.styles.get(style) : 0 });
  }
  width(col, w) { this.cols[col] = w; }
  validation(sqref, type, formula1, opts = {}) { this.dvs.push({ sqref, type, formula1, ...opts }); }
  xml() {
    const rows = [...this.rows.keys()].sort((a, b) => a - b).map((r) => {
      const cells = [...this.rows.get(r).entries()].sort((a, b) => a[0] - b[0]).map(([c, { v, s }]) => {
        const ref = colName(c) + r, st = s ? ` s="${s}"` : "";
        if (v == null || v === "") return `<c r="${ref}"${st}/>`;
        if (typeof v === "number") return `<c r="${ref}"${st}><v>${v}</v></c>`;
        if (typeof v === "object" && v.f) return `<c r="${ref}"${st}><f>${x(v.f)}</f></c>`;
        return `<c r="${ref}"${st} t="inlineStr"><is><t xml:space="preserve">${x(v)}</t></is></c>`;
      }).join("");
      return `<row r="${r}">${cells}</row>`;
    }).join("");
    const cols = Object.keys(this.cols).length ? `<cols>${Object.entries(this.cols).sort((a, b) => a[0] - b[0]).map(([c, w]) => `<col min="${c}" max="${c}" width="${w}" customWidth="1"/>`).join("")}</cols>` : "";
    const pane = this.freeze ? `<pane ySplit="${this.freeze - 1}" topLeftCell="A${this.freeze}" activePane="bottomLeft" state="frozen"/>` : "";
    const dv = this.dvs.length ? `<dataValidations count="${this.dvs.length}">${this.dvs.map((d) => `<dataValidation type="${d.type}"${d.operator ? ` operator="${d.operator}"` : ""} allowBlank="1" showInputMessage="1" showErrorMessage="${d.error ? 1 : 0}"${d.error ? ` errorTitle="${x(d.errorTitle || "입력 확인")}" error="${x(d.error)}"` : ""} sqref="${d.sqref}"><formula1>${x(d.formula1)}</formula1>${d.formula2 ? `<formula2>${x(d.formula2)}</formula2>` : ""}</dataValidation>`).join("")}</dataValidations>` : "";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0"${this.grid ? "" : ' showGridLines="0"'}>${pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="16.5"/>${cols}<sheetData>${rows}</sheetData>${dv}<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/></worksheet>`;
  }
}

export class Workbook {
  constructor() { this.sheets = []; this.styles = new Styles(); }
  add(name) { const s = new Sheet(name, this); this.sheets.push(s); return s; }
  async toBlob() {
    const S = this.sheets;
    const files = {
      "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${S.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>`,
      "_rels/.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      "xl/workbook.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>${S.map((s, i) => `<sheet name="${x(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`,
      "xl/_rels/workbook.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${S.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId${S.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
    };
    S.forEach((s, i) => (files[`xl/worksheets/sheet${i + 1}.xml`] = s.xml()));
    files["xl/styles.xml"] = this.styles.xml();
    return zip(files);
  }
}

// ── zip (deflate)
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
const crc32 = (u8) => { let c = 0xffffffff; for (let i = 0; i < u8.length; i++) c = CRC[(c ^ u8[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
async function deflate(u8) {
  if (typeof CompressionStream === "undefined") return null;
  const cs = new CompressionStream("deflate-raw");
  return new Uint8Array(await new Response(new Blob([u8]).stream().pipeThrough(cs)).arrayBuffer());
}
async function zip(files) {
  const parts = [], central = []; let offset = 0;
  for (const [name, text] of Object.entries(files)) {
    const raw = enc.encode(text), nm = enc.encode(name), crc = crc32(raw);
    const comp = await deflate(raw); const method = comp ? 8 : 0, data = comp || raw;
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, method, true);
    lh.setUint32(14, crc, true); lh.setUint32(18, data.length, true); lh.setUint32(22, raw.length, true); lh.setUint16(26, nm.length, true);
    parts.push(new Uint8Array(lh.buffer), nm, data);
    const ch = new DataView(new ArrayBuffer(46));
    ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint16(10, method, true);
    ch.setUint32(16, crc, true); ch.setUint32(20, data.length, true); ch.setUint32(24, raw.length, true); ch.setUint16(28, nm.length, true); ch.setUint32(42, offset, true);
    central.push(new Uint8Array(ch.buffer), nm);
    offset += 30 + nm.length + data.length;
  }
  const csize = central.reduce((a, b) => a + b.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, Object.keys(files).length, true); end.setUint16(10, Object.keys(files).length, true);
  end.setUint32(12, csize, true); end.setUint32(16, offset, true);
  return new Blob([...parts, ...central, new Uint8Array(end.buffer)], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}
