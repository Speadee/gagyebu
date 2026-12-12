// 아주 작은 엑셀(.xlsx/.xlsm) 읽기 도구 — 외부 라이브러리 없이 브라우저에서 동작
// 셀에 저장된 "값"(수식의 마지막 계산 결과 포함)만 읽습니다.

async function unzip(buf) {
  const dv = new DataView(buf), u8 = new Uint8Array(buf);
  let eocd = -1;
  for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 70000); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error("엑셀 파일(.xlsx/.xlsm)이 아니에요");
  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  const files = {};
  const dec = new TextDecoder();
  for (let k = 0; k < count; k++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
    const nlen = dv.getUint16(p + 28, true), elen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
    const off = dv.getUint32(p + 42, true);
    const name = dec.decode(u8.subarray(p + 46, p + 46 + nlen));
    files[name] = { method, csize, off };
    p += 46 + nlen + elen + clen;
  }
  return {
    has: (n) => !!files[n],
    async text(n) {
      const f = files[n]; if (!f) return null;
      const lnl = dv.getUint16(f.off + 26, true), lel = dv.getUint16(f.off + 28, true);
      const data = u8.subarray(f.off + 30 + lnl + lel, f.off + 30 + lnl + lel + f.csize);
      if (f.method === 0) return dec.decode(data);
      const ds = new DecompressionStream("deflate-raw");
      const out = await new Response(new Blob([data]).stream().pipeThrough(ds)).arrayBuffer();
      return dec.decode(out);
    },
  };
}

const xml = (s) => new DOMParser().parseFromString(s, "application/xml");
const byTag = (el, tag) => Array.from(el.getElementsByTagName(tag));
const textOf = (el) => byTag(el, "t").map((t) => t.textContent).join("");

function colNum(ref) { // "AB12" -> 28
  let n = 0; for (const ch of ref) { const c = ch.charCodeAt(0); if (c < 65 || c > 90) break; n = n * 26 + (c - 64); } return n;
}

// 반환: [{ name, cells: Map("r,c" -> 값), maxRow }]
export async function readWorkbook(file) {
  const z = await unzip(await file.arrayBuffer());
  const wb = xml(await z.text("xl/workbook.xml"));
  const rels = xml(await z.text("xl/_rels/workbook.xml.rels"));
  const relMap = {};
  for (const r of byTag(rels, "Relationship")) relMap[r.getAttribute("Id")] = r.getAttribute("Target");
  const shared = [];
  const ssText = await z.text("xl/sharedStrings.xml");
  if (ssText) for (const si of byTag(xml(ssText), "si")) shared.push(textOf(si));
  const sheets = [];
  for (const s of byTag(wb, "sheet")) {
    const rid = s.getAttribute("r:id") || s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
    let target = relMap[rid] || ""; target = target.replace(/^\/?xl\//, "").replace(/^\//, "");
    const path = "xl/" + target;
    const txt = await z.text(path); if (!txt) continue;
    const cells = new Map(); let maxRow = 0;
    for (const c of byTag(xml(txt), "c")) {
      const ref = c.getAttribute("r"); if (!ref) continue;
      const row = Number(ref.replace(/^[A-Z]+/, "")), col = colNum(ref);
      const t = c.getAttribute("t"); const vEl = byTag(c, "v")[0];
      let v = null;
      if (t === "s") v = vEl ? shared[Number(vEl.textContent)] : null;
      else if (t === "inlineStr") v = textOf(c);
      else if (t === "str" || t === "e") v = vEl ? vEl.textContent : null;
      else if (t === "b") v = vEl ? vEl.textContent === "1" : null;
      else v = vEl && vEl.textContent !== "" ? Number(vEl.textContent) : null;
      if (v === null || v === "") continue;
      cells.set(row + "," + col, v); if (row > maxRow) maxRow = row;
    }
    sheets.push({ name: s.getAttribute("name"), cells, maxRow, get: (r, c) => cells.get(r + "," + c) });
  }
  return sheets;
}

// 엑셀 날짜 일련번호 → "YYYY-MM-DD"
export function serialToDate(n) {
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000);
  return d.toISOString().slice(0, 10);
}
