// Core logic: parse SP Logistics Daily Delivery Report text, and build an .xlsx file.
// No DOM use, so it runs in the browser and in Node for testing.

export const WT = "W/h Wt (MTS)";
export const HEADERS = ["Date", "Lorry No", "Commodity", "Buyer", "PO No", "U Price",
  "Trspt", "W/h Wt (MTS)", "Wh", "DO NO.", "Inv No", "BL No.", "Report"];
const WIDTHS = [12, 13, 14, 24, 14, 10, 10, 13, 20, 11, 12, 16, 34];
const MONTHS = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };

// ---------------------------------------------------------------- parsing
function toItems(textContent, pageHeight) {
  return textContent.items
    .filter(it => it.str && it.str.trim())
    .map(it => ({ x: it.transform[4], y: pageHeight - it.transform[5], w: it.width, s: it.str.trim() }));
}

/** Number from a cell value, or "" if it is not a number. */
export const toNum = v => { if (typeof v === "number") return v; const t = String(v ?? "").replace(/,/g, "").trim(); return /^-?\d+(\.\d+)?$/.test(t) ? +t : ""; };

const sameLine = (a, b, tol = 4) => Math.abs(a.y - b.y) <= tol;

export function parseDate(text) {
  const m = /\b(\d{1,2})[-\/ ]([A-Za-z]{3})[A-Za-z]*[-\/ ](\d{2,4})\b/.exec(text);
  if (m) {
    const mon = MONTHS[m[2].toLowerCase()];
    if (mon !== undefined) {
      let y = +m[3]; if (y < 100) y += 2000;
      return { y, m: mon, d: +m[1] };
    }
  }
  const n = /\b(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})\b/.exec(text); // dd/mm/yyyy
  if (n) { let y = +n[3]; if (y < 100) y += 2000; return { y, m: +n[2] - 1, d: +n[1] }; }
  return null;
}

export function fmtDate(d) {
  if (!d) return "";
  const mm = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][d.m];
  return `${String(d.d).padStart(2, "0")}-${mm}-${String(d.y).slice(-2)}`;
}

/** Parse one page. Returns { rows, warnings }. */
export function parsePage(textContent, pageHeight, source = "") {
  const items = toItems(textContent, pageHeight);
  const warnings = [];
  const lorryHdr = items.find(i => /^LORRY\b/i.test(i.s));
  if (!lorryHdr) return { rows: [], warnings: [] }; // not a delivery report page
  const tableTop = lorryHdr.y;
  const hdrRow = items.filter(i => sameLine(i, lorryHdr));
  const colX = re => { const it = hdrRow.find(i => re.test(i.s)); return it ? it.x : null; };
  const xLorry = lorryHdr.x, xDO = colX(/^D\/?O\b/i), xWeight = colX(/^WEIGHT/i), xBag = colX(/^BAG/i);
  if (xDO == null || xWeight == null) return { rows: [], warnings: ["Table columns not recognised"] };

  // Header block (above the table)
  const head = items.filter(i => i.y < tableTop - 8);
  const colon = head.filter(i => i.s === ":" && i.x < 250);
  const colonX = colon.length ? Math.min(...colon.map(c => c.x)) : 165;
  const mid = head.find(i => /^(OUR REF|DELIVERY DATE|B\/L WEIGHT|ACTUAL WEIGHT|BALANCE)/i.test(i.s) && i.x > colonX + 40);
  const midX = mid ? mid.x - 2 : 9999;
  const field = re => {
    const label = head.find(i => re.test(i.s) && i.x < colonX);
    if (!label) return "";
    return head.filter(i => sameLine(i, label) && i.x > colonX + 2 && i.x < midX)
      .sort((a, b) => a.x - b.x).map(i => i.s).join(" ").trim();
  };
  const location = field(/^LOCATION/i);
  const commodity = field(/^COMMODITY/i);
  const blNo = field(/^B\/L\s*NO/i);

  let date = null;
  const dLabel = head.find(i => /DELIVERY\s+DATE/i.test(i.s));
  if (dLabel) {
    const v = head.filter(i => sameLine(i, dLabel) && i.x > dLabel.x + dLabel.w).sort((a, b) => a.x - b.x);
    date = parseDate(v.map(i => i.s).join(" "));
  }
  if (!date) date = parseDate(head.map(i => i.s).join("  "));
  if (!date) warnings.push("Delivery date not found");
  if (!commodity) warnings.push("Commodity not found");
  if (!blNo) warnings.push("B/L No. not found");

  // Table body
  const footer = items.find(i => i.y > tableTop + 10 && /^(DELIVERY OF THE DAY|TRIP IN)/i.test(i.s));
  const bottom = footer ? footer.y - 4 : Infinity;
  const body = items.filter(i => i.y > tableTop + 4 && i.y < bottom).sort((a, b) => a.y - b.y);
  const lines = [];
  for (const it of body) {
    const line = lines.find(l => sameLine(l[0], it));
    line ? line.push(it) : lines.push([it]);
  }
  const rows = [];
  for (const line of lines) {
    const cell = (x0, x1) => line.filter(i => i.x >= x0 && i.x < x1).sort((a, b) => a.x - b.x).map(i => i.s).join(" ").trim();
    const lorry = cell(xLorry - 8, xDO - 5);
    const doNo = cell(xDO - 5, xWeight - 5);
    const weight = toNum(cell(xWeight - 5, xBag != null ? xBag - 5 : xWeight + 50));
    if (!lorry || !doNo) continue; // empty numbered row, or a remark like "REF;15-26"
    rows.push({
      Date: date, "Lorry No": lorry, Commodity: commodity, Buyer: "", "PO No": "", "U Price": "",
      Trspt: "", "W/h Wt (MTS)": weight, Wh: location, "DO NO.": doNo, "Inv No": "", "BL No.": blNo, Report: source.replace(/\.pdf$/i, ""), _source: source,
    });
  }
  return { rows, warnings };
}

// ---------------------------------------------------------------- Agro warehouse Excel report
const fromSerial = n => { const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000); return { y: d.getUTCFullYear(), m: d.getUTCMonth(), d: d.getUTCDate() }; };
const toDate = v => typeof v === "number" && v > 20000 && v < 80000 ? fromSerial(v) : typeof v === "string" ? parseDate(v) : null;
const norm = v => String(v ?? "").replace(/\s+/g, " ").trim();

/** Parse one sheet of an Agro "Daily Delivery Report" export. grid[r][c]. Returns { rows, warnings } or null if not this format. */
export function parseAgroSheet(grid, source = "") {
  const find = re => {
    for (let r = 0; r < grid.length; r++) { const row = grid[r] || []; for (let c = 0; c < row.length; c++) if (re.test(norm(row[c]))) return { r, c }; }
    return null;
  };
  // An Agro report has the company name in row 1 and the report title in row 3.
  const rowHas = (r, re) => (grid[r] || []).some(v => re.test(norm(v)));
  if (!rowHas(0, /Agro Resources Worldwide Sdn\.? Bhd\.?/i) || !rowHas(2, /Daily Delivery Report/i)) return null;

  const hdr = find(/^License Plate$/i);
  if (!hdr || !find(/Reference DO/i)) return { rows: [], warnings: ["Delivery table columns (License Plate, Reference DO) not found"] };

  const labelValue = re => {
    const at = find(re); if (!at) return "";
    const row = grid[at.r] || [];
    for (let c = at.c + 1; c < Math.min(row.length, at.c + 4); c++) if (norm(row[c]) !== "") return row[c];
    return "";
  };
  const commodity = norm(labelValue(/^Commodity:?$/i));
  const blNo = norm(labelValue(/^B\/?L No\.?:?$/i));
  const location = norm(labelValue(/^Location:?$/i));
  const reportDate = toDate(labelValue(/^Report Date:?$/i));

  const head = grid[hdr.r] || [];
  const col = re => { for (let c = 0; c < head.length; c++) if (re.test(norm(head[c]))) return c; return -1; };
  const cPlate = hdr.c, cDO = col(/Reference DO/i), cDate = col(/Issue(d)? Date/i), cRecv = col(/^(Receiver|Buyer|Customer)$/i), cWt = col(/^Net Weight/i);

  const warnings = [];
  if (!commodity) warnings.push("Commodity not found");
  if (!blNo) warnings.push("B/L No. not found");
  const rows = [];
  for (let r = hdr.r + 1; r < grid.length; r++) {
    const row = grid[r] || [];
    const plate = norm(row[cPlate]), doNo = norm(row[cDO]);
    if (!plate && !doNo) { if (rows.length) break; else continue; } // end of table (totals row)
    if (!plate || !doNo) continue;
    const date = (cDate >= 0 && toDate(row[cDate])) || reportDate;
    rows.push({
      Date: date || "", "Lorry No": plate, Commodity: commodity, Buyer: cRecv >= 0 ? norm(row[cRecv]) : "",
      "PO No": "", "U Price": "", Trspt: "", "W/h Wt (MTS)": cWt >= 0 ? toNum(row[cWt]) : "", Wh: location, "DO NO.": doNo, "Inv No": "", "BL No.": blNo,
      Report: source.replace(/\.xlsx?m?$/i, ""), _source: source,
    });
  }
  if (rows.some(r => !r.Date)) warnings.push("Date missing on some rows");
  return { rows, warnings };
}

// ---------------------------------------------------------------- xlsx writer
const esc = s => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const colLetter = n => { let s = ""; n++; while (n) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; };
const serial = d => (Date.UTC(d.y, d.m, d.d) - Date.UTC(1899, 11, 30)) / 86400000;

function sheetXml(rows) {
  const out = [];
  out.push(`<row r="1">` + HEADERS.map((h, c) => `<c r="${colLetter(c)}1" t="inlineStr" s="1"><is><t>${esc(h)}</t></is></c>`).join("") + `</row>`);
  rows.forEach((r, i) => {
    const rn = i + 2;
    const cells = HEADERS.map((h, c) => {
      const ref = `${colLetter(c)}${rn}`;
      const v = r[h];
      if (h === "Date" && v && typeof v === "object") return `<c r="${ref}" s="2"><v>${serial(v)}</v></c>`;
      if (v === "" || v == null) return `<c r="${ref}" s="3"/>`;
      const sv = String(v).trim();
      if ((h === "DO NO." || h === "U Price" || h === WT) && /^-?\d+(\.\d+)?$/.test(sv))
        return `<c r="${ref}" s="${h === "U Price" ? 4 : h === WT ? 5 : 3}"><v>${sv}</v></c>`;
      return `<c r="${ref}" t="inlineStr" s="3"><is><t xml:space="preserve">${esc(sv)}</t></is></c>`;
    });
    out.push(`<row r="${rn}">${cells.join("")}</row>`);
  });
  const last = `${colLetter(HEADERS.length - 1)}${Math.max(rows.length + 1, 1)}`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<cols>${WIDTHS.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("")}</cols>
<sheetData>${out.join("")}</sheetData>
<autoFilter ref="A1:${last}"/>
</worksheet>`;
}

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2"><numFmt numFmtId="164" formatCode="dd\\-mmm\\-yy"/><numFmt numFmtId="165" formatCode="#,##0.000"/></numFmts>
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="6">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
<xf numFmtId="4" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

const FILES_STATIC = {
  "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`,
  "_rels/.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  "xl/workbook.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Deliveries" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Deliveries!$A$1:$${colLetter(HEADERS.length - 1)}$1</definedName></definedNames></workbook>`,
  "xl/_rels/workbook.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
  "xl/styles.xml": STYLES,
};

const CRC_TABLE = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
const crc32 = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC_TABLE[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };

function zip(files) { // store-only zip
  const enc = new TextEncoder(), parts = [], central = [];
  let offset = 0;
  for (const [name, content] of Object.entries(files)) {
    const nb = enc.encode(name), data = enc.encode(content), crc = crc32(data);
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true);
    lh.setUint16(8, 0, true); lh.setUint16(10, 0, true); lh.setUint16(12, 0x21, true);
    lh.setUint32(14, crc, true); lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true);
    lh.setUint16(26, nb.length, true); lh.setUint16(28, 0, true);
    parts.push(new Uint8Array(lh.buffer), nb, data);
    const ch = new DataView(new ArrayBuffer(46));
    ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true);
    ch.setUint16(10, 0, true); ch.setUint16(12, 0, true); ch.setUint16(14, 0x21, true);
    ch.setUint32(16, crc, true); ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true);
    ch.setUint16(28, nb.length, true); ch.setUint32(42, offset, true);
    central.push(new Uint8Array(ch.buffer), nb);
    offset += 30 + nb.length + data.length;
  }
  const cSize = central.reduce((s, p) => s + p.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, Object.keys(files).length, true);
  end.setUint16(10, Object.keys(files).length, true); end.setUint32(12, cSize, true); end.setUint32(16, offset, true);
  const all = [...parts, ...central, new Uint8Array(end.buffer)];
  const out = new Uint8Array(all.reduce((s, p) => s + p.length, 0));
  let o = 0; for (const p of all) { out.set(p, o); o += p.length; }
  return out;
}

/** rows: array of objects keyed by HEADERS (Date as {y,m,d} or ""). Returns Uint8Array. */
export function buildXlsx(rows) {
  return zip({ ...FILES_STATIC, "xl/worksheets/sheet1.xml": sheetXml(rows) });
}
