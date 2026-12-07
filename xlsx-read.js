// Minimal .xlsx reader for the browser: returns the first sheet that matches, as a 2D grid of values.
// Uses the browser's built-in DecompressionStream and DOMParser; no library needed.

async function inflateRaw(bytes) {
  const ds = new DecompressionStream("deflate-raw");
  const out = new Response(new Blob([bytes]).stream().pipeThrough(ds));
  return new Uint8Array(await out.arrayBuffer());
}

async function unzip(buf) {
  const u8 = new Uint8Array(buf), dv = new DataView(buf);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error("Not a valid .xlsx file");
  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  const files = {}, dec = new TextDecoder();
  for (let n = 0; n < count; n++) {
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
    const nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
    const local = dv.getUint32(p + 42, true);
    const name = dec.decode(u8.subarray(p + 46, p + 46 + nlen));
    const lnl = dv.getUint16(local + 26, true), lxl = dv.getUint16(local + 28, true);
    const start = local + 30 + lnl + lxl;
    files[name] = { method, data: u8.subarray(start, start + csize) };
    p += 46 + nlen + xlen + clen;
  }
  return {
    async text(name) {
      const f = files[name] || files[name.replace(/^\//, "")];
      if (!f) return null;
      const raw = f.method === 0 ? f.data : await inflateRaw(f.data);
      return dec.decode(raw);
    },
  };
}

const xml = s => new DOMParser().parseFromString(s, "application/xml");
const kids = (el, tag) => [...el.getElementsByTagName(tag)];

function colIndex(ref) {
  const m = /^([A-Z]+)/.exec(ref); let n = 0;
  for (const ch of m[1]) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/** Returns [{ name, grid }] for every visible worksheet. grid[r][c] = string | number | boolean | null */
export async function readXlsx(arrayBuffer) {
  const z = await unzip(arrayBuffer);
  const wbXml = await z.text("xl/workbook.xml");
  if (!wbXml) throw new Error("Not an Excel workbook");
  const relsXml = await z.text("xl/_rels/workbook.xml.rels");
  const rels = {};
  if (relsXml) for (const r of kids(xml(relsXml), "Relationship")) rels[r.getAttribute("Id")] = r.getAttribute("Target");

  const shared = [];
  const ssXml = await z.text("xl/sharedStrings.xml");
  if (ssXml) for (const si of kids(xml(ssXml), "si")) shared.push(kids(si, "t").map(t => t.textContent).join(""));

  const out = [];
  for (const s of kids(xml(wbXml), "sheet")) {
    if (s.getAttribute("state") && s.getAttribute("state") !== "visible") continue;
    const rid = s.getAttribute("r:id") || s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
    let target = rels[rid]; if (!target) continue;
    target = target.startsWith("/") ? target.slice(1) : "xl/" + target.replace(/^\.\//, "");
    const sx = await z.text(target); if (!sx) continue;
    const grid = [];
    for (const row of kids(xml(sx), "row")) {
      const r = +row.getAttribute("r") - 1;
      for (const c of kids(row, "c")) {
        const ci = colIndex(c.getAttribute("r")), t = c.getAttribute("t");
        const v = kids(c, "v")[0]?.textContent;
        let val = null;
        if (t === "s") val = v != null ? shared[+v] : null;
        else if (t === "inlineStr") val = kids(c, "t").map(x => x.textContent).join("");
        else if (t === "str" || t === "e") val = v ?? null;
        else if (t === "b") val = v === "1";
        else if (v != null && v !== "") val = Number(v);
        if (val === null || val === "") continue;
        (grid[r] ||= [])[ci] = val;
      }
    }
    out.push({ name: s.getAttribute("name"), grid });
  }
  return out;
}
