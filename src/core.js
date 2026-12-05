/* TDS Desk core. Prepared by Vipin Nair. (c) 2026 Vipin Nair. All rights reserved. */
const enc = new TextEncoder(), dec = new TextDecoder();

/* ================= zip ================= */
async function inflate(b) { return new Uint8Array(await new Response(new Blob([b]).stream().pipeThrough(new DecompressionStream("deflate-raw"))).arrayBuffer()); }
/* Packs bytes with raw deflate, used when writing .xlsx files. */
async function deflate(b) { return new Uint8Array(await new Response(new Blob([b]).stream().pipeThrough(new CompressionStream("deflate-raw"))).arrayBuffer()); }
/* Reads a zip archive (an .xlsx is a zip) and returns a map of file path to bytes. */
async function unzip(buf) {
  const u = new Uint8Array(buf), dv = new DataView(u.buffer, u.byteOffset, u.byteLength);
  let e = -1;
  for (let i = u.length - 22; i >= Math.max(0, u.length - 65558); i--) if (dv.getUint32(i, true) === 0x06054b50) { e = i; break; }
  if (e < 0) throw new Error("This is not an Excel (.xlsx) file");
  const n = dv.getUint16(e + 10, true); let p = dv.getUint32(e + 16, true); const ent = new Map();
  for (let k = 0; k < n; k++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error("The Excel file looks damaged");
    const m = dv.getUint16(p + 10, true), cs = dv.getUint32(p + 20, true), nl = dv.getUint16(p + 28, true),
      xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lo = dv.getUint32(p + 42, true);
    const name = dec.decode(u.subarray(p + 46, p + 46 + nl));
    const ln = dv.getUint16(lo + 26, true), lx = dv.getUint16(lo + 28, true), st = lo + 30 + ln + lx;
    ent.set(name, { m, data: u.subarray(st, st + cs) });
    p += 46 + nl + xl + cl;
  }
  const bytes = async name => { const f = ent.get(name); if (!f) return null; if (f.m === 8) return inflate(f.data); if (f.m === 0) return f.data; throw new Error("Unsupported compression in Excel file"); };
  return { names: [...ent.keys()], bytes, text: async name => { const b = await bytes(name); return b ? dec.decode(b) : null; } };
}
/* Lookup table for the CRC32 checksum every zip entry needs. */
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
/* Works out the CRC32 checksum of a byte array. */
function crc32(u) { let c = 0xFFFFFFFF; for (let i = 0; i < u.length; i++) c = CRC[(c ^ u[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
/* Builds a zip archive from a list of {name, data} entries; compresses where it saves space. */
async function zip(files) {
  const parts = [], cd = []; let off = 0;
  for (const f of files) {
    const nb = enc.encode(f.name), raw = typeof f.data === "string" ? enc.encode(f.data) : f.data, crc = crc32(raw);
    let d = raw, m = 0;
    if (raw.length > 64) { const z = await deflate(raw); if (z.length < raw.length) { d = z; m = 8; } }
    const h = new Uint8Array(30 + nb.length), v = new DataView(h.buffer);
    v.setUint32(0, 0x04034b50, true); v.setUint16(4, 20, true); v.setUint16(6, 0x0800, true); v.setUint16(8, m, true); v.setUint16(12, 0x21, true);
    v.setUint32(14, crc, true); v.setUint32(18, d.length, true); v.setUint32(22, raw.length, true); v.setUint16(26, nb.length, true); h.set(nb, 30);
    const c = new Uint8Array(46 + nb.length), w = new DataView(c.buffer);
    w.setUint32(0, 0x02014b50, true); w.setUint16(4, 20, true); w.setUint16(6, 20, true); w.setUint16(8, 0x0800, true); w.setUint16(10, m, true); w.setUint16(14, 0x21, true);
    w.setUint32(16, crc, true); w.setUint32(20, d.length, true); w.setUint32(24, raw.length, true); w.setUint16(28, nb.length, true); w.setUint32(42, off, true); c.set(nb, 46);
    parts.push(h, d); cd.push(c); off += h.length + d.length;
  }
  const cdl = cd.reduce((a, b) => a + b.length, 0), e = new Uint8Array(22), x = new DataView(e.buffer);
  x.setUint32(0, 0x06054b50, true); x.setUint16(8, files.length, true); x.setUint16(10, files.length, true); x.setUint32(12, cdl, true); x.setUint32(16, off, true);
  const all = new Uint8Array(off + cdl + 22); let p = 0; for (const a of [...parts, ...cd, e]) { all.set(a, p); p += a.length; } return all;
}

/* ================= xlsx read ================= */
const ent = s => s.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (m, c) => c[0] === "#"
  ? String.fromCodePoint(c[1].toLowerCase() === "x" ? parseInt(c.slice(2), 16) : parseInt(c.slice(1), 10))
  : { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" }[c.toLowerCase()]);
/* Reads the attributes of an XML tag into a plain object. */
const attrs = s => { const o = {}; s.replace(/([\w:]+)="([^"]*)"/g, (m, k, v) => { o[k] = ent(v); return m; }); return o; };
/* Joins the text runs of a shared string, skipping phonetic hints. */
function tText(x) { let s = ""; x.replace(/<rPh[\s\S]*?<\/rPh>/g, "").replace(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, (m, a) => { s += a; return m; }); return ent(s); }
/* Column letters to a zero based index, for example "C" to 2. */
function colIdx(ref) { let n = 0; for (const ch of ref.replace(/\d+/g, "")) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }
/* Zero based index to column letters, for example 2 to "C". */
const colL = n => { let s = ""; n++; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
/* Reads the workbook's shared strings table. */
function parseSST(x) { const ss = []; if (x) for (const m of x.match(/<si>[\s\S]*?<\/si>|<si\/>/g) || []) ss.push(tText(m)); return ss; }
/* Turns one worksheet's XML into an array of rows (array of arrays). */
function sheetToAoa(xml, ss) {
  const rows = [];
  for (const rm of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    const ra = attrs(rm[1]); const r = ra.r ? +ra.r - 1 : rows.length; const row = []; let auto = 0;
    for (const cm of (rm[2] || "").matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const a = attrs(cm[1]), body = cm[2] || "", ci = a.r ? colIdx(a.r) : auto; auto = ci + 1;
      const vm = body.match(/<v>([\s\S]*?)<\/v>/), v = vm ? ent(vm[1]) : null;
      row[ci] = a.t === "s" ? (v == null ? null : ss[+v]) : a.t === "inlineStr" ? tText(body) : a.t === "b" ? v === "1" : (a.t === "str" || a.t === "e") ? v : (v == null || v === "") ? null : +v;
    }
    rows[r] = row;
  }
  return Array.from(rows, x => x || []);
}
/* Opens an .xlsx and returns its sheet names plus a reader for any sheet. */
async function readBook(buf) {
  const z = await unzip(buf);
  const wb = await z.text("xl/workbook.xml"); if (!wb) throw new Error("This is not an Excel workbook");
  const rels = await z.text("xl/_rels/workbook.xml.rels") || ""; const ss = parseSST(await z.text("xl/sharedStrings.xml"));
  const relMap = {}; for (const r of rels.match(/<Relationship\b[^>]*>/g) || []) { const b = attrs(r); relMap[b.Id] = b.Target; }
  const sheets = {}, order = [];
  for (const m of wb.match(/<sheet\b[^>]*>/g) || []) {
    const a = attrs(m), t = relMap[a["r:id"]] || ""; const path = t.startsWith("/") ? t.slice(1) : "xl/" + t.replace(/^\.\//, "");
    order.push(a.name); sheets[a.name] = { path, xml: null };
  }
  return { z, ss, order, sheets, aoa: async name => { const s = sheets[name]; if (!s) return null; if (!s.xml) s.xml = await z.text(s.path) || ""; return sheetToAoa(s.xml, ss); } };
}
/* Shortcut: rows of the first sheet of an .xlsx. */
async function readXlsx(buf) { const b = await readBook(buf); return b.aoa(b.order[0]); }

/* ================= helpers ================= */
const SUFFIX = /\s*-\s*N?FC\s*$/i;
/* Supplier name without the book suffix and extra spaces. */
const baseName = s => String(s ?? "").replace(SUFFIX, "").replace(/\s+/g, " ").trim();
/* Matching key for a name: upper case letters and digits only. */
const keyOf = s => baseName(s).toUpperCase().replace(/[^A-Z0-9]/g, "");

/* ================= supplier name matching =================
   ERPNext supplier names and master names often differ a little: "Pvt Ltd" against
   "Private Limited", "M/s" or "The" in front, a section tag such as "- 94C", a
   missing "&", a typo. Matching goes in three steps:
   1. exact: the same letters and digits (keyOf);
   2. name: the same words once legal words, titles and section tags are dropped;
   3. close: a similarity score of at least 0.88 on letter pairs and words, and
      clearly ahead of the next best name, so two similar suppliers are never mixed.
   Only step 3 is a guess, and every close match is flagged for review. */
const NAME_DROP = new Set(["M", "S", "MS", "MESSRS", "THE", "PVT", "PRIVATE", "LTD", "LIMITED", "LLP", "CO", "COMPANY", "AND", "INC", "CORP", "CORPORATION", "OPC"]);
/* Words of a name after cleaning, used by steps 2 and 3. */
function nameWords(s) {
  const t = baseName(s).toUpperCase().replace(/&/g, " AND ")
    .replace(/[-\s]*\b1?9[24]\s?[A-Z]{1,2}\b\s*$/, "")
    .replace(/[^A-Z0-9]+/g, " ").trim();
  return t.split(" ").filter(w => w && !NAME_DROP.has(w));
}
/* Dice score on letter pairs: 1 for the same text, 0 for nothing in common. */
function pairScore(a, b) {
  if (a === b) return 1; if (a.length < 2 || b.length < 2) return 0;
  const m = new Map(); for (let i = 0; i < a.length - 1; i++) { const g = a.slice(i, i + 2); m.set(g, (m.get(g) || 0) + 1); }
  let hit = 0; for (let i = 0; i < b.length - 1; i++) { const g = b.slice(i, i + 2), c = m.get(g); if (c) { hit++; m.set(g, c - 1); } }
  return 2 * hit / (a.length + b.length - 2);
}
/* Similarity of two word lists: the better of the letter pair score on the joined
   words and a word by word score that allows a small typo inside a word. */
function nameScore(wa, wb) {
  if (!wa.length || !wb.length) return 0;
  const ja = wa.join(""), jb = wb.join(""); let best = pairScore(ja, jb);
  const used = new Set(); let hit = 0;
  for (const w of wa) { let k = -1, sc = 0; wb.forEach((x, i) => { if (used.has(i)) return; const v = w === x ? 1 : pairScore(w, x); if (v > sc) { sc = v; k = i; } }); if (sc >= 0.8) { used.add(k); hit += sc; } }
  return Math.max(best, 2 * hit / (wa.length + wb.length));
}
/* Builds a finder over the master's suppliers. find(name) returns
   { name, pan, how: "exact" | "name" | "close", score } or null. Results are cached. */
function supplierIndex(suppliers) {
  const list = (suppliers || []).map(([n, p]) => ({ n, p: String(p || "").trim().toUpperCase(), k: keyOf(n), w: nameWords(n) }));
  const byKey = new Map(), byWords = new Map();
  for (const x of list) { if (!byKey.has(x.k) || (!byKey.get(x.k).p && x.p)) byKey.set(x.k, x); const wk = x.w.join(" "); if (wk && (!byWords.has(wk) || (!byWords.get(wk).p && x.p))) byWords.set(wk, x); }
  const cache = new Map();
  const find = name => {
    const k = keyOf(name); if (!k) return null;
    if (cache.has(k)) return cache.get(k);
    let res = null; const ex = byKey.get(k);
    if (ex) res = { name: ex.n, pan: ex.p, how: "exact", score: 1 };
    else {
      const w = nameWords(name), wk = w.join(" "), nm = byWords.get(wk);
      if (nm) res = { name: nm.n, pan: nm.p, how: "name", score: 1 };
      else if (w.length) {
        let b1 = null, s1 = 0, s2 = 0;
        for (const x of list) { if (!x.p) continue; const sc = nameScore(w, x.w); if (sc > s1) { if (!b1 || x.p !== b1.p) s2 = s1; b1 = x; s1 = sc; } else if (sc > s2 && x.p !== b1.p) s2 = sc; }
        if (b1 && s1 >= 0.88 && s1 - s2 >= 0.05) res = { name: b1.n, pan: b1.p, how: "close", score: s1 };
      }
    }
    cache.set(k, res); return res;
  };
  return { find };
}
/* Lower case letters and digits only, for loose text comparison. */
const norm = s => String(s ?? "").toLowerCase().replace(/[^a-z0-9]/g, "");
/* A valid PAN: 5 letters, 4 digits, 1 letter. */
const PAN_RE = /^[A-Z]{5}\d{4}[A-Z]$/;
/* Finds "on <taxable value> X <rate> percent" in a voucher narration. */
const TV_RE = /on\s*(?:rs\.?\s*)?([\d,]+(?:\.\d+)?)\s*(?:\/-)?\s*(?:x|\*|at)\s*(\d+(?:\.\d+)?)\s*(?:%|percent)/gi;
/* True for TDS payable ledgers (TDS Receivable is left out). */
const isTds = a => /TDS/.test(String(a)) && !/Receivable/.test(String(a));
/* True for the debit that pays last month's TDS. */
const isPay = r => /tds\s+payment/i.test(r);
/* Rounds half up like Excel ROUND, with a tiny nudge against floating point error. */
const rnd = x => Math.sign(x) * Math.round(Math.abs(x) + 1e-7);
const r2 = x => Math.round(x * 100) / 100;
/* Month names used in labels and file names. */
const MONTHS = ["January","February","March","April","May","June","July","August","September","October","November","December"];
/* Any date form (Excel serial, Date, dd-mm-yyyy text, ISO text) to an Excel serial number. */
function toSerial(v) {
  if (typeof v === "number") return v;
  const s = String(v ?? "").trim(); let m;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return Date.UTC(+m[1], +m[2] - 1, +m[3]) / 864e5 + 25569;
  if ((m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/))) return Date.UTC(+m[3], +m[2] - 1, +m[1]) / 864e5 + 25569;
  if ((m = s.match(/^(\d{1,2})[-/ ]([A-Za-z]{3})[-/ ](\d{4})/))) { const i = MONTHS.findIndex(x => x.slice(0, 3).toLowerCase() === m[2].toLowerCase()); if (i >= 0) return Date.UTC(+m[3], i, +m[1]) / 864e5 + 25569; }
  return null;
}
/* Excel serial number to a JavaScript Date (UTC). */
const serialDate = s => new Date((s - 25569) * 864e5);
/* Excel serial number to dd-mm-yyyy text. */
const fmtDate = s => { const d = serialDate(s); return String(d.getUTCDate()).padStart(2, "0") + "-" + String(d.getUTCMonth() + 1).padStart(2, "0") + "-" + d.getUTCFullYear(); };
/* Excel serial number to a month key such as 202611. */
const monthKey = s => { const d = serialDate(s); return d.getUTCFullYear() * 100 + d.getUTCMonth() + 1; };
/* Month key to a label such as "November 2026". */
const monthName = k => MONTHS[(k % 100) - 1] + " " + Math.floor(k / 100);
/* Adds up f(x) over a list. */
const sum = (a, f) => a.reduce((s, x) => s + f(x), 0);
/* Challan nature from the PAN: 4th letter C is Corporate, anything else Other than Corporate. */
const natureOfPan = pan => String(pan || "")[3] === "C" ? "Corporate" : "Other than Corporate";

/* The Income-tax Act 2025 section codes, labels, old sections and rates. */
const SEC = {
  "1002": ["1002-392 [192]", "392", "192", "Salary (non government employees)"],
  "1023": ["1023-393(1)-6(i) D(a) [194C]", "393(1) 6(i) D(a)", "194C", "Contractor, Individual or HUF"],
  "1024": ["1024-393(1)-6(i) D(b) [194C]", "393(1) 6(i) D(b)", "194C", "Contractor, others"],
  "1008": ["1008-393(1)-2(ii) D(a) [194I(a)]", "393(1) 2(ii) D(a)", "194I(a)", "Rent, plant and machinery"],
  "1009": ["1009-393(1)-2(ii) D(b) [194I(b)]", "393(1) 2(ii) D(b)", "194I(b)", "Rent, land building furniture"],
  "1026": ["1026-393(1)-6(iii) D(a) [194J(a)]", "393(1) 6(iii) D(a)", "194J(a)", "Fees for technical services"],
  "1027": ["1027-393(1)-6(iii) D(b) [194J(b)]", "393(1) 6(iii) D(b)", "194J(b)", "Professional fees"],
  "1028": ["1028-393(1)-6(iii) D(b) [194J]", "393(1) 6(iii) D(b)", "194J", "Director remuneration"],
};
/* Order in which section codes are listed in tables and files. */
const CODE_ORDER = ["1002", "1023", "1024", "1008", "1009", "1026", "1027", "1028"];
/* Old section (194C, 194J, 194I, 192) from the TDS ledger name. */
function sectionOf(acc) {
  const a = String(acc).toLowerCase();
  if (a.includes("salary")) return "192 B";
  if (a.includes("contractor")) return "194 C";
  if (a.includes("rent")) return "194 I";
  if (a.includes("professional") || a.includes("technical")) return "194 J";
  return null;
}
/* New section code from the old section, the rate and the PAN type. */
function newSection(old, rate, pt) {
  if (old === "192 B") return "1002";
  if (old === "194 C") { let ind = pt === "P" || pt === "H"; if (!pt) ind = rate === 0.01; return ind ? "1023" : "1024"; }
  if (old === "194 I") return rate === 0.02 ? "1008" : rate === 0.1 ? "1009" : "";
  if (old === "194 J") return rate === 0.02 ? "1026" : rate === 0.1 ? "1027" : "";
  return "";
}
/* code from any label used in old and new workings */
function codeFromLabel(label, old, rate, pan) {
  const s = String(label ?? ""); const m = s.match(/\b(10\d\d)\b/); if (m && SEC[m[1]]) return m[1];
  const o = String(old ?? "").replace(/\s+/g, " ").trim().toUpperCase();
  const pt = String(pan || "")[3] || "";
  if (/^192/.test(o)) return "1002";
  if (/194 ?C/.test(o)) return /D\s*\(?a\)?/i.test(s) ? "1023" : /D\s*\(?b\)?/i.test(s) ? "1024" : newSection("194 C", rate, pt);
  if (/194 ?I/.test(o)) return /D\s*\(?a\)?/i.test(s) ? "1008" : "1009";
  if (/194 ?J/.test(o)) return /D\s*\(?a\)?/i.test(s) ? "1026" : rate === 0.02 ? "1026" : "1027";
  return "";
}
/* All (taxable value, rate) pairs found in a narration. */
function parseTv(remark) { const out = []; for (const m of String(remark).matchAll(TV_RE)) out.push([+m[1].replace(/,/g, ""), +m[2]]); return out; }
/* Project for a cost centre: the longest project name the cost centre starts with. */
function projectOf(cc, projects) {
  const c = norm(String(cc ?? "").replace(SUFFIX, "")); let best = null;
  for (const p of projects) { const k = norm(p); if (k && c.startsWith(k) && (!best || k.length > norm(best).length)) best = p; }
  if (best) return [best, false];
  const first = String(cc ?? "").replace(SUFFIX, "").split(":")[0].trim();
  return [first || "Unmapped", true];
}

/* ================= monthly working from GL dumps ================= */
function glRecords(aoa) {
  const hi = aoa.findIndex(r => r.includes("Posting Date") && r.includes("Account"));
  if (hi < 0) throw new Error("This file does not look like an ERPNext GL dump (no Posting Date and Account columns)");
  const seen = {}; const head = aoa[hi].map(h => { h = String(h ?? ""); if (seen[h] != null) { seen[h]++; return h + "." + seen[h]; } seen[h] = 0; return h; });
  const recs = [];
  for (const r of aoa.slice(hi + 1)) {
    const o = {}; head.forEach((h, i) => { o[h] = r[i] ?? null; });
    if (!o.Account || String(o["Posting Date"]).trim() === "Opening") continue;
    o.dt = toSerial(o["Posting Date"]); o.dr = +o["Debit (INR)"] || 0; o.cr = +o["Credit (INR)"] || 0; o.rem = String(o.Remarks ?? ""); recs.push(o);
  }
  const nfc = recs.filter(o => /NFC\s*$/.test(String(o.Account).trim())).length;
  return { recs, entity: nfc > recs.length / 2 ? "Non FC" : "FCRA" };
}
/* Builds the month's TDS working from both GL dumps: one row per TDS credit with PAN, code, taxable value, rate, project and points to check. */
/* Key of a working line for the user's Accept / Remove decision. */
const lineKey = r => [r.entity, r.vno, r.account, r.amt0 ?? r.amt].join("|");
/* decisions: { lineKey: "accept" | "remove" } from the Points to check review.
   Accept keeps the line and marks its points as checked; Remove takes the line out
   of the working (the GL reconciliation then shows it as a difference). */
function buildWorking(dumps, master, revChoices, decisions) {
  const sup = supplierIndex(master.suppliers);
  const own = new Set(master.projects.filter(p => p[2] && p[1] === "Non FC").map(p => p[0]));
  const rows = [], payRaw = [], gl = [], newSups = new Map(), vouchers = {}; let maxDt = 0;
  const order = { "FCRA": 0, "Non FC": 1 };
  for (const { recs, entity } of [...dumps].sort((a, b) => order[a.entity] - order[b.entity])) {
    const byV = new Map(); for (const o of recs) { if (!byV.has(o["Voucher No"])) byV.set(o["Voucher No"], []); byV.get(o["Voucher No"]).push(o); if (o.dt > maxDt) maxDt = o.dt; }
    /* every GL line of a voucher, for the full view in the review */
    const keepV = vno => { const k = entity + "|" + vno; if (!vouchers[k]) vouchers[k] = (byV.get(vno) || []).map(o => ({ dt: o.dt, acc: String(o.Account ?? ""), dr: o.dr, cr: o.cr, ptype: String(o["Party Type"] ?? ""), party: String(o.Party ?? ""), supplier: String(o.Supplier ?? ""), cc: String(o["Cost Center"] ?? ""), rem: o.rem, inv: String(o["Supplier Invoice No"] ?? "") })); };
    const projs = master.projects.filter(p => p[1] === entity).map(p => p[0]);
    const projList = projs.length ? projs : master.projects.map(p => p[0]);
    const accT = new Map();
    for (const r of recs.filter(o => isTds(o.Account))) {
      const t = accT.get(r.Account) || [0, 0]; t[0] += r.cr; if (!isPay(r.rem)) t[1] += r.dr; accT.set(r.Account, t);
      const old = sectionOf(r.Account), v = byV.get(r["Voucher No"]) || [r], flags = [];
      let amt;
      if (r.dr > 0) {
        if (isPay(r.rem)) { payRaw.push([entity, r.dt, r.Account, r["Voucher No"], r.dr, r.rem.trim()]); continue; }
        amt = -r.dr; flags.push("Reversal entry. Net it against the original line before the quarterly return");
      } else amt = r.cr;
      if (!amt) continue;
      keepV(r["Voucher No"]);
      const withParty = v.filter(o => o.Party != null && o.Party !== "");
      const sp = withParty.filter(o => String(o["Party Type"]) === "Supplier");
      /* Party first; a Journal Entry may leave Party blank and name the supplier in
         its own Supplier column, as reversal JVs do, so that is read next. */
      const supCol = v.find(o => o.Supplier != null && String(o.Supplier).trim() !== "");
      const supplier = String(((sp.length ? sp : withParty)[0] || {}).Party ?? (supCol ? supCol.Supplier : "") ?? "");
      const cc = r["Cost Center"] || (v.find(o => o["Cost Center"]) || {})["Cost Center"] || "";
      const [proj] = projectOf(cc, projList);
      const paid = entity === "FCRA" ? "FCRA" : (own.has(proj) ? proj : "General");
      const invoice = v.filter(o => o.dr > 0 && !isTds(o.Account)).reduce((a, o) => a + o.dr, 0);
      const vih = String((v.find(o => o["Vendor Invoice"]) || {})["Vendor Invoice"] ?? "");
      const sinv = String((v.find(o => o["Supplier Invoice No"]) || {})["Supplier Invoice No"] ?? "");
      const nTds = v.filter(o => isTds(o.Account) && o.cr > 0).length;
      const base = { entity, paid, proj, dt: r.dt, old, amt, vno: r["Voucher No"], vih, sinv, flags, account: r.Account, narr: String(r.rem || "") };
      if (old === "192 B") {
        rows.push({ ...base, code: "1002", nw: SEC["1002"][0], vih: "", sinv: "", sup: supplier || `Salary Staff - ${entity === "FCRA" ? "FC" : "NFC"}`, pan: "Salary", invoice: amt, tv: amt, rate: null });
        continue;
      }
      const hit = supplier ? sup.find(supplier) : null;
      if (supplier && !hit) newSups.set(keyOf(supplier), baseName(supplier));
      let pan = hit ? hit.pan : "";
      if (hit && hit.how !== "exact" && pan) flags.push(`PAN taken from ${hit.how === "close" ? "a close" : "a similar"} name in the master: ${hit.name}${hit.how === "close" ? ` (${Math.round(hit.score * 100)}%)` : ""}, please confirm`);
      if (!pan && amt > 0) flags.push("PAN missing in master");
      else if (pan && !PAN_RE.test(pan)) flags.push("PAN format looks wrong");
      const pt = pan.length >= 4 ? pan[3] : "";
      let tv = null, rate = null;
      for (const [t, pct] of parseTv(r.rem)) if (rnd(t * pct / 100) === Math.abs(amt)) { tv = t; rate = pct / 100; break; }
      if (tv == null) {
        rate = old === "194 C" ? (pt === "P" || pt === "H" ? 0.01 : 0.02) : 0.1;
        tv = Math.round(Math.abs(amt) / rate);
        if (amt > 0) flags.push("Taxable value not found in narration, worked back from TDS");
      }
      if (amt < 0) tv = -tv;
      if (old === "194 C" && pt) { const ex = pt === "P" || pt === "H" ? 0.01 : 0.02; if (rate !== ex) flags.push(`194C rate ${rate * 100}% does not suit PAN type ${pt}`); }
      if ((old === "194 I" || old === "194 J") && rate !== 0.02 && rate !== 0.1) flags.push(`Unusual rate ${rate * 100}%`);
      if (nTds > 1) flags.push("Voucher has more than one TDS line. Invoice Amount is the full voucher, split it if needed for the return");
      const code = newSection(old, rate, pt);
      if (!code) flags.push("Section code could not be fixed");
      rows.push({ ...base, code, nw: code ? SEC[code][0] : "", sup: supplier, pan, invoice, tv, rate });
    }
    for (const [acc, [c, d]] of accT) gl.push({ entity, acc, old: sectionOf(acc), cr: c, rev: d });
  }
  /* the user's Accept / Remove decisions, applied before reversals are netted */
  const removed = [];
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i]; r.amt0 = r.amt; r.key = lineKey(r);
    const d = decisions && decisions[r.key];
    if (d === "remove") { removed.unshift(r); rows.splice(i, 1); } else if (d === "accept") r.accepted = true;
  }
  const reversals = netReversals(rows, revChoices);
  const byInv = new Map(), byAmt = new Map();
  rows.forEach((r, i) => {
    if (r.old === "192 B" || r.amt < 0) return;
    const k = keyOf(r.sup), si = r.sinv.toUpperCase().replace(/[^A-Z0-9]/g, "");
    if (si) { const kk = k + "|" + si; if (!byInv.has(kk)) byInv.set(kk, []); byInv.get(kk).push(i); }
    if (r.invoice >= 10000) { const kk = k + "|" + Math.round(r.invoice); if (!byAmt.has(kk)) byAmt.set(kk, []); byAmt.get(kk).push(i); }
  });
  for (const [map, msg] of [[byInv, "Same supplier invoice number in another voucher: "], [byAmt, "Same supplier and same invoice amount in: "]])
    for (const ix of map.values()) { const vs = new Set(ix.map(i => rows[i].vno)); if (vs.size > 1) for (const i of ix) rows[i].flags.push(msg + [...vs].filter(x => x !== rows[i].vno).sort().join(", ")); }
  rows.sort((a, b) => order[a.entity] - order[b.entity] || (a.old === "192 B") - (b.old === "192 B") || a.dt - b.dt || (a.vno < b.vno ? -1 : a.vno > b.vno ? 1 : 0));
  const pg = new Map();
  for (const p of payRaw) { const k = [p[0], p[1], p[2], p[3], p[5]].join("\u0001"); if (pg.has(k)) pg.get(k)[4] += p[4]; else pg.set(k, [...p]); }
  gl.sort((a, b) => order[a.entity] - order[b.entity] || (a.acc < b.acc ? -1 : 1));
  const d = serialDate(maxDt || 46000);
  return { rows, removed, vouchers, reversals, payments: [...pg.values()], gl, newSups: [...newSups.values()].sort(), month: MONTHS[d.getUTCMonth()] + " " + d.getUTCFullYear(), mk: d.getUTCFullYear() * 100 + d.getUTCMonth() + 1 };
}
/* Nature of a working row; salary rows are shown as Salaried. */
const natureOf = r => r.old === "192 B" ? "Salaried" : natureOfPan(r.pan);
/* TDS by section code and entity, for the challan summary. */
function challan(res) {
  const codes = [...new Set(res.rows.map(r => r.code).filter(Boolean))].sort((a, b) => CODE_ORDER.indexOf(a) - CODE_ORDER.indexOf(b));
  return codes.map(c => { const f = sum(res.rows.filter(r => r.code === c && r.entity === "FCRA"), r => r.amt), n = sum(res.rows.filter(r => r.code === c && r.entity === "Non FC"), r => r.amt); return [c, SEC[c][1], SEC[c][2], SEC[c][3], f, n, f + n]; });
}
/* one challan per entity and nature, non-salary; salary shown separately */
function challanSlots(rows) {
  const m = new Map();
  for (const r of rows) {
    if (!r.code) continue;
    const nat = r.code === "1002" ? "Salary" : natureOfPan(r.pan);
    const k = [r.entity, nat].join("|");
    if (!m.has(k)) m.set(k, { entity: r.entity, nature: nat, secs: {} });
    const s = m.get(k); s.secs[r.code] = (s.secs[r.code] || 0) + r.amt;
  }
  const ord = { "Non FC|Corporate": 0, "Non FC|Other than Corporate": 1, "FCRA|Corporate": 2, "FCRA|Other than Corporate": 3, "Non FC|Salary": 4, "FCRA|Salary": 5 };
  return [...m.values()].sort((a, b) => ord[a.entity + "|" + a.nature] - ord[b.entity + "|" + b.nature]).map(s => ({ ...s, total: sum(Object.values(s.secs), x => x) }));
}

/* ================= xlsx write (new workbook) ================= */
const xe = s => String(s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c])).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, "");
/* XML for one cell: number, text, date or formula, with a style. */
function cellXml(ref, c) {
  if (c == null) return ""; if (typeof c !== "object") c = { v: c };
  const s = c.s ? ` s="${c.s}"` : "";
  if (c.f != null) {
    const r = c.v; let t = "", v = "";
    if (typeof r === "boolean") { t = ' t="b"'; v = `<v>${r ? 1 : 0}</v>`; }
    else if (typeof r === "number" && isFinite(r)) v = `<v>${r}</v>`;
    else if (r != null) { t = ' t="str"'; v = `<v>${xe(r)}</v>`; }
    return `<c r="${ref}"${s}${t}><f>${xe(c.f)}</f>${v}</c>`;
  }
  const v = c.v;
  if (v == null || v === "") return s ? `<c r="${ref}"${s}/>` : "";
  if (typeof v === "number") return `<c r="${ref}"${s}><v>${v}</v></c>`;
  if (typeof v === "boolean") return `<c r="${ref}"${s} t="b"><v>${v ? 1 : 0}</v></c>`;
  return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xe(v)}</t></is></c>`;
}
/* XML for one worksheet from its rows, column widths and frozen header. */
function sheetXml(sh) {
  const rows = sh.rows.map((r, i) => r ? `<row r="${i + 1}">${r.map((c, j) => cellXml(colL(j) + (i + 1), c)).join("")}</row>` : "").join("");
  const cols = sh.widths ? `<cols>${sh.widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("")}</cols>` : "";
  const pane = sh.freeze ? `<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>` : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>${cols}<sheetData>${rows}</sheetData>${sh.filter ? `<autoFilter ref="${sh.filter}"/>` : ""}</worksheet>`;
}
/* Packs worksheets into a complete .xlsx (styles, workbook, relationships). */
function xlsxFile(sheets) {
  const NS = "http://schemas.openxmlformats.org/";
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="${NS}spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="#,##0;(#,##0);-"/><numFmt numFmtId="165" formatCode="dd-mm-yyyy"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  const defs = sheets.map((s, i) => s.filter ? `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">'${s.name}'!${s.filter.replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")}</definedName>` : "").join("");
  return zip([
    { name: "[Content_Types].xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${NS}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>${sheets.map((s, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>` },
    { name: "_rels/.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS}package/2006/relationships"><Relationship Id="rId1" Type="${NS}officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="${NS}package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>` },
    { name: "docProps/core.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="${NS}package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Vipin Nair</dc:creator><cp:lastModifiedBy>Vipin Nair</cp:lastModifiedBy><dc:title>TDS Working</dc:title></cp:coreProperties>` },
    { name: "xl/workbook.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="${NS}spreadsheetml/2006/main" xmlns:r="${NS}officeDocument/2006/relationships"><sheets>${sheets.map((s, i) => `<sheet name="${xe(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets>${defs ? `<definedNames>${defs}</definedNames>` : ""}<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>` },
    { name: "xl/_rels/workbook.xml.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS}package/2006/relationships">${sheets.map((s, i) => `<Relationship Id="rId${i + 1}" Type="${NS}officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId${sheets.length + 1}" Type="${NS}officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
    { name: "xl/styles.xml", data: styles },
    ...sheets.map((s, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, data: sheetXml(s) })),
  ]);
}

/* The monthly working workbook: detail, challan summary, summary, project summary, GL reconciliation, exceptions. */
function makeWorkbook(res) {
  const R = res.rows, n = R.length, last = n + 1, tot = last + 1, D = "'TDS Detailed Working'!";
  const rg = c => `${D}$${c}$2:$${c}$${last}`;
  const B = v => ({ v, s: 1 }), N = (v, f) => ({ v, f, s: 2 }), NB = (v, f) => ({ v, f, s: 3 });
  const w = [["Entity", "Paid Account", "Project Name", "Posting Date", "TDS Section (Old)", "Section Code", "TDS Section (New)", "Credit (INR)", "Voucher No", "VIH", "Supplier Invoice No", "Supplier", "PAN", "Type of PAN Holder", "Nature", "Invoice Amount", "Taxable Value", "TDS Rate", "TDS Amt", "Validate", "Remarks"].map(B)];
  let mism = 0;
  R.forEach((r, k) => {
    const i = k + 2, sal = r.old === "192 B", tds = sal ? r.tv : rnd(r.tv * r.rate); if (tds !== r.amt) mism++;
    w.push([r.entity, r.paid, r.proj, { v: r.dt, s: 4 }, r.old, r.code, r.nw, N(r.amt), r.vno, r.vih, r.sinv, r.sup, r.pan,
      sal ? null : { v: r.pan.slice(3, 4), f: `MID(M${i},4,1)` }, sal ? "Salaried" : { v: natureOf(r), f: `IF(N${i}="C","Corporate","Other than Corporate")` },
      N(r.invoice), N(r.tv), sal ? null : { v: r.rate, s: 5 }, N(tds, sal ? `Q${i}` : `ROUND(Q${i}*R${i},0)`), { v: tds === r.amt, f: `H${i}=S${i}` }, r.flags.join("; ")]);
  });
  const T = sum(R, r => r.amt);
  w[tot - 1] = [B("Total"), null, null, null, null, null, null, NB(T, `SUBTOTAL(9,H2:H${last})`), null, null, null, null, null, null, null, null, null, null, NB(T, `SUBTOTAL(9,S2:S${last})`), { v: mism + " mismatch", f: `COUNTIF(T2:T${last},FALSE)&" mismatch"`, s: 1 }];
  const ch = challan(res), c = [[B(`TDS payable for ${res.month}, code wise`)], null, ["Code", "Section", "Old Section", "Nature of Payment", "FCRA", "Non FC", "Total"].map(B)];
  ch.forEach((x, j) => { const rr = 4 + j; c.push([x[0], x[1], x[2], x[3], N(x[4], `SUMIFS(${rg("H")},${rg("F")},A${rr},${rg("A")},"FCRA")`), N(x[5], `SUMIFS(${rg("H")},${rg("F")},A${rr},${rg("A")},"Non FC")`), N(x[6], `E${rr}+F${rr}`)]); });
  const ce = 3 + ch.length;
  c.push([B("Total"), null, null, null, NB(sum(ch, x => x[4]), `SUM(E4:E${ce})`), NB(sum(ch, x => x[5]), `SUM(F4:F${ce})`), NB(T, `SUM(G4:G${ce})`)]);
  const slots = challanSlots(R); const c0 = ce + 4;
  c[c0 - 1] = [B("Challans to pay (one challan for each entity and nature)")];
  c[c0] = ["Entity", "Nature", "Code", "Amount"].map(B);
  let rr = c0 + 1;
  for (const s of slots) for (const code of CODE_ORDER.filter(k => s.secs[k])) {
    rr++; c[rr - 1] = [s.entity, s.nature, code, N(s.secs[code], `SUMIFS(${rg("H")},${rg("A")},A${rr},${rg("F")},C${rr},${rg("O")},IF(B${rr}="Salary","Salaried",B${rr}))`)];
  }
  const NO = ["Other than Corporate", "Corporate", "Salaried"], combos = [], seen = new Set();
  for (const r of R) { const k = [r.entity, natureOf(r), r.old, r.nw]; const kk = k.join("|"); if (!seen.has(kk)) { seen.add(kk); combos.push(k); } }
  combos.sort((a, b) => (a[0] === b[0] ? 0 : a[0] === "FCRA" ? -1 : 1) || NO.indexOf(a[1]) - NO.indexOf(b[1]) || (a[2] < b[2] ? -1 : a[2] > b[2] ? 1 : 0) || (a[3] < b[3] ? -1 : 1));
  const s = [["Entity", "Nature", "TDS Section (Old)", "TDS Section (New)", "Total"].map(B)];
  combos.forEach((k, j) => { const r0 = j + 2; s.push([...k, N(sum(R.filter(r => r.entity === k[0] && natureOf(r) === k[1] && r.old === k[2] && r.nw === k[3]), r => r.amt), `SUMIFS(${rg("H")},${rg("A")},A${r0},${rg("O")},B${r0},${rg("E")},C${r0},${rg("G")},D${r0})`)]); });
  s.push([B("Grand Total"), null, null, null, NB(T, `SUM(E2:E${combos.length + 1})`)]);
  const secs = ["192 B", "194 C", "194 I", "194 J"], p = [["Entity", "Paid Account", "Project Name", ...secs, "Total"].map(B)];
  const keys = [...new Map(R.map(r => [[r.entity, r.paid, r.proj].join("|"), [r.entity, r.paid, r.proj]])).values()]
    .sort((a, b) => (a[0] === b[0] ? 0 : a[0] === "FCRA" ? -1 : 1) || ((a[1] !== "General" && a[1] !== "FCRA") - (b[1] !== "General" && b[1] !== "FCRA")) || (a[1] < b[1] ? -1 : a[1] > b[1] ? 1 : 0) || (a[2] < b[2] ? -1 : 1));
  keys.forEach((k, j) => { const r0 = j + 2, sub = R.filter(r => r.entity === k[0] && r.paid === k[1] && r.proj === k[2]);
    p.push([...k, ...secs.map((sc, si) => N(sum(sub.filter(r => r.old === sc), r => r.amt), `SUMIFS(${rg("H")},${rg("A")},$A${r0},${rg("B")},$B${r0},${rg("C")},$C${r0},${rg("E")},${colL(3 + si)}$1)`)), N(sum(sub, r => r.amt), `SUM(D${r0}:G${r0})`)]); });
  const pe = keys.length + 1;
  p.push([B("Total"), null, null, ...secs.map((sc, si) => NB(sum(R.filter(r => r.old === sc), r => r.amt), `SUM(${colL(3 + si)}2:${colL(3 + si)}${pe})`)), NB(T, `SUM(H2:H${pe})`)]);
  const t0 = pe + 4, ownP = [...new Set(R.filter(r => r.entity === "Non FC" && r.paid !== "General").map(r => r.paid))].sort();
  p[t0 - 1] = [B("Internal transfer to General bank (Non FC projects paid from own bank)")];
  p[t0] = ["From", "To", "Amount", "JV No (fill after passing)"].map(B);
  ownP.forEach((o, j) => { const r0 = t0 + 2 + j; p[r0 - 1] = [o, "General", N(sum(R.filter(r => r.entity === "Non FC" && r.paid === o), r => r.amt), `SUMIFS(${rg("H")},${rg("A")},"Non FC",${rg("B")},A${r0})`)]; });
  const te = t0 + 1 + ownP.length;
  p[te] = [B("Total"), null, NB(sum(R.filter(r => r.entity === "Non FC" && r.paid !== "General"), r => r.amt), ownP.length ? `SUM(C${t0 + 2}:C${te})` : "0")];
  const g = [["Entity", "TDS Ledger", "Old Section", "GL Credit", "Reversals (Dr other than payment)", "Net as per GL", "As per Working", "Difference"].map(B)];
  res.gl.forEach((x, j) => { const r0 = j + 2, wk = sum(R.filter(r => r.entity === x.entity && r.old === x.old), r => r.amt);
    g.push([x.entity, x.acc, x.old, N(x.cr), N(x.rev), N(x.cr - x.rev, `D${r0}-E${r0}`), N(wk, `SUMIFS(${rg("H")},${rg("A")},A${r0},${rg("E")},C${r0})`), N(x.cr - x.rev - wk, `F${r0}-G${r0}`)]); });
  const gj = res.gl.length + 2, gs = f => sum(res.gl, f);
  g.push([B("Total"), null, null, NB(gs(x => x.cr), `SUM(D2:D${gj - 1})`), NB(gs(x => x.rev), `SUM(E2:E${gj - 1})`), NB(gs(x => x.cr - x.rev), `SUM(F2:F${gj - 1})`), NB(T, `SUM(G2:G${gj - 1})`), NB(gs(x => x.cr - x.rev) - T, `SUM(H2:H${gj - 1})`)]);
  g.push(["GL Credit and Reversals are taken from the GL dumps as values. Working column is a formula on the Detailed Working."]);
  if ((res.removed || []).length) g.push([`Lines removed from the working by you: Rs ${sum(res.removed, r => r.amt)} (listed on the Exceptions sheet). This is the difference above.`]);
  const p0 = gj + 3;
  g[p0 - 1] = [B("TDS of earlier month paid during this month (for information, not part of this month's working)")];
  g[p0] = ["Entity", "Date", "TDS Ledger", "Voucher No", "Amount", "Narration"].map(B);
  res.payments.forEach((x, k) => { g[p0 + 1 + k] = [x[0], { v: x[1], s: 4 }, x[2], x[3], N(x[4]), x[5]]; });
  const pe2 = p0 + 1 + res.payments.length;
  g[pe2] = [B("Total"), null, null, null, NB(sum(res.payments, x => x[4]), `SUM(E${p0 + 2}:E${pe2})`)];
  const x = [["Row in Working", "Entity", "Voucher No", "Supplier", "TDS", "Point to check", "Status"].map(B)];
  R.forEach((r, k) => r.flags.forEach(f => x.push([k + 2, r.entity, r.vno, r.sup, N(r.amt), f, r.accepted ? "Accepted" : "Open"])));
  if (x.length === 1) x.push(["No exceptions"]);
  const rmv = res.removed || [];
  if (rmv.length) {
    x.push(null, [B("Lines removed from the working by you (they show as a difference in the GL Reconciliation)")], ["Entity", "Date", "Voucher No", "Supplier", "TDS", "TDS Ledger"].map(B));
    rmv.forEach(r => x.push([r.entity, { v: r.dt, s: 4 }, r.vno, r.sup, N(r.amt), r.account]));
    x.push([B("Total"), null, null, null, NB(sum(rmv, r => r.amt))]);
  }
  /* Reversals: which reversal entry was netted into which deduction, and why. */
  const rvH = ["Entity", "Reversal Voucher", "Reversal Date", "Narration of Reversal", "Supplier", "PAN", "Section Code", "Amount Reversed", "Netted into Voucher", "Original Date", "Row in Working", "TDS before", "TDS after", "Taxable before", "Taxable after", "Matched by"].map(B);
  const rv = [[B(`Reversal entries netted off for ${res.month}`)], null, rvH];
  const done = res.reversals || [];
  done.forEach((d, k) => { const i = rv.length + 1, o = d.orig;
    rv.push([o.entity, d.from, { v: d.rv.dt, s: 4 }, d.rv.narr || "", d.sup, o.pan, o.code, N(d.amt), d.to, { v: o.dt, s: 4 }, R.indexOf(o) + 2, N(d.before.amt), N(o.amt, `L${i}-H${i}`), N(d.before.tv), N(o.tv), d.how]); });
  if (done.length) { const a = 4, z = rv.length; rv.push([B("Total"), null, null, null, null, null, null, NB(sum(done, d => d.amt), `SUM(H${a}:H${z})`), null, null, null, NB(sum(done, d => d.before.amt), `SUM(L${a}:L${z})`), NB(sum(done, d => d.orig.amt), `SUM(M${a}:M${z})`)]); }
  else rv.push(["No reversal entries were netted this month."]);
  const left = R.map((r, k) => [r, k]).filter(([r]) => r.amt < 0 && r.old !== "192 B");
  rv.push(null, null, [B("Reversal entries not netted (net these by hand before the quarterly return)")], ["Row in Working", "Entity", "Voucher No", "Date", "Supplier", "Section Code", "Amount", "Point to check"].map(B));
  if (left.length) left.forEach(([r, k]) => rv.push([k + 2, r.entity, r.vno, { v: r.dt, s: 4 }, r.sup, r.code, N(r.amt), r.flags.filter(f => /evers/i.test(f)).join("; ")]));
  else rv.push(["None"]);
  rv.push(null, ["The original line in TDS Detailed Working shows the TDS after netting. The reversal line stays there at nil TDS, so the GL Reconciliation still ties. TDS after is a formula: TDS before less Amount Reversed."]);
  return xlsxFile([
    { name: "TDS Detailed Working", rows: w, freeze: true, filter: `A1:U${last}`, widths: [8, 16, 24, 12, 10, 8, 34, 12, 22, 10, 22, 40, 12, 8, 20, 13, 13, 8, 11, 9, 70] },
    { name: "Challan Summary", rows: c, widths: [10, 22, 12, 34, 14, 14, 14] },
    { name: "Summary", rows: s, widths: [10, 22, 16, 40, 14] },
    { name: "Project Summary", rows: p, widths: [10, 18, 28, 12, 12, 12, 12, 13] },
    { name: "GL Reconciliation", rows: g, widths: [10, 52, 12, 14, 14, 14, 14, 12] },
    { name: "Exceptions", rows: x, widths: [10, 8, 22, 42, 12, 90, 10] },
    { name: "Reversals Netted", rows: rv, widths: [10, 24, 12, 50, 36, 12, 10, 13, 24, 12, 10, 12, 12, 14, 14, 60] },
  ]);
}
/* The supplier and project master as a workbook, for download or backup. */
function masterWorkbook(m) {
  const B = v => ({ v, s: 1 });
  return xlsxFile([
    { name: "Suppliers", rows: [["Supplier", "PAN"].map(B), ...m.suppliers.map(s => [s[0], s[1] || ""])], widths: [50, 14] },
    { name: "Projects", rows: [["Project", "Entity", "Paid from own bank (Non FC)"].map(B), ...m.projects.map(p => [p[0], p[1], p[2] ? "Yes" : ""])], widths: [32, 10, 26] },
  ]);
}
/* Reads the master back from its Suppliers and Projects sheets. */
function masterFromSheets(sh) {
  const sup = [], pro = [];
  for (const r of (sh.Suppliers || []).slice(1)) if (r[0]) sup.push([String(r[0]).trim(), String(r[1] ?? "").trim().toUpperCase()]);
  for (const r of (sh.Projects || []).slice(1)) if (r[0]) pro.push([String(r[0]).trim(), String(r[1] ?? "FCRA").trim(), String(r[2] ?? "").trim().toLowerCase() === "yes"]);
  return { suppliers: sup, projects: pro };
}

/* ================= learning PANs from any file ================= */
/* returns [[name, pan], ...] found in a TDS working, payment sheet or Saral return file */
async function learnFromBook(book) {
  const out = [];
  const add = (n, p) => { p = String(p ?? "").trim().toUpperCase(); n = baseName(n); if (n && PAN_RE.test(p)) out.push([n, p]); };
  for (const name of book.order) {
    const a = await book.aoa(name); if (!a) continue;
    const hi = a.findIndex(r => r && r.some(c => /^(supplier|name of deductee|name)$/i.test(String(c ?? "").trim())) && r.some(c => String(c ?? "").trim().toUpperCase() === "PAN"));
    if (hi < 0) continue;
    const h = a[hi].map(c => String(c ?? "").trim().toLowerCase());
    const ni = h.findIndex(c => c === "supplier" || c === "name of deductee" || c === "name"), pi = h.indexOf("pan");
    for (const r of a.slice(hi + 1)) if (r) add(r[ni], r[pi]);
  }
  return out;
}

/* ================= quarterly return (Form 140, Saral TDS import format) ================= */
/* rows of a monthly TDS Working file (this app's or the older layout) */
async function workingFromBook(book) {
  const a = await book.aoa("TDS Detailed Working");
  if (!a) throw new Error("No 'TDS Detailed Working' sheet in this file");
  const hi = a.findIndex(r => r && r.includes("Supplier") && r.includes("PAN"));
  const h = a[hi]; const ix = k => h.findIndex(c => String(c ?? "").trim() === k);
  const I = { e: ix("Entity"), d: ix("Posting Date"), old: ix("TDS Section (Old)"), nw: ix("TDS Section (New)"), code: ix("Section Code"), amt: ix("Credit (INR)"), v: ix("Voucher No"), sup: ix("Supplier"), pan: ix("PAN"), tv: ix("Taxable Value"), rate: ix("TDS Rate"), q: ix("TDS Amt"), paid: ix("Paid Account") };
  const rows = [];
  for (const r of a.slice(hi + 1)) {
    if (!r || (r[I.e] !== "FCRA" && r[I.e] !== "Non FC")) continue;
    const old = String(r[I.old] ?? "").replace(/\s+/g, " ").trim(); const pan = String(r[I.pan] ?? "").trim().toUpperCase();
    const amt = +r[I.amt] || 0, tv = +r[I.tv] || 0; let rate = +r[I.rate]; if (!(rate > 0)) rate = tv ? r2(amt / tv * 100) / 100 : 0;
    const code = I.code >= 0 && SEC[String(r[I.code])] ? String(r[I.code]) : codeFromLabel(r[I.nw], old, rate, pan);
    rows.push({ entity: r[I.e], dt: toSerial(r[I.d]), old, code, amt, vno: String(r[I.v] ?? ""), sup: baseName(r[I.sup]), pan, tv, rate, paid: String(r[I.paid] ?? "") });
  }
  return rows;
}
/* Reads last quarter's Saral file: deductor details and the deductee master. */
async function prevReturnFromBook(book) {
  if (!book.sheets.DedMaster || !book.sheets.Deduction || !book.sheets.Challan) throw new Error("This is not a Saral TDS return file (DedMaster, Deduction and Challan sheets are needed)");
  const dm = await book.aoa("DedMaster"), dt = await book.aoa("Deductor");
  const ded = [];
  for (const r of dm.slice(2)) if (r && r[0] != null && r[2]) ded.push({ sl: +r[0], name: String(r[2]).trim(), id: +r[3] || +r[0], pan: String(r[15] ?? "").trim().toUpperCase(), code: String(r[16] ?? ""), branch: r[18] });
  const kv = {}; for (const r of dt || []) if (r && r[0] && !(String(r[0]) in kv)) kv[String(r[0]).trim()] = r[1];
  return { ded, deductor: { name: kv.Name, tan: kv.TAN, pan: kv.PAN, quarter: kv.Quarter, year: kv["Tax Year"], person: dt ? (dt.find(r => r && r[0] === "Name" && r[1] !== kv.Name) || [])[1] : "" } };
}
/* Quarter number (1 to 4) of a month key, April to March year. */
const quarterOf = mk => { const m = mk % 100; return m >= 4 && m <= 6 ? 1 : m >= 7 && m <= 9 ? 2 : m >= 10 && m <= 12 ? 3 : 4; };
/* Tax year label such as 2026-27 for a month key. */
const taxYearOf = mk => { const y = Math.floor(mk / 100), m = mk % 100; const s = m >= 4 ? y : y - 1; return `${s}-${String(s + 1).slice(2)}`; };
/* subset of row indexes whose tax adds to target exactly */
function subsetSum(items, target) {
  target = Math.round(target); if (target <= 0) return [];
  const par = new Int32Array(target + 1).fill(-1), from = new Int32Array(target + 1).fill(-1); par[0] = -2;
  for (let i = 0; i < items.length; i++) { const v = Math.round(items[i]); if (v <= 0 || v > target) continue;
    for (let s = target - v; s >= 0; s--) if (par[s] !== -1 && par[s + v] === -1) { par[s + v] = i; from[s + v] = s; } if (par[target] !== -1) break; }
  if (par[target] === -1) return null;
  const pick = []; let s = target; while (s > 0) { pick.push(par[s]); s = from[s]; } return pick;
}
/* slot key for a month */
const slotKey = (mk, entity, nature) => `${mk}|${entity}|${nature}`;
/* Challan slots for the return: non-salary TDS by month, entity and nature. */
function returnSlots(rows) {
  const m = new Map();
  for (const r of rows) {
    if (r.code === "1002") continue;
    const mk = monthKey(r.dt), nat = natureOfPan(r.pan), k = slotKey(mk, r.entity, nat);
    if (!m.has(k)) m.set(k, { key: k, mk, entity: r.entity, nature: nat, secs: {}, n: 0 });
    const s = m.get(k); s.secs[r.code] = (s.secs[r.code] || 0) + r.amt; s.n++;
  }
  const ord = { "Non FC|Corporate": 0, "Non FC|Other than Corporate": 1, "FCRA|Corporate": 2, "FCRA|Other than Corporate": 3 };
  return [...m.values()].sort((a, b) => a.mk - b.mk || ord[a.entity + "|" + a.nature] - ord[b.entity + "|" + b.nature]).map(s => ({ ...s, total: sum(Object.values(s.secs), x => x) }));
}
/* challans: [{key (slot key) or extra:{mk,entity,nature,code,amount}, no, date (serial), bsr, total}] */
const REMARKS = { A: "A-Lower Deduction/No Deduction u/s 395(1)", B: "B-No Deduction u/s 393(6)", T: "T-Transporter with Valid PAN (0%)", Y: "Y-Amount Paid/Credited is Under Threshold", Z: "Z-No Deduction/Lower Deduction u/s 400(1)" };
/* Builds the Form 140 data: deduction records linked to challans, new deductees, issues to fix and control totals. */
/* ================= reversals =================
   A debit on a TDS ledger that is not a "TDS payment made" entry reverses part of
   an earlier deduction. netReversals finds that deduction and nets the reversal
   into it, so the deductee is reported at the right amount. It looks, in order, for:
   1. a deduction whose voucher the reversal's narration names (for example
      "JV-715" for JV-NFC-2026-27-715);
   2. a deduction to the same supplier, when the reversal carries a party;
   3. the only deduction of exactly the reversed amount.
   Every rule keeps to the same entity and section, and to deductions at least as
   large as the reversal. If no rule gives one clear answer the reversal is left as
   it is and flagged with the possible matches, for the user to net by hand.
   The original line keeps a note of the reversal; the reversal line is kept at nil
   TDS with a note, so the GL reconciliation still shows it. */
function refersTo(narr, vno) {
  if (!narr || !vno) return false;
  const n = narr.toUpperCase(), v = String(vno).toUpperCase();
  if (n.includes(v)) return true;
  const m = v.match(/^([A-Z]+)\b.*?-(\d+)$/); if (!m) return false;
  return new RegExp(`\\b${m[1]}[-\\s/:.A-Z0-9]*?[-\\s/:.#]0*${m[2]}\\b`).test(n.replace(/\bNO\.?\s*/g, ""));
}
/* Key of a reversal for the user's confirmed choice: voucher and old section. */
const revKey = r => `${r.vno}|${r.old || r.code}`;
/* choices: { revKey: voucher to net into, or "none" to keep the reversal as it is }
   chosen on the TDS Monthly Working page. A choice overrides the automatic match. */
function netReversals(rows, choices) {
  const done = [];
  for (const rv of rows) {
    if (!(rv.amt < 0) || rv.code === "1002" || rv.old === "192 B") continue;
    const need = -rv.amt, sameGrp = c => c !== rv && c.amt >= need && c.entity === rv.entity && (c.old && rv.old ? c.old === rv.old : c.code === rv.code) && c.code !== "1002";
    const pool = rows.filter(sameGrp);
    /* list the possible deductions for the page's dropdown, before any netting */
    rv.revCands = pool.map(c => ({ vno: c.vno, sup: baseName(c.sup), amt: c.amt, dt: c.dt }));
    rv.revKey = revKey(rv);
    const ch = choices && choices[rv.revKey];
    const pick = list => list.length === 1 ? list[0] : null;
    const latest = list => list.filter(c => !(c.dt > rv.dt)).sort((a, b) => b.dt - a.dt)[0] || null;
    let hit = null, how = "";
    if (ch === "none") {
      rv.flags = (rv.flags || []).filter(f => !/^Reversal entry/.test(f));
      rv.flags.push("Reversal entry kept as it is, by your choice. Net it by hand before the quarterly return");
      continue;
    }
    if (ch) { hit = pool.find(c => c.vno === ch) || null; how = "your confirmation"; }
    const byRef = hit ? [] : pool.filter(c => refersTo(rv.narr, c.vno));
    if (!hit && byRef.length) { hit = pick(byRef); how = "voucher named in the narration"; }
    if (!hit && !byRef.length && rv.sup) {
      const k = keyOf(rv.sup), same = pool.filter(c => keyOf(c.sup) === k);
      hit = pick(same.filter(c => c.amt === need)) || pick(same); how = "same supplier";
      if (!hit && same.length) { hit = latest(same); how = `same supplier, latest of ${same.length} deductions before the reversal, please confirm`; }
    }
    if (!hit && !byRef.length && !rv.sup) { hit = pick(pool.filter(c => c.amt === need)); how = "same amount"; }
    if (!hit) {
      const opts = (byRef.length ? byRef : pool).slice(0, 6).map(c => `${c.vno} ${baseName(c.sup)} Rs ${c.amt}`).join("; ");
      rv.flags = (rv.flags || []).filter(f => !/^Reversal entry/.test(f));
      rv.flags.push(`${ch ? "The deduction you chose is no longer in the list. " : ""}Reversal entry could not be matched to one deduction${opts ? ". Possible: " + opts : ""}. Net it by hand before the quarterly return`);
      continue;
    }
    const before = { amt: hit.amt, tv: hit.tv };
    hit.amt = rnd(hit.amt - need);
    hit.tv = hit.amt === 0 ? 0 : hit.rate ? Math.round(hit.amt / hit.rate) : hit.tv + (rv.tv || 0);
    (hit.flags = hit.flags || []).push(`Reduced by reversal ${rv.vno} of Rs ${need} (matched by ${how}); TDS now Rs ${hit.amt}`);
    rv.flags = (rv.flags || []).filter(f => !/^Reversal entry/.test(f));
    rv.flags.push(`Reversal netted into ${hit.vno} (${baseName(hit.sup)}), matched by ${how}`);
    if (!rv.sup) rv.sup = hit.sup; if (!rv.pan) rv.pan = hit.pan;
    rv.revOf = hit.vno; rv.revHow = how; rv.revNeed = need; rv.amt = 0; rv.tv = 0;
    done.push({ from: rv.vno, to: hit.vno, sup: baseName(hit.sup), amt: need, how, rv, orig: hit, before, revTv: before.tv - hit.tv });
  }
  return done;
}
function buildReturn(monthRows, prev, challans, master, extraRows) {
  const issues = [], rows = [];
  for (const d of netReversals(monthRows)) issues.push({ level: "warn", text: `Reversal ${d.from} of Rs ${d.amt} netted into ${d.to} (${d.sup}), matched by ${d.how}. Please confirm.` });
  const sup = supplierIndex(master ? master.suppliers : []);
  for (const r of monthRows) {
    if (r.code === "1002") continue;
    if (!r.pan || !PAN_RE.test(r.pan)) { const h = sup.find(r.sup); if (h && PAN_RE.test(h.pan)) { r.pan = h.pan; if (h.how !== "exact") r.panNote = `PAN ${h.pan} taken from similar master name "${h.name}"${h.how === "close" ? ` (${Math.round(h.score * 100)}%)` : ""}`; } }
    if (r.panNote) issues.push({ level: "warn", text: `${r.vno} ${r.sup}: ${r.panNote}. Please confirm.` });
    if (r.amt < 0) { issues.push({ level: "stop", text: `Reversal ${r.vno} (${r.amt}) could not be matched to one deduction of the same supplier and section. Net it into the original deduction in the monthly working.` }); continue; }
    if (!r.amt) continue;
    if (!r.code) issues.push({ level: "stop", text: `No section code for ${r.vno} ${r.sup}` });
    if (!PAN_RE.test(r.pan)) issues.push({ level: "stop", text: `PAN missing or invalid for ${r.sup} (${r.vno})` });
    if (rnd(r.tv * r.rate) !== r.amt) issues.push({ level: "warn", text: `${r.vno} ${r.sup}: taxable ${r.tv} x ${r2(r.rate * 100)}% is not ${r.amt}` });
    rows.push({ ...r });
  }
  for (const x of extraRows || []) {
    const pan = String(x.pan || "").trim().toUpperCase(), dt = toSerial(x.date);
    if (!PAN_RE.test(pan) || !dt || !SEC[x.code] || !(+x.amount > 0)) { issues.push({ level: "stop", text: `Nil or lower deduction entry for ${x.name || "a deductee"} is incomplete (PAN, date, section and amount are needed)` }); continue; }
    const tax = Math.round(+x.tax || 0);
    rows.push({ entity: x.entity || "Non FC", dt, old: "", code: x.code, amt: tax, vno: "Nil/lower entry", sup: baseName(x.name), pan, tv: +x.amount, rate: tax ? r2(tax / x.amount * 100) / 100 : 0, remark: REMARKS[x.remark] || x.remark || "", cert: x.cert || "", nil: true });
    if (x.remark === "A" && !x.cert) issues.push({ level: "stop", text: `Certificate number is needed for the lower or nil deduction to ${x.name}` });
  }
  const slots = returnSlots(rows);
  const mks = [...new Set(rows.map(r => monthKey(r.dt)))].sort();
  const quarters = new Set(mks.map(quarterOf)); if (quarters.size > 1) issues.push({ level: "stop", text: "The monthly workings belong to different quarters" });
  const ded = (prev ? prev.ded : []).map(d => ({ ...d }));
  const byPan = new Map(); for (const d of ded) if (d.pan && !byPan.has(d.pan)) byPan.set(d.pan, d);
  let nextSl = ded.reduce((a, d) => Math.max(a, d.sl || 0, d.id || 0), 0) + 1; const newDed = [];
  for (const r of rows) {
    let d = byPan.get(r.pan);
    if (!d) { d = { sl: nextSl, id: nextSl, branch: nextSl, name: r.sup, pan: r.pan, code: r.pan[3] === "C" ? "Companies" : "Other Than Companies", isNew: true }; nextSl++; byPan.set(r.pan, d); ded.push(d); newDed.push(d); }
    r.ded = d;
  }
  const used = []; let serial = 0; const assign = new Map();
  const list = challans.filter(c => c && (c.key || c.extra));
  const extras = list.filter(c => c.extra), mains = list.filter(c => c.key);
  for (const s of slots) {
    const c = mains.find(x => x.key === s.key);
    let rest = rows.filter(r => slotKey(monthKey(r.dt), r.entity, natureOfPan(r.pan)) === s.key);
    for (const x of extras.filter(x => slotKey(x.extra.mk, x.extra.entity, x.extra.nature) === s.key)) {
      const target = Math.round(+x.extra.amount), cand = rest.filter(r => r.code === x.extra.code && r.amt > 0);
      if (sum(cand, r => r.amt) < target) { issues.push({ level: "stop", text: `Older challan ${x.no}: ${x.extra.code} deductions in ${monthName(s.mk)} ${s.entity} ${s.nature} add up to less than ${target}` }); continue; }
      const ser = String(++serial); let picked;
      const pick = cand.length <= 400 ? subsetSum(cand.map(r => r.amt), target) : null;
      if (pick) picked = pick.map(i => cand[i]);
      else {
        // take the largest deductions and split the last one, as done in the Q2 return
        picked = []; let left = target;
        for (const r of [...cand].sort((a, b) => b.amt - a.amt)) {
          if (left <= 0) break;
          if (r.amt <= left) { picked.push(r); left -= r.amt; continue; }
          const partTv = Math.round(left / r.rate), part = { ...r, amt: left, tv: partTv, split: true };
          r.amt -= left; r.tv = r2(r.tv - partTv); r.split = true;
          rows.push(part); picked.push(part); left = 0;
        }
      }
      const ps = new Set(picked);
      for (const r of picked) assign.set(r, { ser, c: x });
      used.push({ ser, c: x, secs: { [x.extra.code]: target }, slot: s, older: true });
      rest = rest.filter(r => !ps.has(r));
    }
    if (!rest.length) continue;
    const t = sum(rest, r => r.amt);
    if (!c || !c.no || !c.date) issues.push({ level: "stop", text: `Challan details missing for ${monthName(s.mk)}, ${s.entity}, ${s.nature} (TDS ${t})` });
    const ser = String(++serial); const secs = {};
    for (const r of rest) { assign.set(r, { ser, c: c || {} }); if (r.amt) secs[r.code] = (secs[r.code] || 0) + r.amt; }
    used.push({ ser, c: c || {}, secs, slot: s });
  }
  for (const r of rows) { const a = assign.get(r); r.ser = a ? a.ser : ""; r.paidOn = a && a.c.date ? toSerial(a.c.date) : null; }
  for (const u of used) {
    const t = sum(Object.values(u.secs), x => x); u.tds = t;
    u.total = +u.c.total || t;
    if (u.c.no && u.total < t) issues.push({ level: "stop", text: `Challan ${u.c.no}: challan amount ${u.total} is less than the TDS ${t} linked to it` });
    if (u.c.date && toSerial(u.c.date) < Math.min(...rows.filter(r => r.ser === u.ser).map(r => r.dt)) && !u.older) issues.push({ level: "warn", text: `Challan ${u.c.no} is dated before the deductions linked to it` });
  }
  rows.sort((a, b) => +a.ser - +b.ser || a.dt - b.dt || (a.vno < b.vno ? -1 : 1));
  const mk0 = mks[0] || 0;
  return {
    rows, used, slots, ded, newDed, issues, quarter: mk0 ? quarterOf(mk0) : 0, taxYear: mk0 ? taxYearOf(mk0) : "", months: mks,
    totals: { records: rows.length, paid: r2(sum(rows, r => r.tv)), tds: sum(rows, r => r.amt), challans: used.length, challanTotal: sum(used, u => u.total) },
  };
}

/* write the Saral TDS file by filling last quarter's file */
function rowXml(r, cells, ht) { return `<row r="${r}"${ht || ""}>${cells.join("")}</row>`; }
/* Cell styles used on a given row of the template, so new rows match it. */
function tplStyles(xml, row) { const m = xml.match(new RegExp(`<row r="${row}"[^>]*>([\\s\\S]*?)</row>`)); const st = {}; if (m) for (const c of m[1].matchAll(/<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>)/g)) { const a = attrs(c[2]); if (a.s) st[c[1]] = a.s; } return st; }
/* XML for one cell in the Saral template, keeping the template's style. */
function cell(ref, v, s, kind) {
  const sa = s ? ` s="${s}"` : "";
  if (v == null || v === "") return `<c r="${ref}"${sa}/>`;
  if (kind === "f") return `<c r="${ref}"${sa}><f>${xe(v.f)}</f><v>${v.v}</v></c>`;
  if (typeof v === "number") return `<c r="${ref}"${sa}><v>${v}</v></c>`;
  return `<c r="${ref}"${sa} t="inlineStr"><is><t xml:space="preserve">${xe(v)}</t></is></c>`;
}
/* Replaces every row from a given row down with new rows. */
function replaceRowsFrom(xml, firstRow, newRowsXml, lastCol) {
  const head = xml.slice(0, xml.indexOf("<sheetData") ); const sdStart = xml.indexOf("<sheetData"); const sdOpenEnd = xml.indexOf(">", sdStart) + 1;
  const sdEnd = xml.indexOf("</sheetData>"); const body = sdEnd > 0 ? xml.slice(sdOpenEnd, sdEnd) : "";
  const keep = (body.match(/<row\b[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g) || []).filter(r => +attrs(r.match(/<row\b([^>]*)/)[1]).r < firstRow).join("");
  let out = head + "<sheetData>" + keep + newRowsXml + "</sheetData>" + (sdEnd > 0 ? xml.slice(sdEnd + 12) : xml.slice(xml.indexOf("/>", sdStart) + 2));
  const lastRow = firstRow - 1 + (newRowsXml.match(/<row /g) || []).length;
  out = out.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:${lastCol}${Math.max(lastRow, firstRow - 1)}"/>`);
  return { xml: out, lastRow };
}
/* Column pairs (section, amount) on the Saral Challan sheet. */
const DETAIL_COLS = [["K", "L"], ["P", "Q"], ["T", "U"], ["X", "Y"], ["AJ", "AK"], ["AN", "AO"], ["AR", "AS"], ["AV", "AW"], ["AZ", "BA"], ["BD", "BE"], ["BH", "BI"], ["BL", "BM"], ["BP", "BQ"], ["BT", "BU"], ["BX", "BY"], ["CB", "CC"], ["CF", "CG"], ["CJ", "CK"], ["CN", "CO"], ["CR", "CS"]];
/* Fills last quarter's Saral file in place with this quarter's deductions, challans and deductees. */
async function writeReturn(tplBuf, ret) {
  const book = await readBook(tplBuf); const z = book.z;
  const path = n => book.sheets[n].path; const xmlOf = async n => z.text(path(n));
  const changed = new Map();
  // Deduction
  let dx = await xmlOf("Deduction"); const ds = tplStyles(dx, 3);
  const cx0 = await xmlOf("Challan"), cs0 = tplStyles(cx0, 4);
  const styleXml = await z.text("xl/styles.xml");
  const xfs = ((styleXml.match(/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/) || ["", ""])[1].match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)) || [];
  const fmtOf = i => +((attrs(((xfs[+i] || "").match(/<xf\b([^>]*)/) || ["", ""])[1]).numFmtId) || 0);
  const fmtCode = id => { const m = styleXml.match(new RegExp(`<numFmt numFmtId="${id}" formatCode="([^"]*)"`)); return m ? m[1] : ""; };
  const isDateFmt = id => (id >= 14 && id <= 22) || (id >= 164 && /(d+[^a-z]*m+|m+[^a-z]*y+|d+[^a-z]*y+)/i.test(fmtCode(id).replace(/\[[^\]]*\]/g, "")));
  const dateStyle = [cs0.E, ds.Q, ds.P].find(x => x && isDateFmt(fmtOf(x))) || "";
  const general = ds.A && fmtOf(ds.A) === 0 ? ds.A : "";
  for (const c of Object.keys(ds)) ds[c] = general;
  ds.Q = dateStyle;
  const dRows = ret.rows.map((r, i) => { const n = i + 3, S = c => ds[c];
    return rowXml(n, [cell(`A${n}`, i + 1, S("A")), cell(`B${n}`, r.ded.id, S("B")), cell(`C${n}`, r.ded.name, S("C")), cell(`E${n}`, SEC[r.code][0], S("E")),
      cell(`G${n}`, r2(r.tv), S("G")), cell(`H${n}`, fmtDate(r.dt), S("H")), cell(`J${n}`, r.rate, S("J")), cell(`K${n}`, r.amt, S("K")),
      cell(`P${n}`, fmtDate(r.dt), S("P")), cell(`Q${n}`, r.paidOn, S("Q")), cell(`R${n}`, r.ser, S("R")), cell(`V${n}`, r.remark || "", S("V")), cell(`W${n}`, r.cert || "", S("W"))]); }).join("");
  const d1 = replaceRowsFrom(dx, 3, dRows, "EU"); changed.set(path("Deduction"), d1.xml);
  // Challan
  let cx = cx0; const cs = cs0; cs.E = dateStyle; for (const c of Object.keys(cs)) if (c !== "E" && isDateFmt(fmtOf(cs[c]))) cs[c] = general;
  const cRows = ret.used.map((u, i) => { const n = i + 4, S = c => cs[c]; const cells = [cell(`A${n}`, u.ser, S("A")), cell(`B${n}`, "IT Act 2025", S("B")), cell(`C${n}`, "200-Payable by Taxpayer", S("C")),
      cell(`D${n}`, String(u.c.no || ""), S("D")), cell(`E${n}`, u.c.date ? toSerial(u.c.date) : null, S("E")), cell(`F${n}`, String(u.c.bsr || ""), S("F")), cell(`G${n}`, "Cash/ePayment", S("G")), cell(`H${n}`, u.total, S("H"))];
    const codes = CODE_ORDER.filter(k => u.secs[k]); const amts = [];
    codes.forEach((k, j) => { const [sc, ac] = DETAIL_COLS[j]; cells.push(cell(`${sc}${n}`, SEC[k][0], S(sc))); cells.push(cell(`${ac}${n}`, u.secs[k], S(ac))); amts.push(`${ac}${n}`); });
    cells.push(cell(`AF${n}`, { f: amts.join("+") || "0", v: u.tds }, S("AF"), "f"));
    cells.sort((a, b) => colIdx(a.match(/r="([A-Z]+)/)[1]) - colIdx(b.match(/r="([A-Z]+)/)[1]));
    return rowXml(n, cells); }).join("");
  changed.set(path("Challan"), replaceRowsFrom(cx, 4, cRows, "CU").xml);
  // DedMaster: append new deductees
  let mx = await xmlOf("DedMaster"); const lastRowNo = Math.max(2, ...[...mx.matchAll(/<row r="(\d+)"/g)].map(m => +m[1]));
  const ms = tplStyles(mx, lastRowNo);
  const mRows = ret.newDed.map((d, i) => { const n = lastRowNo + 1 + i, S = c => ms[c];
    return rowXml(n, [cell(`A${n}`, d.sl, S("A")), cell(`C${n}`, d.name, S("C")), cell(`D${n}`, d.id, S("D")), cell(`L${n}`, "All", S("L")), cell(`P${n}`, d.pan, S("P")), cell(`Q${n}`, d.code, S("Q")), cell(`R${n}`, "No", S("R")), cell(`S${n}`, d.branch, S("S"))]); }).join("");
  if (mRows) { const sdEnd = mx.indexOf("</sheetData>"); mx = mx.slice(0, sdEnd) + mRows + mx.slice(sdEnd); mx = mx.replace(/<dimension ref="([A-Z]+\d+):([A-Z]+)\d+"\/>/, `<dimension ref="$1:$2${lastRowNo + ret.newDed.length}"/>`); }
  changed.set(path("DedMaster"), mx);
  // Deductor: quarter and tax year
  if (book.sheets.Deductor) {
    let tx = await xmlOf("Deductor");
    const setB = (label, value) => { const i = book.ss.indexOf(label); if (i < 0) return;
      const m = tx.match(new RegExp(`<c r="A(\\d+)"[^>]*t="s"[^>]*><v>${i}</v></c>`)); if (!m) return; const rn = m[1];
      const re = new RegExp(`<c r="B${rn}"([^>]*?)(?:/>|>[\\s\\S]*?</c>)`); const cm = tx.match(re); const s = cm ? (attrs(cm[1]).s || "") : "";
      const nc = cell(`B${rn}`, value, s); tx = cm ? tx.replace(re, nc) : tx.replace(m[0], m[0] + nc); };
    setB("Quarter", `Quarter ${ret.quarter}`); setB("Tax Year", ret.taxYear);
    changed.set(path("Deductor"), tx);
  }
  // workbook: filter ranges, drop calc chain
  let wb = await z.text("xl/workbook.xml");
  wb = wb.replace(/(<definedName name="_xlnm\._FilterDatabase"[^>]*>Deduction!\$A\$1:\$[A-Z]+\$)\d+/, `$1${ret.rows.length + 2}`)
         .replace(/(<definedName name="_xlnm\._FilterDatabase"[^>]*>DedMaster!\$A\$1:\$[A-Z]+\$)\d+/, `$1${lastRowNo + ret.newDed.length}`)
         .replace(/<calcPr\b([^>]*?)\/>/, (m, a) => `<calcPr${a.replace(/\s*fullCalcOnLoad="[^"]*"/, "")} fullCalcOnLoad="1"/>`);
  changed.set("xl/workbook.xml", wb);
  let rels = await z.text("xl/_rels/workbook.xml.rels"); rels = rels.replace(/<Relationship [^>]*Target="calcChain\.xml"\/>/, ""); changed.set("xl/_rels/workbook.xml.rels", rels);
  let ct = await z.text("[Content_Types].xml"); ct = ct.replace(/<Override PartName="\/xl\/calcChain\.xml"[^>]*\/>/, ""); changed.set("[Content_Types].xml", ct);
  const files = [];
  for (const name of z.names) { if (name === "xl/calcChain.xml") continue; files.push({ name, data: changed.has(name) ? changed.get(name) : await z.bytes(name) }); }
  return zip(files);
}
/* review workbook: deductee rows and challans in plain form */
function returnReviewWorkbook(ret) {
  const B = v => ({ v, s: 1 }), N = v => ({ v, s: 2 });
  const d = [["Sl", "Challan Serial", "Deductee Id", "Name", "PAN", "Code", "Section", "Amount Paid", "Date", "Rate", "TDS", "Entity", "Voucher No", "New Deductee", "Remarks"].map(B)];
  ret.rows.forEach((r, i) => d.push([i + 1, r.ser, r.ded.id, r.ded.name, r.pan, r.code, SEC[r.code][0], N(r2(r.tv)), { v: r.dt, s: 4 }, { v: r.rate, s: 5 }, N(r.amt), r.entity, r.vno, r.ded.isNew ? "Yes" : "", [r.split ? "Split across two challans" : "", r.remark ? r.remark + (r.cert ? " " + r.cert : "") : ""].filter(Boolean).join("; ")]));
  const c = [["Serial", "Challan No", "Date", "BSR", "Month", "Entity", "Nature", "Challan Amount", "TDS linked", "Sections"].map(B)];
  ret.used.forEach(u => c.push([u.ser, String(u.c.no || ""), u.c.date ? { v: toSerial(u.c.date), s: 4 } : "", String(u.c.bsr || ""), monthName(u.slot.mk) + (u.older ? " (older challan)" : ""), u.slot.entity, u.slot.nature, N(u.total), N(u.tds), CODE_ORDER.filter(k => u.secs[k]).map(k => `${k}: ${u.secs[k]}`).join(", ")]));
  const t = [["Control totals", ""].map(B), ["Deductee records", ret.totals.records], ["Amount paid", N(ret.totals.paid)], ["Tax deducted", N(ret.totals.tds)], ["Challans", ret.totals.challans], ["Total challan amount", N(ret.totals.challanTotal)], [], [B("Points to check")], ...ret.issues.map(x => [x.level === "stop" ? "Must fix" : "Check", x.text])];
  return xlsxFile([{ name: "Deductees", rows: d, freeze: true, filter: `A1:O${ret.rows.length + 1}`, widths: [6, 8, 10, 40, 12, 7, 32, 14, 12, 7, 11, 8, 22, 9, 40] }, { name: "Challans", rows: c, widths: [7, 12, 12, 10, 26, 8, 20, 14, 12, 60] }, { name: "Control Totals", rows: t, widths: [22, 90] }]);
}

/* ================= challan reconciliation (optional check at filing) ================= */
const digits = s => String(s ?? "").replace(/\D/g, "");
/* parse a pasted or typed list of deposited challans: one per line,
   fields in order challan number, date, BSR code, amount; split by tab, comma or 2+ spaces */
/* Reads a pasted list of deposited challans: number, date, BSR, amount per line. */
function parseDeposited(text) {
  const out = [];
  for (const raw of String(text ?? "").split(/\r?\n/)) {
    const line = raw.trim(); if (!line) continue;
    let f = line.includes("\t") ? line.split("\t") : line.includes(",") ? line.split(",") : line.split(/\s{2,}/);
    f = f.map(x => x.trim());
    const last = f[f.length - 1] || "";
    if (/challan|bsr|amount|date|particular/i.test(line) && !/\d/.test(last)) continue; // header line
    const no = f[0] || "", date = f[1] || "", bsr = f[2] || "", amount = Math.round(+String(f[3] ?? "").replace(/[^\d.-]/g, "") || 0);
    if (!no && !amount) continue;
    out.push({ no, date, dt: toSerial(date), bsr, amount });
  }
  return out;
}
/* compare the return's challans (ret.used) with the deposited list; pure, no side effects */
function reconcileChallans(used, deposited) {
  const dep = deposited.map((d, i) => ({ ...d, i, usedBy: null }));
  const lines = used.map(u => {
    const no = String(u.c.no || "").trim();
    let m = no ? dep.find(d => d.usedBy == null && String(d.no).trim() === no) : null;
    if (!m && digits(no)) m = dep.find(d => d.usedBy == null && digits(d.no) && +digits(d.no) === +digits(no));
    const ret = { no, dt: u.c.date ? toSerial(u.c.date) : null, bsr: String(u.c.bsr || ""), total: Math.round(+u.total || 0) };
    const diffs = { amount: false, date: false, bsr: false };
    if (m) {
      m.usedBy = u.ser;
      diffs.amount = Math.round(+m.amount) !== ret.total;
      diffs.date = !!(ret.dt && m.dt && m.dt !== ret.dt);
      diffs.bsr = !!(ret.bsr && m.bsr && digits(m.bsr) !== digits(ret.bsr));
    }
    return { ser: u.ser, older: !!u.older, slot: u.slot, ret, dep: m || null, diffs, found: !!m, ok: !!m && !diffs.amount && !diffs.date && !diffs.bsr };
  });
  return { lines, extra: dep.filter(d => d.usedBy == null), matched: lines.filter(l => l.ok).length };
}

/* ================= challan receipt PDF ================= */
/* Reads an Income Tax Department Challan Receipt (ITNS 281N) PDF in the browser with no
   outside library and pulls out the challan number, date, BSR code, total amount, deductor
   TAN, nature (from the Major Head) and the section wise amounts. The receipt uses Type0
   fonts, so each glyph code is turned back into text through the font's ToUnicode map. */
/* Unpacks a zlib (FlateDecode) PDF stream. */
async function inflateZlib(bytes) {
  try { return new Uint8Array(await new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate"))).arrayBuffer()); }
  catch (e) { try { return await inflate(bytes.subarray(2)); } catch (e2) { return null; } }
}
/* Bytes to a string with one character per byte. */
function latin1(u) { let s = ""; for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode.apply(null, u.subarray(i, i + 8192)); return s; }
/* A one character per byte string back to bytes. */
function bytesOf(s) { const a = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) a[i] = s.charCodeAt(i) & 255; return a; }
/* The raw bytes between stream and endstream in a PDF object. */
function pdfStreamBytes(body) { const m = /stream\r?\n/.exec(body); if (!m) return null; let d = body.slice(m.index + m[0].length); d = d.replace(/\r?\nendstream[\s\S]*$/, ""); return bytesOf(d); }
/* Hex groups of four (UTF-16) to text. */
function hexToStr(h) { let s = ""; for (let i = 0; i < h.length; i += 4) s += String.fromCharCode(parseInt(h.substr(i, 4), 16)); return s; }
/* Reads a font's ToUnicode map: glyph code to text. */
function parseToUnicode(cmap) {
  const map = {}; let m;
  const bc = /beginbfchar([\s\S]*?)endbfchar/g;
  while ((m = bc.exec(cmap))) { const r = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g; let x; while ((x = r.exec(m[1]))) map[parseInt(x[1], 16)] = hexToStr(x[2]); }
  const br = /beginbfrange([\s\S]*?)endbfrange/g;
  while ((m = br.exec(cmap))) {
    const body = m[1];
    const ar = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*\[([\s\S]*?)\]/g; let x;
    while ((x = ar.exec(body))) { const lo = parseInt(x[1], 16), ds = x[3].match(/<([0-9A-Fa-f]+)>/g) || []; ds.forEach((d, i) => map[lo + i] = hexToStr(d.replace(/[<>]/g, ""))); }
    const plain = body.replace(/<[0-9A-Fa-f]+>\s*<[0-9A-Fa-f]+>\s*\[[\s\S]*?\]/g, "");
    const rr = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g;
    while ((x = rr.exec(plain))) { const lo = parseInt(x[1], 16), hi = parseInt(x[2], 16), base = parseInt(x[3], 16); for (let i = 0; i <= hi - lo; i++) map[lo + i] = String.fromCharCode(base + i); }
  }
  return map;
}
/* Plain text of a PDF: decodes every text run through its font's ToUnicode map. */
async function pdfText(bytes) {
  const s = latin1(bytes), objs = {}; let m;
  const or = /(\d+)\s+0\s+obj([\s\S]*?)endobj/g;
  while ((m = or.exec(s))) objs[+m[1]] = m[2];
  const fontObj = {};
  for (const k in objs) { const fm = /\/Font\s*<<([\s\S]*?)>>/.exec(objs[k]); if (fm) { const r = /\/(F\d+)\s+(\d+)\s+0\s+R/g; let x; while ((x = r.exec(fm[1]))) fontObj[x[1]] = +x[2]; } }
  const fmap = {};
  for (const name in fontObj) { const b = objs[fontObj[name]] || "", tu = /\/ToUnicode\s+(\d+)\s+0\s+R/.exec(b); if (tu && objs[+tu[1]] != null) { const sb = pdfStreamBytes(objs[+tu[1]]); if (sb) { const inf = await inflateZlib(sb); if (inf) fmap[name] = parseToUnicode(latin1(inf)); } } }
  let out = "";
  for (const k in objs) {
    const body = objs[k]; if (/\/ToUnicode/.test(body)) continue;
    const sb = pdfStreamBytes(body); if (!sb) continue;
    const inf = await inflateZlib(sb); if (!inf) continue;
    const d = latin1(inf); if (d.indexOf("TJ") < 0 && d.indexOf("Tj") < 0) continue;
    let cur = null, t;
    // a TJ array never contains "]", so [^\]]* keeps the match from running past it into
    // a later array and swallowing the font changes (for example the "[] 0 d" dash operator)
    const tr = /\/(F\d+)[\d.\s]+Tf|\[([^\]]*)\]\s*TJ|<([0-9A-Fa-f]+)>\s*Tj/g;
    while ((t = tr.exec(d))) {
      if (t[1]) { cur = t[1]; continue; }
      const map = fmap[cur] || {};
      if (t[2] != null) {
        for (const p of t[2].split(/(<[0-9A-Fa-f]+>)/)) {
          if (p.charAt(0) === "<") { const h = p.slice(1, -1); for (let i = 0; i < h.length; i += 4) out += map[parseInt(h.substr(i, 4), 16)] || ""; }
          else { for (const a of (p.match(/-?\d+\.?\d*/g) || [])) if (Math.abs(+a) >= 100) out += " "; }
        }
      } else if (t[3] != null) { for (let i = 0; i < t[3].length; i += 4) out += map[parseInt(t[3].substr(i, 4), 16)] || ""; }
    }
    out += "\n";
  }
  return out;
}
/* Month abbreviations used in challan dates such as 04-Dec-2026. */
const CH_MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
/* A challan date to yyyy-mm-dd. */
function challanDateIso(s) {
  let m = /(\d{1,2})[-/\s]+([A-Za-z]{3,})[-/\s]+(\d{4})/.exec(s);
  if (m) { const mo = CH_MONTHS[m[2].slice(0, 3).toLowerCase()]; if (mo) return `${m[3]}-${String(mo).padStart(2, "0")}-${m[1].padStart(2, "0")}`; }
  m = /(\d{1,2})[-/](\d{1,2})[-/](\d{4})/.exec(s);
  if (m) return `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  return "";
}
/* Pulls the challan number, BSR, date, amount, TAN, nature and section amounts out of receipt text. */
function parseChallanText(text) {
  const t = String(text || "").replace(/₹/g, " ").replace(/\s+/g, " ");
  const pick = re => { const m = re.exec(t); return m ? m[1].trim() : ""; };
  const no = pick(/Challan\s*No\.?\s*:?\s*(\d+)/i);
  const bsr = pick(/BSR\s*code\s*:?\s*(\d+)/i);
  const dateRaw = pick(/Date\s*of\s*Deposit\s*:?\s*([0-9]{1,2}[-/\s][A-Za-z0-9]+[-/\s][0-9]{2,4})/i);
  const totalRaw = pick(/Amount\s*\(in\s*Rs\.?\)\s*:?\s*(?:Rs\.?|INR)?\s*([\d,]+)/i);
  const tan = pick(/TAN\s*:?\s*([A-Z]{4}\d{5}[A-Z])/i).toUpperCase();
  const headCode = pick(/Major\s*Head[^\n]*?\((\d{4})\)/i);
  const nature = headCode === "0020" ? "Corporate" : headCode === "0021" ? "Other than Corporate" : "";
  const sections = {}; let x;
  // the code can run straight on from the section number (for example "3923921002"), so no
  // word boundary before it; the first amount after a code is its tax, which is the row total
  const sr = /(1002|1008|1009|1023|1024|1026|1027)[^\d]{0,6}?([\d,]+)/g;
  while ((x = sr.exec(t))) { const c = x[1]; if (!(c in sections)) sections[c] = +x[2].replace(/,/g, ""); }
  const total = +totalRaw.replace(/,/g, "") || 0, salary = sections["1002"] || 0;
  return { tan, no, bsr, dateIso: challanDateIso(dateRaw), total, nonSalaryTotal: total - salary, nature, sections, ok: !!(no && total) };
}
/* Reads one challan receipt PDF into its details. */
async function readChallanPdf(bytes) { return parseChallanText(await pdfText(bytes)); }
/* pick the one slot a parsed challan belongs to: same nature, and the slot's TDS equal to
   the challan's non-salary amount. Returns the slot or null if none or more than one. */
function matchChallanSlot(parsed, slots) {
  const cand = slots.filter(s => !parsed.nature || s.nature === parsed.nature);
  const near = tol => cand.filter(s => Math.abs(s.total - parsed.nonSalaryTotal) <= tol);
  let hit = near(1);
  if (hit.length !== 1) { const t2 = near(5); if (t2.length === 1) hit = t2; }
  return hit.length === 1 ? hit[0] : null;
}
