// Builds the ETD reminder from the PO mapper Excel and sends it with Resend.
// Shared by /api/send-reminder (button in the portal) and /api/cron-reminder (daily).
import * as XLSX from "xlsx";
import { get, put } from "@vercel/blob";

const PATHS = {
  mapper: { file: "po-mapper/latest.xlsx", meta: "po-mapper/meta.json" },
  grn: { file: "grn/latest.xlsx", meta: "grn/meta.json" },
};
const CLOSED = /total received|cancel|closed/i;
const COLS = {
  po: ["po number", "po no"], poDate: ["po date"], plan: ["plan no"], party: ["party name", "supplier"],
  inv: ["item code"], item: ["item name"], dept: ["department", "item department"], uom: ["uom"],
  netQty: ["net po qty", "order qty"], received: ["received qty"], pending: ["pending qty", "po pending qty"],
  status: ["po status"], etd: ["etd", "etd delivery date", "delivery date"],
};

// ---------- auth ----------
export function checkPortalKey(req) {
  const key = process.env.PORTAL_KEY;
  if (!key) return true; // no key configured: open (set PORTAL_KEY in Vercel to lock it)
  return req.headers["x-portal-key"] === key;
}

// ---------- storage (private Vercel Blob) ----------
export async function saveFile(buffer, fileName, kind = "mapper") {
  const P = PATHS[kind];
  await put(P.file, buffer, { access: "private", allowOverwrite: true, addRandomSuffix: false, contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const meta = { kind, fileName, uploadedAt: new Date().toISOString(), size: buffer.length };
  await put(P.meta, JSON.stringify(meta), { access: "private", allowOverwrite: true, addRandomSuffix: false, contentType: "application/json" });
  return meta;
}
async function readBlob(path) {
  const r = await get(path, { access: "private", useCache: false });
  if (!r || r.statusCode !== 200) return null;
  return Buffer.from(await new Response(r.stream).arrayBuffer());
}
export const loadFile = (kind = "mapper") => readBlob(PATHS[kind].file);
export async function loadMeta(kind = "mapper") { const b = await readBlob(PATHS[kind].meta); return b ? JSON.parse(b.toString()) : null; }

// ---------- parsing ----------
const norm = (s) => String(s ?? "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
const num = (v) => (typeof v === "number" ? v : parseFloat(String(v ?? "").replace(/[^0-9.\-]/g, "")) || 0);
function toIso(v) {
  if (v == null || v === "") return "";
  if (v instanceof Date && !isNaN(v)) { const d = new Date(v.getTime() + 12 * 3600e3); return d.toISOString().slice(0, 10); }
  if (typeof v === "number" && v > 20000 && v < 80000) return new Date(Date.UTC(1899, 11, 30) + v * 864e5).toISOString().slice(0, 10);
  const s = String(v).trim();
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
  if (m) return `${m[3].length === 2 ? "20" + m[3] : m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  return "";
}
export function parseLines(buffer) {
  const wb = XLSX.read(buffer, { type: "buffer", cellDates: true });
  for (const name of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null });
    const hi = rows.slice(0, 40).findIndex((r) => (r || []).some((c) => ["po number", "po no"].includes(norm(c))));
    if (hi < 0) continue;
    const heads = rows[hi].map(norm), idx = {};
    for (const [k, names] of Object.entries(COLS))
      for (const n of names) { const i = heads.findIndex((h) => h === n || h.startsWith(n + " ")); if (i >= 0) { idx[k] = i; break; } }
    if (idx.etd === undefined) continue;
    const g = (r, k) => (idx[k] !== undefined ? r[idx[k]] : null);
    return rows.slice(hi + 1).filter((r) => r && String(g(r, "po") ?? "").trim()).map((r) => ({
      po: String(g(r, "po")).trim(), poDate: toIso(g(r, "poDate")), plan: String(g(r, "plan") ?? "").trim(),
      party: String(g(r, "party") ?? "").trim(), inv: String(g(r, "inv") ?? "").trim(), item: String(g(r, "item") ?? "").trim(),
      dept: String(g(r, "dept") ?? "").trim() || "(no department)", uom: String(g(r, "uom") ?? "").trim(),
      netQty: num(g(r, "netQty")), received: num(g(r, "received")), pending: num(g(r, "pending")),
      status: String(g(r, "status") ?? "").trim(), etd: toIso(g(r, "etd")),
    }));
  }
  throw new Error("No sheet with 'PO Number' and 'ETD' columns found.");
}

// ---------- GRN register (Goods_Receive_Details export) ----------
// Columns used: PO NO., BARCODE (= Item Code / INV), QTY, GRC NO., GRC DATE.
export function sheetKind(buffer) {
  const wb = XLSX.read(buffer, { type: "buffer", sheetRows: 40 });
  for (const name of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null });
    for (const r of rows) {
      const h = (r || []).map(norm);
      if (h.includes("grc no") && h.includes("po no")) return "grn";
      if (h.some((x) => x === "po number" || x === "po no") && h.some((x) => x.startsWith("etd"))) return "mapper";
    }
  }
  return null;
}
export const grnKey = (po, inv) => `${String(po ?? "").trim().toUpperCase()}|${String(inv ?? "").trim().toUpperCase()}`;
export function parseGrn(buffer) {
  const wb = XLSX.read(buffer, { type: "buffer", cellDates: true });
  for (const name of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null });
    const hi = rows.slice(0, 40).findIndex((r) => (r || []).map(norm).includes("grc no"));
    if (hi < 0) continue;
    const h = rows[hi].map(norm);
    const col = (...n) => h.findIndex((x) => n.includes(x));
    const iPo = col("po no"), iInv = col("barcode", "item code"), iQty = col("qty"), iGrc = col("grc no"), iDate = col("grc date");
    const printRow = rows.slice(0, hi).flat().find((c) => /print date/i.test(String(c ?? "")));
    const map = {};
    let count = 0;
    for (const r of rows.slice(hi + 1)) {
      if (!r || !r[iPo] || !r[iInv]) continue;
      const k = grnKey(r[iPo], r[iInv]);
      const e = (map[k] ||= { qty: 0, last: "", grcs: [] });
      e.qty += num(r[iQty]);
      const d = toIso(r[iDate]); if (d > e.last) e.last = d;
      const g = String(r[iGrc] ?? "").trim(); if (g && !e.grcs.includes(g)) e.grcs.push(g);
      count++;
    }
    return { map, rows: count, printDate: printRow ? toIso(String(printRow).replace(/.*print date\s*:?\s*/i, "")) : "" };
  }
  throw new Error("No sheet with 'GRC NO.' and 'PO NO.' columns found.");
}
// Received Qty = larger of the sheet's received total and the GRN total for that PO + item.
// When a PO has the same item on several lines, only the extra GRN qty is spread over them,
// filling each line up to its Net PO Qty in order (any excess goes on the last line).
export function applyGrn(lines, grn) {
  if (!grn) return lines;
  const out = lines.map((l) => ({ ...l, sheetReceived: l.received, grnQty: null, grnLast: "", grnNos: "" }));
  const groups = new Map();
  out.forEach((l) => { const k = grnKey(l.po, l.inv); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(l); });
  for (const [k, ls] of groups) {
    const g = grn.map[k];
    if (!g) continue;
    ls.forEach((l) => { l.grnQty = g.qty; l.grnLast = g.last; l.grnNos = g.grcs.join(", "); });
    let extra = g.qty - ls.reduce((t, l) => t + l.received, 0);
    if (extra <= 0.0001) continue;
    ls.forEach((l, j) => {
      const room = j === ls.length - 1 ? extra : Math.max(0, Math.min(extra, (l.netQty || 0) - l.received));
      if (room <= 0) return;
      l.received += room; extra -= room;
      l.pending = Math.max(0, (l.netQty || 0) - l.received);
    });
  }
  return out;
}

// ---------- selecting ----------
// "Today" in India time, so the 7:45 AM IST run counts the right day.
export function todayIso(tz = process.env.REMIND_TZ || "Asia/Kolkata") {
  return new Intl.DateTimeFormat("en-CA", { timeZone: tz, year: "numeric", month: "2-digit", day: "2-digit" }).format(new Date());
}
const addDays = (iso, n) => new Date(Date.parse(iso + "T00:00:00Z") + n * 864e5).toISOString().slice(0, 10);
const diffDays = (a, b) => Math.round((Date.parse(b + "T00:00:00Z") - Date.parse(a + "T00:00:00Z")) / 864e5);

export function pick(lines, { today = todayIso(), days = 7, dept = "", overdue = true } = {}) {
  const end = addDays(today, days), due = [], od = [];
  for (const l of lines) {
    if (!(l.pending > 0) || !l.etd || CLOSED.test(l.status)) continue;
    if (dept && l.dept.toLowerCase() !== dept.toLowerCase()) continue;
    if (l.etd >= today && l.etd <= end) due.push(l);
    else if (l.etd < today && overdue) od.push(l);
  }
  const sort = (a, b) => a.etd.localeCompare(b.etd) || a.po.localeCompare(b.po);
  return { today, days, due: due.sort(sort), overdue: od.sort(sort) };
}

// ---------- email ----------
const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);
const fmtQty = (n) => new Intl.NumberFormat("en-IN", { maximumFractionDigits: 2 }).format(n);
const fmtDate = (iso) => new Date(iso + "T00:00:00Z").toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric", timeZone: "UTC" });
function byPo(lines) {
  const m = new Map();
  for (const l of lines) { if (!m.has(l.po)) m.set(l.po, []); m.get(l.po).push(l); }
  return [...m.entries()].map(([po, ls]) => ({ po, lines: ls, etd: ls.map((x) => x.etd).sort()[0], party: ls[0].party, depts: [...new Set(ls.map((x) => x.dept))].sort().join(", ") }));
}
function when(etd, today) {
  const d = diffDays(today, etd);
  return d === 0 ? "Today" : d > 0 ? `in ${d} day${d > 1 ? "s" : ""}` : `${-d} day${d < -1 ? "s" : ""} late`;
}
function table(lines, today, label) {
  const rows = byPo(lines).map((p) => {
    const items = p.lines.map((l) => `${l.item || l.inv} (${fmtQty(l.pending)} ${l.uom})`);
    const shown = items.slice(0, 3).join("; ") + (items.length > 3 ? ` … +${items.length - 3} more` : "");
    return `<tr><td>${fmtDate(p.etd)}</td><td>${when(p.etd, today)}</td><td><b>${esc(p.po)}</b></td><td>${esc(p.party)}</td><td>${esc(p.depts)}</td><td>${esc(shown)}</td></tr>`;
  });
  return `<table class="t" cellspacing="0"><tr><th>ETD</th><th>${label}</th><th>PO Number</th><th>Supplier</th><th>Department</th><th>Pending items</th></tr>${rows.join("")}</table>`;
}
function deptTable(due, od) {
  const m = new Map();
  const add = (l, i) => { if (!m.has(l.dept)) m.set(l.dept, [new Set(), 0, new Set(), 0]); const r = m.get(l.dept); r[i].add(l.po); r[i + 1]++; };
  due.forEach((l) => add(l, 0)); od.forEach((l) => add(l, 2));
  const rows = [...m.entries()].sort((a, b) => b[1][1] + b[1][3] - (a[1][1] + a[1][3]))
    .map(([d, r]) => `<tr><td>${esc(d)}</td><td>${r[0].size}</td><td>${r[1]}</td><td>${r[2].size}</td><td>${r[3]}</td></tr>`);
  return `<table class="t" cellspacing="0" style="width:auto"><tr><th>Department</th><th>Due POs</th><th>Due lines</th><th>Overdue POs</th><th>Overdue lines</th></tr>${rows.join("")}</table>`;
}
export function buildEmail({ today, days, due, overdue }, scope = "", note = "") {
  const duePos = byPo(due).length, odPos = byPo(overdue).length;
  const subject = `PO ETD reminder${scope ? " – " + scope : ""}: ${duePos} PO(s) due in next ${days} days, ${odPos} overdue (${fmtDate(today)})`;
  const html = `<html><head><style>
.t{border-collapse:collapse;width:100%}
.t th{text-align:left;padding:6px 8px;background:#f1f3f5;border-bottom:1px solid #ccc;font-size:12px;white-space:nowrap}
.t td{padding:5px 8px;border-bottom:1px solid #eee;font-size:12px;vertical-align:top}
</style></head><body><div style="font-family:Segoe UI,Arial,sans-serif;color:#222">
<p>Hello,</p>
<p>Open PO lines with ETD between <b>${fmtDate(today)}</b> and <b>${fmtDate(addDays(today, days))}</b>${overdue.length ? ", and lines already past their ETD with quantity still pending" : ""}. Please follow up with the suppliers. The full line-by-line list is attached (CSV).</p>
<p style="font-size:14px"><b style="color:#b54708">${duePos} PO(s) / ${due.length} line(s)</b> due in the next ${days} days &nbsp;·&nbsp; <b style="color:#c01048">${odPos} PO(s) / ${overdue.length} line(s)</b> overdue</p>
${scope ? "" : `<h3 style="margin:18px 0 6px">By department</h3>${deptTable(due, overdue)}`}
<h3 style="margin:18px 0 6px;color:#b54708">Due in the next ${days} days</h3>${due.length ? table(due, today, "Due") : "<p>None.</p>"}
<h3 style="margin:18px 0 6px;color:#c01048">Overdue (ETD passed, qty pending)</h3>${overdue.length ? table(overdue, today, "Late by") : "<p>None.</p>"}
<p style="color:#888;font-size:11px;margin-top:20px">Automatic reminder from PO Tracking Desk. Lines with Pending Qty 0 or status Total Received/Cancelled are left out. ${esc(note)}</p>
</div></body></html>`;
  const line = (p) => `  ${fmtDate(p.etd)}  ${p.po}  ${p.party}  (${p.lines.length} line(s))`;
  const text = [`PO ETD reminder – ${fmtDate(today)}`, "", `DUE IN NEXT ${days} DAYS`, ...(byPo(due).map(line).length ? byPo(due).map(line) : ["  None"]),
    "", "OVERDUE", ...(byPo(overdue).map(line).length ? byPo(overdue).map(line) : ["  None"]), "", "Full list attached (CSV)."].join("\n");
  const csvRows = [["Bucket", "ETD", "Days", "PO Number", "PO Date", "Supplier", "Department", "Plan No", "Item Code", "Item Name", "UOM", "Net PO Qty", "Received Qty", "Pending Qty", "PO Status", "GRN Qty", "Last GRN Date", "GRN Nos"]];
  for (const [b, arr] of [["Due", due], ["Overdue", overdue]])
    for (const l of arr) csvRows.push([b, l.etd, diffDays(today, l.etd), l.po, l.poDate, l.party, l.dept, l.plan, l.inv, l.item, l.uom, l.netQty, l.received, l.pending, l.status, l.grnQty ?? "", l.grnLast || "", l.grnNos || ""]);
  const csv = "﻿" + csvRows.map((r) => r.map((v) => `"${String(v ?? "").replace(/"/g, '""')}"`).join(",")).join("\r\n");
  return { subject, html, text, attachment: { filename: `po_etd_reminder_${scope ? scope.replace(/[^\w-]+/g, "_") + "_" : ""}${today}.csv`, content: Buffer.from(csv).toString("base64") } };
}

// ---------- sending ----------
const emails = (s) => String(s || "").split(/[,;]/).map((x) => x.trim()).filter(Boolean);
async function resend(mail, to, cc = []) {
  const res = await fetch("https://api.resend.com/emails", {
    method: "POST",
    headers: { Authorization: `Bearer ${process.env.RESEND_API_KEY}`, "Content-Type": "application/json" },
    body: JSON.stringify({ from: process.env.MAIL_FROM, to, ...(cc.length ? { cc } : {}), ...(process.env.MAIL_REPLY_TO ? { reply_to: emails(process.env.MAIL_REPLY_TO) } : {}),
      subject: mail.subject, html: mail.html, text: mail.text, attachments: [mail.attachment] }),
  });
  const body = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(`Resend: ${body.message || res.status}`);
  return body.id;
}

// RECIPIENTS_BY_DEPT example: {"Label":"a@x.com,b@x.com","Runner":"c@x.com"}
function deptRecipients() {
  try { return JSON.parse(process.env.RECIPIENTS_BY_DEPT || "{}"); } catch { return {}; }
}

export async function runReminder({ days = Number(process.env.REMIND_DAYS || 7), dept = "", overdue = true, perDept = true } = {}) {
  for (const k of ["RESEND_API_KEY", "MAIL_FROM", "MAIL_TO"]) if (!process.env[k]) throw new Error(`${k} is not set in Vercel environment variables.`);
  const buf = await loadFile("mapper");
  if (!buf) throw new Error("No PO mapper file on the server yet. Upload it on the ETD reminders page.");
  const grnBuf = await loadFile("grn");
  const grn = grnBuf ? parseGrn(grnBuf) : null;
  const lines = applyGrn(parseLines(buf), grn);
  const sel = pick(lines, { days, dept, overdue });
  const sent = [];
  if (!sel.due.length && !sel.overdue.length) return { sent, due: 0, overdue: 0 };
  const to = emails(process.env.MAIL_TO), cc = emails(process.env.MAIL_CC);
  const grnNote = grn ? `Received qty updated from the GRN register${grn.printDate ? " printed " + fmtDate(grn.printDate) : ""}.` : "";
  const main = buildEmail(sel, dept, grnNote);
  sent.push({ id: await resend(main, to, cc), to, subject: main.subject });
  if (perDept && !dept) {
    for (const [d, list] of Object.entries(deptRecipients())) {
      const s = pick(lines, { days, dept: d, overdue });
      if (!s.due.length && !s.overdue.length) continue;
      const m = buildEmail(s, d, grnNote);
      sent.push({ id: await resend(m, emails(list)), to: emails(list), subject: m.subject });
    }
  }
  return { sent, due: sel.due.length, overdue: sel.overdue.length };
}
