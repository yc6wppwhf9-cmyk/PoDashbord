// Builds the daily ETD reminder from the PO lines in the database and sends it with Resend.
// Used by /api/send-reminder (button in the portal) and /api/cron-reminder (every morning).
import { selectAll } from "./db.js";

const CLOSED = /total received|cancel|closed|short close/i;
const key = (po, item) => `${String(po ?? "").trim().toUpperCase()}|${String(item ?? "").trim().toUpperCase()}`;

// Open PO lines with Received Qty raised by the GRN register where it shows more.
// Same rule as the portal: per PO + item, received = max(ERP total, GRN total); the extra is
// spread over that item's lines in order, up to each line's ordered qty.
export async function loadOpenLines() {
  const rows = await selectAll("pd_po_line", "select=id,po_number,item_code,seq,item_name,department,uom,party,remarks,po_date,delivery_date,order_qty,cancel_qty,recv_qty,pending_qty,status");
  const grn = new Map((await selectAll("pd_grn_total", "select=po_key,item_key,grn_qty,grn_last,grc_nos", { order: "po_key,item_key" })).map((g) => [`${g.po_key}|${g.item_key}`, g]));
  const groups = new Map();
  const lines = rows.map((r) => ({
    id: r.id, po: r.po_number, inv: r.item_code, item: r.item_name, dept: r.department || "(no department)", uom: r.uom, party: r.party,
    plan: r.remarks, poDate: r.po_date || "", etd: r.delivery_date || "", status: r.status || "",
    netQty: Math.max(0, Number(r.order_qty || 0) - Number(r.cancel_qty || 0)), received: Number(r.recv_qty || 0),
    pending: Number(r.pending_qty || 0), grnQty: null, grnLast: "", grnNos: "",
  }));
  lines.forEach((l) => { const k = key(l.po, l.inv); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(l); });
  for (const [k, ls] of groups) {
    const g = grn.get(k); if (!g) continue;
    ls.forEach((l) => { l.grnQty = Number(g.grn_qty); l.grnLast = g.grn_last || ""; l.grnNos = g.grc_nos || ""; });
    let extra = Number(g.grn_qty) - ls.reduce((t, l) => t + l.received, 0);
    ls.forEach((l, j) => {
      if (extra <= 0.0001) return;
      const room = j === ls.length - 1 ? extra : Math.max(0, Math.min(extra, l.netQty - l.received));
      if (room <= 0) return;
      l.received += room; extra -= room; l.pending = Math.max(0, l.netQty - l.received);
    });
  }
  return lines;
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
export function buildEmail({ today, days, due, overdue }, scope = "", note = "", banner = "") {
  const duePos = byPo(due).length, odPos = byPo(overdue).length;
  const subject = `PO ETD reminder${scope ? " – " + scope : ""}: ${duePos} PO(s) due in next ${days} days, ${odPos} overdue (${fmtDate(today)})`;
  const html = `<html><head><style>
.t{border-collapse:collapse;width:100%}
.t th{text-align:left;padding:6px 8px;background:#f1f3f5;border-bottom:1px solid #ccc;font-size:12px;white-space:nowrap}
.t td{padding:5px 8px;border-bottom:1px solid #eee;font-size:12px;vertical-align:top}
</style></head><body><div style="font-family:Segoe UI,Arial,sans-serif;color:#222">
<p>Hello,</p>
<p>Open PO lines with ETD between <b>${fmtDate(today)}</b> and <b>${fmtDate(addDays(today, days))}</b>${overdue.length ? ", and lines already past their ETD with quantity still pending" : ""}. Please follow up with the suppliers. The full line-by-line list is attached (CSV).</p>
${banner}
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
  const lines = await loadOpenLines();
  if (!lines.length) throw new Error("No PO lines in the database yet. Upload the PO register or the PO mapper sheet first.");
  const sel = pick(lines, { days, dept, overdue });
  const sent = [];
  if (!sel.due.length && !sel.overdue.length) return { sent, due: 0, overdue: 0 };
  const to = emails(process.env.MAIL_TO), cc = emails(process.env.MAIL_CC);
  const grnNote = "Received qty includes the latest GRN register.";
  // Open PO lines nobody has mapped to a requisition yet
  const mappedIds = new Set((await selectAll("pd_po_map", "select=po_line_id")).map((m) => m.po_line_id));
  const unmapped = lines.filter((l) => l.pending > 0 && !CLOSED.test(l.status) && !mappedIds.has(l.id)).length;
  const app = process.env.APP_URL || "";
  const banner = unmapped && !dept
    ? `<p style="background:#eef0ff;padding:8px 12px;border-radius:6px"><b>${unmapped} open PO line(s)</b> are not mapped to a requisition yet.${app ? ` <a href="${esc(app)}#map">Map them in PO Desk</a>.` : ""}</p>`
    : "";
  const main = buildEmail(sel, dept, grnNote, banner);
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
