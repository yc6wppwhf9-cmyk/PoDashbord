// Readers for the ERP Excel exports. Used by the portal upload and by the Gmail script import.
import * as XLSX from "xlsx";

export const norm = (s) => String(s ?? "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
export const num = (v) => {
  if (v == null || v === "" || v === "-") return null;
  if (typeof v === "number") return v;
  const n = parseFloat(String(v).replace(/[^0-9.\-]/g, ""));
  return isNaN(n) ? null : n;
};
export function toIso(v) {
  if (v == null || v === "" || v === "-") return "";
  if (v instanceof Date && !isNaN(v)) return new Date(v.getTime() + 12 * 3600e3).toISOString().slice(0, 10);
  if (typeof v === "number" && v > 20000 && v < 80000) return new Date(Date.UTC(1899, 11, 30) + v * 864e5).toISOString().slice(0, 10);
  const s = String(v).trim();
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
  if (m) return `${m[3].length === 2 ? "20" + m[3] : m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  return "";
}
const str = (v) => { const s = String(v ?? "").trim(); return s || null; };

export const readBook = (buffer) => XLSX.read(buffer, { type: "buffer", cellDates: true });
const sheetRows = (wb, name) => XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null });

// Which export is this? grn | mapper | po_register | null
export function detectKind(wb) {
  for (const name of wb.SheetNames) {
    for (const r of sheetRows(wb, name).slice(0, 40)) {
      const h = (r || []).map(norm);
      if (h.includes("grc no") && h.includes("po no")) return "grn";
      if (h.includes("po number") && h.some((x) => x.startsWith("etd"))) return "mapper";
      if (h.some((x) => ["po number", "po no", "purchase order no"].includes(x)) && h.some((x) => ["order qty", "po pending qty", "pending qty"].includes(x))) return "po_register";
    }
  }
  return null;
}

function headerIndex(rows, test) { return rows.slice(0, 40).findIndex((r) => (r || []).some((c) => test(norm(c)))); }
function colFinder(heads) {
  const used = new Set();
  return (...aliases) => {
    for (const a of aliases) { const i = heads.findIndex((h, j) => !used.has(j) && h === a); if (i >= 0) { used.add(i); return i; } }
    for (const a of aliases) { const i = heads.findIndex((h, j) => !used.has(j) && a.length > 4 && h.includes(a)); if (i >= 0) { used.add(i); return i; } }
    return -1;
  };
}
// nth occurrence of the same item in the same PO, so repeated items stay separate lines
function withSeq(lines) {
  const seen = new Map();
  for (const l of lines) { const k = `${l.po_number}|${l.item_code}`; const n = (seen.get(k) || 0) + 1; seen.set(k, n); l.seq = n; }
  return lines;
}

// ERP "Purchase_Order_Report_New"
export function parsePoRegister(wb) {
  for (const name of wb.SheetNames) {
    const rows = sheetRows(wb, name);
    const hi = headerIndex(rows, (h) => ["po number", "po no", "purchase order no"].includes(h));
    if (hi < 0) continue;
    const f = colFinder(rows[hi].map(norm));
    const c = {
      po: f("po number", "po no", "purchase order no"), created: f("po creation date", "po created date", "creation date"),
      remarks: f("po remarks"), orderDate: f("order date", "po date"), valid: f("valid till", "validity", "valid upto"),
      delivery: f("delivery date", "due date", "expected date"), party: f("party name", "supplier name", "supplier", "vendor name"),
      item: f("item code"), dept: f("item department", "department"), itemName: f("item name", "item description"),
      rate: f("item rate", "rate"), uom: f("uom", "unit"), order: f("order qty", "ordered qty"), recv: f("po received qty", "received qty"),
      cancel: f("po cancelled qty", "cancelled qty"), pending: f("po pending qty", "pending qty", "balance qty"), status: f("po status", "status"),
      net: f("net amount", "amount"), site: f("site name", "site"), by: f("created by", "buyer"),
    };
    const g = (r, k) => (c[k] >= 0 ? r[c[k]] : null);
    const lines = [];
    for (const r of rows.slice(hi + 1)) {
      if (!r) continue;
      const po = str(g(r, "po"));
      if (!po || /^p(age|g)\.?\s*:/i.test(po)) continue;
      const order = num(g(r, "order")) || 0, recv = num(g(r, "recv")) || 0, cancel = num(g(r, "cancel")) || 0;
      const pending = num(g(r, "pending"));
      lines.push({
        po_number: po, item_code: (str(g(r, "item")) || "").toUpperCase(), item_name: str(g(r, "itemName")), department: str(g(r, "dept")),
        uom: str(g(r, "uom")), party: str(g(r, "party")), site: str(g(r, "site")), created_by: str(g(r, "by")), remarks: str(g(r, "remarks")),
        po_date: toIso(g(r, "created")) || toIso(g(r, "orderDate")), delivery_date: toIso(g(r, "delivery")), valid_till: toIso(g(r, "valid")),
        rate: num(g(r, "rate")), order_qty: order, cancel_qty: cancel, recv_qty: recv,
        pending_qty: pending == null ? Math.max(0, order - recv - cancel) : pending, net_amount: num(g(r, "net")), status: str(g(r, "status")),
      });
    }
    if (lines.length) return withSeq(lines);
  }
  throw new Error("No PO register sheet found (needs PO Number and Order Qty columns).");
}

// The one-time "PO mapper" sheet (PO lines, some already tagged with a requisition sheet name)
export function parseMapper(wb) {
  for (const name of wb.SheetNames) {
    const rows = sheetRows(wb, name);
    const hi = headerIndex(rows, (h) => h === "po number");
    if (hi < 0) continue;
    const f = colFinder(rows[hi].map(norm));
    const c = {
      poDate: f("po date"), po: f("po number"), plan: f("plan no"), party: f("party name"), item: f("item code"), itemName: f("item name"),
      dept: f("department"), uom: f("uom"), order: f("order qty"), cancel: f("cancelled qty"), net: f("net po qty"), recv: f("received qty"),
      pending: f("pending qty"), status: f("po status"), etd: f("etd delivery date", "etd"), sheet: f("requisition sheet"),
    };
    if (c.etd < 0) continue;
    const g = (r, k) => (c[k] >= 0 ? r[c[k]] : null);
    const lines = [];
    for (const r of rows.slice(hi + 1)) {
      if (!r || !str(g(r, "po"))) continue;
      const net = num(g(r, "net")), order = num(g(r, "order"));
      lines.push({
        po_number: str(g(r, "po")), item_code: (str(g(r, "item")) || "").toUpperCase(), item_name: str(g(r, "itemName")), department: str(g(r, "dept")),
        uom: str(g(r, "uom")), party: str(g(r, "party")), remarks: str(g(r, "plan")), po_date: toIso(g(r, "poDate")), delivery_date: toIso(g(r, "etd")),
        order_qty: order ?? net, cancel_qty: num(g(r, "cancel")) || 0, recv_qty: num(g(r, "recv")) || 0, pending_qty: num(g(r, "pending")) || 0,
        status: str(g(r, "status")), req_sheet: str(g(r, "sheet")), net_qty: net ?? order,
      });
    }
    if (lines.length) return withSeq(lines);
  }
  throw new Error("No PO mapper sheet found (needs PO Number and ETD columns).");
}

// GRN register "Goods_Receive_Details". Rows are summed per GRC no. + item code + lot (one receipt line).
export function parseGrn(wb) {
  for (const name of wb.SheetNames) {
    const rows = sheetRows(wb, name);
    const hi = headerIndex(rows, (h) => h === "grc no");
    if (hi < 0) continue;
    const f = colFinder(rows[hi].map(norm));
    const c = {
      sp: f("stock point name"), sup: f("supplier name"), grc: f("grc no"), grcDate: f("grc date"), docDate: f("doc date"), docNo: f("doc no"),
      poDate: f("po date"), po: f("po no"), lot: f("lot no"), dept: f("department"), item: f("barcode", "item code"), itemName: f("item name"),
      qty: f("qty"), landed: f("landed cost"), remarks: f("remarks"),
    };
    const g = (r, k) => (c[k] >= 0 ? r[c[k]] : null);
    const lines = new Map();
    let count = 0;
    for (const r of rows.slice(hi + 1)) {
      if (!r || !str(g(r, "grc"))) continue;
      const item = (str(g(r, "item")) || "").toUpperCase(), lot = str(g(r, "lot"));
      const k = `${str(g(r, "grc"))}|${item}|${lot || ""}`;
      const e = lines.get(k);
      count++;
      if (e) { e.qty += num(g(r, "qty")) || 0; e.landed_cost = (e.landed_cost || 0) + (num(g(r, "landed")) || 0); continue; }
      lines.set(k, {
        grc_no: str(g(r, "grc")), grc_date: toIso(g(r, "grcDate")), po_number: str(g(r, "po")), po_date: toIso(g(r, "poDate")), item_code: item || null,
        lot, item_name: str(g(r, "itemName")), qty: num(g(r, "qty")) || 0, stock_point: str(g(r, "sp")), supplier: str(g(r, "sup")),
        department: str(g(r, "dept")), doc_no: str(g(r, "docNo")), doc_date: toIso(g(r, "docDate")), landed_cost: num(g(r, "landed")),
        remarks: str(g(r, "remarks")),
      });
    }
    return { lines: [...lines.values()], rows: count };
  }
  throw new Error("No GRN register sheet found (needs GRC NO. and PO NO. columns).");
}
