// Save one requisition sheet, already read in the browser:
// { name, file_name, item_col, qty_col, rows: [{ item_code, seq, line_no, item_name, department, poc, color, lot, channel, month, remark, qty }] }
import { checkPortalKey, rpc, rest } from "../lib/db.js";

export default async function handler(req, res) {
  if (!checkPortalKey(req)) return res.status(401).json({ error: "Wrong portal key" });
  try {
    if (req.method === "DELETE") {
      const id = String(req.query.id || "");
      if (!/^[0-9a-f-]{36}$/.test(id)) return res.status(400).json({ error: "id missing" });
      await rest(`pd_req_sheet?id=eq.${id}`, { method: "DELETE" });
      return res.json({ deleted: true });
    }
    if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });
    const b = req.body || {};
    if (!b.name || !Array.isArray(b.rows) || !b.rows.length) return res.status(400).json({ error: "Sheet name and rows are required" });
    const out = await rpc("pd_save_req_sheet", { p_name: String(b.name).trim(), p_file_name: b.file_name || null, p_item_col: b.item_col || null, p_qty_col: b.qty_col || null, p_rows: b.rows });
    return res.json(out);
  } catch (e) {
    return res.status(500).json({ error: e.message });
  }
}
