// Save the mapping of one PO line: { po_line_id, alloc: [{ req_line_id, qty }], by }.
// An empty alloc removes the mapping.
import { checkPortalKey, rpc } from "../lib/db.js";

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });
  if (!checkPortalKey(req)) return res.status(401).json({ error: "Wrong portal key" });
  try {
    const items = Array.isArray(req.body) ? req.body : [req.body || {}];
    let saved = 0;
    for (const b of items) {
      const id = Number(b.po_line_id);
      if (!id) return res.status(400).json({ error: "po_line_id missing" });
      const alloc = (b.alloc || []).map((a) => ({ req_line_id: Number(a.req_line_id), qty: Number(a.qty) })).filter((a) => a.req_line_id && a.qty > 0);
      await rpc("pd_set_po_map", { p_po_line_id: id, p_alloc: alloc, p_by: String(b.by || "").slice(0, 80) || null });
      saved++;
    }
    return res.json({ saved });
  } catch (e) {
    return res.status(500).json({ error: e.message });
  }
}
