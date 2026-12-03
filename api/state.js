// Data for the portal, in parts so each response stays small:
//   ?part=po&offset=0   PO lines (4000 per call)     ?part=grn&offset=0   GRN totals per PO + item
//   ?part=req           requisition sheets + lines   ?part=map            mappings
//   ?part=log           last imports
import { checkPortalKey, selectAll } from "../lib/db.js";

const PAGE = 4000;
export default async function handler(req, res) {
  if (!checkPortalKey(req)) return res.status(401).json({ error: "Wrong portal key" });
  const off = Math.max(0, Number(req.query.offset) || 0);
  res.setHeader("Cache-Control", "no-store");
  try {
    switch (req.query.part) {
      case "po": {
        const rows = await selectAll("pd_po_line", "select=id,po_number,item_code,seq,item_name,department,uom,party,site,created_by,remarks,po_date,delivery_date,valid_till,rate,order_qty,cancel_qty,recv_qty,pending_qty,net_amount,status,source,first_seen_at", { from: off, max: PAGE });
        return res.json({ rows, next: rows.length === PAGE ? off + PAGE : null });
      }
      case "grn": {
        const rows = await selectAll("pd_grn_total", "select=po_key,item_key,grn_qty,grn_last,grc_nos", { order: "po_key,item_key", from: off, max: PAGE });
        return res.json({ rows, next: rows.length === PAGE ? off + PAGE : null });
      }
      case "req": {
        const sheets = await selectAll("pd_req_sheet", "select=id,name,file_name,item_col,qty_col,line_count,uploaded_at", { order: "name" });
        const lines = await selectAll("pd_req_line", "select=id,sheet_id,item_code,seq,line_no,item_name,department,poc,color,lot,channel,month,remark,qty");
        return res.json({ sheets, lines });
      }
      case "map":
        return res.json({ rows: await selectAll("pd_po_map", "select=id,po_line_id,req_line_id,qty,mapped_by,mapped_at") });
      case "log":
        return res.json({ rows: await selectAll("pd_inbound", "select=kind,sender,subject,file_name,status,detail,rows,received_at", { order: "received_at.desc", max: 30 }) });
      default:
        return res.status(400).json({ error: "Unknown part" });
    }
  } catch (e) {
    return res.status(500).json({ error: e.message });
  }
}
