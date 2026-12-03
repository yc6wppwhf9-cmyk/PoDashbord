// Imports an Excel export into the database: PO register, GRN register or the one-time PO mapper sheet.
import { rest, rpc, rpcChunked, selectAll } from "./db.js";
import { readBook, detectKind, parsePoRegister, parseMapper, parseGrn } from "./parse.js";

const LABEL = { po_register: "PO register", grn: "GRN register", mapper: "PO mapper sheet" };

// Map PO mapper lines that name a requisition sheet onto that sheet's lines with the same item code.
// PO lines that already have a mapping are left alone, so this never overwrites work done in the app.
async function mapFromMapper(lines) {
  const tagged = lines.filter((l) => l.req_sheet && l.item_code);
  if (!tagged.length) return { mapped: 0, missingSheets: [] };
  const sheets = await selectAll("pd_req_sheet", "select=id,name");
  const byName = new Map(sheets.map((s) => [s.name.trim().toLowerCase(), s.id]));
  const missing = new Set();
  const reqLines = await selectAll("pd_req_line", "select=id,sheet_id,item_code,qty");
  const maps = await selectAll("pd_po_map", "select=po_line_id,req_line_id,qty");
  const used = new Map(), mappedPo = new Set(maps.map((m) => m.po_line_id));
  for (const m of maps) used.set(m.req_line_id, (used.get(m.req_line_id) || 0) + Number(m.qty));
  const poIds = new Map();
  const pos = [...new Set(tagged.map((l) => l.po_number))];
  for (let i = 0; i < pos.length; i += 80) {
    const inList = pos.slice(i, i + 80).map((p) => `"${p.replace(/"/g, '\\"')}"`).join(",");
    for (const r of await rest(`pd_po_line?select=id,po_number,item_code,seq&po_number=in.(${encodeURIComponent(inList)})`))
      poIds.set(`${r.po_number}|${r.item_code}|${r.seq}`, r.id);
  }
  let mapped = 0;
  for (const l of tagged) {
    const sheetId = byName.get(l.req_sheet.trim().toLowerCase());
    if (!sheetId) { missing.add(l.req_sheet); continue; }
    const poLineId = poIds.get(`${l.po_number}|${l.item_code}|${l.seq}`);
    if (!poLineId || mappedPo.has(poLineId)) continue;
    const cands = reqLines.filter((r) => r.sheet_id === sheetId && r.item_code === l.item_code);
    if (!cands.length) continue;
    let left = Number(l.net_qty || l.order_qty || 0);
    const alloc = [];
    cands.forEach((r, i) => {
      const room = i === cands.length - 1 ? left : Math.max(0, Math.min(left, Number(r.qty) - (used.get(r.id) || 0)));
      if (room > 0) { alloc.push({ req_line_id: r.id, qty: room }); used.set(r.id, (used.get(r.id) || 0) + room); left -= room; }
    });
    if (alloc.length) { await rpc("pd_set_po_map", { p_po_line_id: poLineId, p_alloc: alloc, p_by: "PO mapper sheet" }); mapped++; mappedPo.add(poLineId); }
  }
  return { mapped, missingSheets: [...missing] };
}

export async function importFile(buffer, { fileName = "", messageId = null, sender = null, subject = null } = {}) {
  if (messageId) {
    const seen = await rest(`pd_inbound?select=id,status&message_id=eq.${encodeURIComponent(messageId)}`);
    if (seen.length) return { duplicate: true, detail: "This email was already imported." };
  }
  let kind = null, rows = 0, detail = "", status = "imported", result = {};
  try {
    const wb = readBook(buffer);
    kind = detectKind(wb);
    if (kind === "po_register") {
      const lines = parsePoRegister(wb);
      const r = await rpcChunked("pd_upsert_po_lines", lines, { p_source: "register" });
      const added = r.reduce((t, x) => t + x.new, 0);
      rows = lines.length; result = { added, updated: rows - added };
      detail = `${rows} PO lines · ${added} new`;
    } else if (kind === "grn") {
      const g = parseGrn(wb);
      const r = await rpcChunked("import_grn_lines", g.lines);
      rows = g.rows; result = { receiptLines: g.lines.length, written: r.reduce((t, x) => t + x, 0) };
      detail = `${g.rows} GRN rows · ${g.lines.length} receipt lines`;
    } else if (kind === "mapper") {
      const lines = parseMapper(wb);
      const dbRows = lines.map(({ req_sheet, net_qty, ...l }) => l);
      const r = await rpcChunked("pd_upsert_po_lines", dbRows, { p_source: "mapper" });
      const m = await mapFromMapper(lines);
      rows = lines.length; result = { added: r.reduce((t, x) => t + x.new, 0), ...m };
      detail = `${rows} PO lines · ${m.mapped} mapped from the sheet` + (m.missingSheets.length ? ` · requisitions not uploaded yet: ${m.missingSheets.join(", ")}` : "");
    } else {
      throw new Error("Not a PO register, GRN register or PO mapper sheet.");
    }
  } catch (e) {
    status = "failed"; detail = e.message;
  }
  await rest("pd_inbound", { method: "POST", body: { message_id: messageId, kind, sender, subject, file_name: fileName, status, detail, rows }, headers: { Prefer: "return=minimal" } });
  if (status === "failed") throw new Error(detail);
  return { kind, label: LABEL[kind], rows, detail, ...result };
}
