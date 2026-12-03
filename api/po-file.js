// POST: store an uploaded PO mapper or GRN register Excel (private Vercel Blob); the kind is detected from its columns.
// GET ?kind=mapper|grn: download it; add &meta=1 for its details.
import { checkPortalKey, saveFile, loadFile, loadMeta, parseLines, parseGrn, sheetKind } from "../lib/reminder.js";

export const config = { api: { bodyParser: false } };

export default async function handler(req, res) {
  if (!checkPortalKey(req)) return res.status(401).json({ error: "Wrong portal key" });
  try {
    if (req.method === "POST") {
      const chunks = [];
      for await (const c of req) chunks.push(c);
      const buf = Buffer.concat(chunks);
      if (!buf.length) return res.status(400).json({ error: "Empty file" });
      const kind = sheetKind(buf);
      if (!kind) return res.status(400).json({ error: "Not a PO mapper sheet (needs PO Number + ETD) or a GRN register (needs GRC NO. + PO NO.)" });
      const rows = kind === "grn" ? parseGrn(buf).rows : parseLines(buf).length; // reject files the reminder can't read
      const meta = await saveFile(buf, decodeURIComponent(req.headers["x-file-name"] || `${kind}.xlsx`), kind);
      return res.status(200).json({ ok: true, rows, ...meta });
    }
    if (req.method === "GET") {
      const kind = req.query.kind === "grn" ? "grn" : "mapper";
      const meta = await loadMeta(kind);
      if (req.query.meta) return res.status(200).json(meta ? { url: `/api/po-file?kind=${kind}`, ...meta } : {});
      const buf = await loadFile(kind);
      if (!buf) return res.status(404).json({ error: "No file uploaded yet" });
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Cache-Control", "no-store");
      return res.status(200).send(buf);
    }
    return res.status(405).json({ error: "Method not allowed" });
  } catch (e) {
    return res.status(500).json({ error: e.message });
  }
}
