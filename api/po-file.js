// POST: store the uploaded PO mapper Excel (private Vercel Blob). GET: download it; ?meta=1 for its details.
import { checkPortalKey, saveFile, loadFile, loadMeta, parseLines } from "../lib/reminder.js";

export const config = { api: { bodyParser: false } };

export default async function handler(req, res) {
  if (!checkPortalKey(req)) return res.status(401).json({ error: "Wrong portal key" });
  try {
    if (req.method === "POST") {
      const chunks = [];
      for await (const c of req) chunks.push(c);
      const buf = Buffer.concat(chunks);
      if (!buf.length) return res.status(400).json({ error: "Empty file" });
      const lines = parseLines(buf); // reject files the reminder can't read
      const meta = await saveFile(buf, decodeURIComponent(req.headers["x-file-name"] || "po_mapper.xlsx"));
      return res.status(200).json({ ok: true, lines: lines.length, ...meta });
    }
    if (req.method === "GET") {
      const meta = await loadMeta();
      if (req.query.meta) return res.status(200).json(meta ? { url: "/api/po-file", ...meta } : {});
      const buf = await loadFile();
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
