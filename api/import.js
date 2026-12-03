// POST an Excel file (raw body). Used by the portal's Upload page and by the Gmail script.
// Detects PO register / GRN register / PO mapper sheet. Gmail script also sends x-message-id so
// the same email is never imported twice.
import { checkPortalKey } from "../lib/db.js";
import { importFile } from "../lib/importer.js";

export const config = { api: { bodyParser: false } };
const h = (req, k) => { const v = req.headers[k]; return v ? decodeURIComponent(String(v)) : null; };

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });
  if (!checkPortalKey(req)) return res.status(401).json({ error: "Wrong portal key" });
  try {
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const buf = Buffer.concat(chunks);
    if (!buf.length) return res.status(400).json({ error: "Empty file" });
    const out = await importFile(buf, { fileName: h(req, "x-file-name") || "", messageId: h(req, "x-message-id"), sender: h(req, "x-sender"), subject: h(req, "x-subject") });
    return res.status(200).json(out);
  } catch (e) {
    return res.status(400).json({ error: e.message });
  }
}
