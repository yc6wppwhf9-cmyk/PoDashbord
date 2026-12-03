// "Send email now" button on the ETD reminders page.
import { checkPortalKey } from "../lib/db.js";
import { runReminder } from "../lib/reminder.js";

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });
  if (!checkPortalKey(req)) return res.status(401).json({ error: "Wrong portal key" });
  try {
    const { days = 7, dept = "", overdue = true } = req.body || {};
    const out = await runReminder({ days: Math.min(Math.max(Number(days) || 7, 1), 60), dept: String(dept || ""), overdue: overdue !== false, perDept: !dept });
    if (!out.sent.length) return res.status(200).json({ ...out, note: "Nothing due or overdue — no email sent." });
    return res.status(200).json(out);
  } catch (e) {
    return res.status(500).json({ error: e.message });
  }
}
