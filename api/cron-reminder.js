// Daily reminder, called by Vercel Cron (see vercel.json).
import { runReminder } from "../lib/reminder.js";

export default async function handler(req, res) {
  const secret = process.env.CRON_SECRET;
  if (secret && req.headers.authorization !== `Bearer ${secret}`) return res.status(401).json({ error: "Unauthorized" });
  try {
    const out = await runReminder();
    console.log("ETD reminder", JSON.stringify(out));
    return res.status(200).json(out);
  } catch (e) {
    console.error("ETD reminder failed:", e.message);
    return res.status(500).json({ error: e.message });
  }
}
