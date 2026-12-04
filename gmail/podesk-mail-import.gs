/**
 * PO Tracking Desk – Gmail import (Google Apps Script)
 *
 * Every hour, finds the "GRN Repot" and "Purchase Order(PO)" emails from Ginesys Reports
 * in this Gmail account and sends each Excel attachment to the app. The app works out from
 * the file's columns whether it is a PO register or a GRN register, and skips any attachment
 * it has already imported. Other Ginesys mails (Stock Report etc.) are ignored.
 *
 * Setup (once):
 *  1. script.google.com → New project → paste this whole file.
 *  2. Type your portal password between the quotes on the PORTAL_KEY line below. Save.
 *  3. Pick "importNow" in the toolbar → Run → allow the permissions.
 *  4. Pick "installHourlyTrigger" → Run. Done — it now runs every hour.
 */

const PORTAL_KEY = "";                                   // same as PORTAL_KEY in Vercel
const APP_URL = "https://potracker-delta.vercel.app";
const SEARCH = 'from:"Ginesys Reports" has:attachment (subject:"GRN" OR subject:"Purchase Order")';
const DAYS = 3;                                          // look at mails from the last 3 days
const LABEL = "PO Desk/imported";

function importNow() {
  const props = PropertiesService.getScriptProperties();
  const key = PORTAL_KEY || props.getProperty("PORTAL_KEY") || "";
  const appUrl = (props.getProperty("APP_URL") || APP_URL).replace(/\/$/, "");
  const search = props.getProperty("SEARCH") || SEARCH;
  if (!key) throw new Error("Type your portal password on the PORTAL_KEY line at the top, then Save.");

  const label = GmailApp.getUserLabelByName(LABEL) || GmailApp.createLabel(LABEL);
  const since = Date.now() - DAYS * 864e5;
  // Daily mails from Ginesys stack up in one conversation, so every recent message is checked;
  // the app skips attachments it already has (by message id), so nothing is imported twice.
  const threads = GmailApp.search(`${search} newer_than:${DAYS}d`, 0, 20);
  const msgs = [];
  threads.forEach((t) => t.getMessages().forEach((m) => { if (m.getDate().getTime() >= since) msgs.push(m); }));
  msgs.sort((a, b) => a.getDate() - b.getDate()); // oldest first, so the latest file wins

  let sent = 0, skipped = 0, failed = 0;
  msgs.forEach((msg) => {
    msg.getAttachments({ includeInlineImages: false }).forEach((att, i) => {
      if (!/\.xlsx?$/i.test(att.getName())) return;
      const res = UrlFetchApp.fetch(`${appUrl}/api/import`, {
        method: "post",
        contentType: "application/octet-stream",
        payload: att.copyBlob().getBytes(),
        headers: {
          "x-portal-key": key,
          "x-message-id": encodeURIComponent(`${msg.getId()}#${i}`),
          "x-file-name": encodeURIComponent(att.getName()),
          "x-sender": encodeURIComponent(msg.getFrom()),
          "x-subject": encodeURIComponent(msg.getSubject()),
        },
        muteHttpExceptions: true,
      });
      const code = res.getResponseCode(), body = res.getContentText();
      if (code !== 200) failed++; else if (/"duplicate":true/.test(body)) skipped++; else sent++;
      console.log(`${msg.getSubject()} · ${att.getName()} → ${code} ${body.slice(0, 200)}`);
    });
  });
  threads.forEach((t) => t.addLabel(label));
  console.log(`Done: ${sent} imported, ${skipped} already imported, ${failed} failed.`);
}

function installHourlyTrigger() {
  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === "importNow").forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("importNow").timeBased().everyHours(1).create();
  console.log("Hourly import is on.");
}
