/**
 * PO Tracking Desk – Gmail import (Google Apps Script)
 *
 * Every hour, finds the daily PO register and GRN register emails in this Gmail account,
 * sends each Excel attachment to the app, and labels the email so it is sent only once.
 * The app works out from the file's columns whether it is a PO register or a GRN register,
 * and ignores an email it has already imported.
 *
 * Setup (once, about 5 minutes):
 *  1. Go to script.google.com → New project, paste this file in.
 *  2. Project Settings → Script properties → add:
 *       APP_URL     https://your-app.vercel.app        (your Vercel address, no slash at the end)
 *       PORTAL_KEY  the same password as PORTAL_KEY in Vercel
 *       SEARCH      the Gmail search for the two emails, e.g.
 *                   from:erp@yourcompany.com has:attachment (subject:"Purchase Order" OR subject:"Goods Receive")
 *  3. Run "importNow" once and allow the permissions it asks for.
 *  4. Run "installHourlyTrigger" once. Done — it now runs every hour.
 */

const LABEL = "PO Desk/imported";

function importNow() {
  const props = PropertiesService.getScriptProperties();
  const appUrl = (props.getProperty("APP_URL") || "").replace(/\/$/, "");
  const key = props.getProperty("PORTAL_KEY") || "";
  const search = props.getProperty("SEARCH");
  if (!appUrl || !search) throw new Error("Set APP_URL and SEARCH in Project Settings → Script properties.");

  const label = GmailApp.getUserLabelByName(LABEL) || GmailApp.createLabel(LABEL);
  const threads = GmailApp.search(`${search} newer_than:7d -label:"${LABEL}"`, 0, 30);

  threads.forEach((thread) => {
    let allOk = true;
    thread.getMessages().forEach((msg) => {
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
        const code = res.getResponseCode();
        console.log(`${att.getName()} → ${code} ${res.getContentText().slice(0, 300)}`);
        if (code !== 200) allOk = false;
      });
    });
    if (allOk) thread.addLabel(label); // failed ones are tried again next hour
  });
}

function installHourlyTrigger() {
  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === "importNow").forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("importNow").timeBased().everyHours(1).create();
}
