# PO Tracking Desk

Purchase-order tracking for requisitions: what each requisition needs, which POs were raised for it, what has been received, and which POs are due or late. Runs on **Vercel**, keeps its data in **Supabase** (the PoTracker project), sends mail with **Resend**.

## How data comes in

| Data | How | Where it goes |
| --- | --- | --- |
| Requisitions (RM mapper workbook) | Uploaded **once** on the Upload page; each sheet becomes one requisition. Re-uploading a sheet updates it and keeps its mappings. | `pd_req_sheet`, `pd_req_line` |
| PO register (ERP *Purchase_Order_Report_New*) | **Daily email** → Gmail script → app. New PO lines show up as "new" on **Map POs**. Can also be uploaded by hand. | `pd_po_line` |
| PO mapper sheet | Optional, once at the start: loads its PO lines and the mappings it already has (column *Requisition Sheet*). | `pd_po_line`, `pd_po_map` |
| GRN register (*Goods_Receive_Details*) | **Daily email** → Gmail script → app. | shared `grn` table |
| Mappings | People on **Map POs**: each PO line is split over requisition lines. | `pd_po_map` |

The Upload page recognises the file type from its columns.

## Pages

- **Overview / PO register** — open orders, pending value, delays, every PO with its lines.
- **Requisitions** — per sheet: lines fully ordered, partly ordered, not ordered, received. Open a sheet to see each line's required / ordered / received / to-order qty and its POs; download as Excel.
- **Map POs** — PO lines whose item is on a requisition but not mapped yet (newest first). Pick one, enter how much goes to each requisition line (or *Auto-fill*), save. *Auto-map single matches* maps every line whose item is on exactly one open requisition line. A different item can be picked as a substitute.
- **ETD reminders** — POs with ETD in the next 3/7/14/30 days and overdue ones; *Send email now*.
- **My PO tracker** — POs you follow.
- **Upload** — drop any of the files above; shows recent imports, including the ones from email.

## How the numbers are worked out

- **Received qty** = the larger of the PO register's received qty and the GRN total for the same PO NO. + item code (BARCODE). Extra GRN qty fills that item's lines in order, up to each line's ordered qty.
- A requisition line's **received** = the received qty of its PO lines, shared over each PO line's mappings in the order they were made.
- **Overdue** = open PO line whose Delivery Date (ETD) has passed.

## Setup

1. **Database** — the tables (`pd_*`) and functions are already created in the Supabase project *PoTracker*.
2. **Vercel** — import this repository at vercel.com/new. Environment variables:

| Name | Value |
| --- | --- |
| `SUPABASE_URL` | `https://zpuhlgjuoqrxcakeyhbg.supabase.co` |
| `SUPABASE_SERVICE_ROLE_KEY` | Supabase → Project Settings → API keys → `service_role` (secret) |
| `PORTAL_KEY` | *Optional.* Leave it out for open access (no password). If set, the app shows a sign-in screen and the Gmail script needs the same value |
| `RESEND_API_KEY` | From resend.com |
| `MAIL_FROM` | e.g. `PO Desk <po@yourdomain.com>` on a domain verified in Resend |
| `MAIL_TO` | Who gets the daily reminder, comma-separated |
| `MAIL_CC`, `RECIPIENTS_BY_DEPT`, `REMIND_DAYS`, `APP_URL` | Optional. `RECIPIENTS_BY_DEPT` is JSON like `{"Label":"a@x.com"}`; `APP_URL` puts a "Map them" link in the email |
| `CRON_SECRET` | Recommended; Vercel sends it with the daily cron call |

3. **Gmail** — set up `gmail/podesk-mail-import.gs` as a Google Apps Script in the mailbox that receives the ERP emails (steps are at the top of the file).

The daily reminder runs at 10:00 IST (`vercel.json`) and also lists how many PO lines still need mapping.

## Code

- `index.html` — the whole front end (no build step).
- `api/` — `import` (Excel files from the portal or Gmail), `state` (data for the portal), `map`, `req-sheet`, `send-reminder`, `cron-reminder`.
- `lib/` — `parse.js` (Excel readers), `importer.js`, `db.js` (Supabase), `reminder.js` (email).
- Excel files are git-ignored: this repository is public, so never commit PO data.
