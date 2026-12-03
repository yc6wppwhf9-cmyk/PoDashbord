# PO Tracking Desk (prototype)

A single-page purchase-order dashboard built around the ERP **Purchase_Order_Report_New** Excel export. Open `index.html` in a browser; there is no build step.

## Tabs

| Tab | What it does |
| --- | --- |
| **Overview** | KPIs: total POs, PO value, open POs, pending value, overdue POs, received % (by value), cancelled value, POs whose validity is ending. Also: status by count and value, pending value by delay, top suppliers and departments by pending value, overdue and due-in-7-days lists, **department-wise** table (POs, lines, order qty per UOM, net amount, received, pending, overdue), **orders placed by** table, and a site summary. |
| **PO register** | Every PO with search, status filter (New / Partial / Received-cancelled / Overdue) and sorting. Click a row to see its item lines. |
| **Requisitions** | POs grouped by requisition (the PO Remarks text) with one column per month (PO date or delivery date). Switch between net amount, pending value, received value, number of POs or lines. Click a requisition to see its POs. |
| **ETD reminders** | Upload the **PO mapper** sheet (the one with the `ETD (Delivery Date)` column). Shows POs whose ETD falls in the next 3 / 7 / 14 / 30 days and POs already past ETD with quantity pending, by department. Download CSV, copy as text, or **Send email now**. |
| **My PO tracker** | Type full PO numbers or just the serial (`1312`, `HSB 497`). Each card shows status, delivery and validity alerts, received / cancelled / pending value, item lines, and change history across uploads. |
| **Upload Excel** | Drop the export as it comes from the ERP. Title rows and the totals row are skipped. Each upload replaces the register (the export is a full snapshot). |

Filters for **site, department, supplier and ordered by** (the "Created By" column) apply to Overview and PO register.

## How the numbers are worked out

- A PO is **open** when its status is New or Partial Received and some quantity is still pending.
- **Pending / received / cancelled value** = line Net Amount × (that qty ÷ Order Qty).
- **Overdue** = open PO whose earliest pending line's Delivery Date is before the report's Print Date.
- Order qty is summed per UOM, since PCS, MTR, KG etc. can't be added together.

## Received qty from the GRN register

Upload the **Goods_Receive_Details** (GRN register) export on the ETD reminders page or the Upload page; the file type is detected from its columns.

- Matched on **PO NO.** + **BARCODE** (GRN) = **PO Number** + **Item Code** (PO mapper). GRN **QTY** is summed per PO + item.
- **Received Qty = the larger of the sheet's received qty and the GRN total**, so a GRN can only lower the pending qty. When a PO has the same item on several lines, the extra GRN qty fills them in order up to each line's Net PO Qty.
- Pending Qty = Net PO Qty − Received Qty. The reminder lists and the daily email use these updated numbers.
- **Download PO sheet with GRN** gives the mapper sheet with `Received Qty (sheet)`, `GRN Qty`, `Received Qty`, `Pending Qty`, `Last GRN Date` and `GRN Nos`.
- The panel also counts lines received in the sheet with no GRN row (often a stock point the GRN export doesn't cover) and POs where GRN qty is above the ordered qty.

## Daily ETD reminder email (Vercel + Resend)

The site runs on Vercel. `api/` holds three serverless functions:

| Route | What it does |
| --- | --- |
| `POST /api/po-file` | Stores the uploaded PO mapper or GRN register Excel in a **private** Vercel Blob store (called by the portal on upload). `GET ?kind=mapper\|grn` returns it, so every teammate sees the latest files. |
| `POST /api/send-reminder` | The **Send email now** button. |
| `GET /api/cron-reminder` | Run by Vercel Cron every day at 02:17 UTC (07:47 IST), see `vercel.json`. Mails POs whose ETD is in the next 7 days plus overdue ones, with the full line list attached as CSV. |

Environment variables (Vercel → Project → Settings → Environment Variables):

| Name | Value |
| --- | --- |
| `RESEND_API_KEY` | API key from resend.com |
| `MAIL_FROM` | e.g. `PO Desk <po@yourdomain.com>` — domain verified in Resend. For a first test, `onboarding@resend.dev` works but only mails your own Resend account address. |
| `MAIL_TO` | Who gets the full reminder, comma-separated |
| `MAIL_CC` | Optional |
| `RECIPIENTS_BY_DEPT` | Optional JSON, each department also gets its own mail: `{"Label":"a@x.com","Runner":"b@x.com,c@x.com"}` |
| `REMIND_DAYS` | Optional, default `7` |
| `PORTAL_KEY` | Recommended. A password the portal asks for once before uploading or sending; without it anyone with the link can trigger mails. |
| `CRON_SECRET` | Recommended. Vercel sends it with cron calls so nobody else can trigger the daily run. |
| `BLOB_READ_WRITE_TOKEN` | Added automatically when you connect a Blob store to the project (Storage → Create → Blob). |

## Prototype notes

- The PO register stays in the browser (localStorage). Only the PO mapper sheet is sent to the server (private Blob), for the reminder email.
- Excel files are git-ignored: this repository is public, so never commit PO data.
- There is no built-in data: the dashboard is empty until you upload the export.

## Next steps for production

1. Database + API so everyone sees the same register and each user keeps their own tracker list.
2. Scheduled import of the ERP export (or a direct ERP connection) instead of manual uploads.
3. Alerts when a tracked PO goes overdue or its validity is about to end (ETD reminder email is done; see above).
