# Crocs MBR – monthly automation

**What happens at 9:00am SGT on the 3rd working day of each month** (Mon–Fri, excluding Singapore public holidays):
1. Pulls last month's Crocs (SG, shipper 11523390) parcels from Metabase.
2. Creates `1. Crocs / YYYY / YYYY_MM / Crocs_MBR_Summary_Mon_YYYY` (the December run → `2026_11`, November data) with:
   - `Data` tab – one row per parcel (same 32 columns as the manual file, incl. SLA / Month / Category formulas)
   - `MM-YYYY` tab (e.g. `11-2026`) – Parcel Exceptions, Lost, Damaged, RTS and Monthly Summary tables
   - an `.xlsx` copy in the same folder
3. Adds/refreshes that month's row in **Crocs Monthly Performance Tracker** (in `1. Crocs`).
4. Creates a **Gmail draft** with the `.xlsx` attached and your Gmail signature:
   - To: muhammad.bin.mazlan@lns.maersk.com
   - Cc: sg-commercial-accmgmt@ninjavan.co, wencheinsam@lns.maersk.com, brandon.chew@lns.maersk.com
   - Subject: `Maersk Crocs - Raw Data (November 2026)`
   - Body: "Hi A'rash, / Please find November data as attached. / Thank you." + your signature
5. Posts a **Google Chat alert** with the `.xlsx` file, a short summary and an **Approve & send** button.
   Clicking it opens a confirmation page; the email goes out only when you press **Approve & send** there.
   Nothing is sent if you don't approve (the draft stays in Gmail).

## Setup (one time, ~10 minutes)
1. https://script.google.com → **New project** → name it "Crocs MBR".
2. Paste `Code.gs` into the editor (replace everything).
3. ⚙️ Project Settings → tick **Show "appsscript.json"** → paste `appsscript.json`.
4. `CONFIG.METABASE_URL` is already set to https://metabase.ninjavan.co.
5. Google Chat: make a space for the alerts (it can be just you) → space name ▸ **Apps & integrations** → **Webhooks** → add one, copy its URL.
   (Webhooks can't post into a 1:1 DM, so a space is needed.)
6. ⚙️ Project Settings → **Script properties** → add
   - `METABASE_API_KEY` = your Metabase API key
   - `CHAT_WEBHOOK_URL` = the webhook URL from step 5
7. **Deploy → New deployment → Web app**, Execute as **Me**, Who has access **Only myself** → Deploy.
   (This is the approval page. "Only myself" means nobody else can approve.)
8. Run `runForMonth` (builds Nov-2026, drafts the email, posts the Chat alert). Approve the permissions the first time.
   Check the file, the Gmail draft and the Chat card. Only click Approve if you want November sent now.
9. Run `setupMonthlyTrigger`. The log lists the next 12 run dates so you can check them.

## Handy functions
| Function | Use |
|---|---|
| `runForMonth('2026-11')` | Build any month's file + tracker row + draft + Chat alert |
| `backfillTracker('2026-04')` | Refresh tracker rows only (no files, no emails) |
| `previewSchedule()` | Show the next 12 run dates |
| `setupMonthlyTrigger()` | (Re)create the schedule |

## How the schedule works
A daily check runs around 7am. On the 3rd working day it books a one-off run for exactly 9:00am.
Public holidays come from Google's Singapore holiday calendar; add company-only days off to `CONFIG.EXTRA_HOLIDAYS`.

## Rules used (match the Nov-2026 manual file)
- Month = pickup date (inbound date if no pickup scan).
- SLA "Met" = completed and first valid delivery attempt ≤ 1 working day (Mon–Sat) after pickup.
- Damage rate = total damaged ÷ completed; Lost rate = declared lost ÷ completed.
