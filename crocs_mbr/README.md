# Crocs MBR – monthly automation

**What it does (1st of every month, ~8am SGT):**
1. Pulls last month's Crocs (SG, shipper 11523390) parcels from Metabase.
2. Creates `1. Crocs / YYYY / YYYY_MM / Crocs_MBR_Summary_Mon_YYYY` (Dec 1st run → `2026_11`, November data) with:
   - `Data` tab – one row per parcel (same 32 columns as the manual file, incl. SLA / Month / Category formulas)
   - `MM-YYYY` tab (e.g. `11-2026`) – Parcel Exceptions, Lost, Damaged, RTS and Monthly Summary tables
   - an `.xlsx` copy in the same folder
3. Adds/refreshes that month's row in **Crocs Monthly Performance Tracker** (in `1. Crocs`).

## Setup (one time, ~5 minutes)
1. Go to https://script.google.com → **New project** → name it "Crocs MBR".
2. Paste `Code.gs` into the editor (replace everything).
3. ⚙️ Project Settings → tick **Show "appsscript.json"** → paste `appsscript.json`.
4. ⚙️ Project Settings → **Script properties** → add
   - `METABASE_API_KEY` = your Metabase API key (Metabase → Admin → Settings → Authentication → API keys)
5. In `Code.gs`, set `CONFIG.METABASE_URL` to your Metabase address.
6. Choose `runForMonth` → **Run** (builds Nov-2026; approve permissions the first time). Check the output.
7. Choose `setupMonthlyTrigger` → **Run**. Done – it now runs on the 1st of each month.

## Handy functions
| Function | Use |
|---|---|
| `runForMonth('2026-11')` | Re-build any month's file + tracker row |
| `backfillTracker('2026-04')` | Refresh tracker rows only (no files) from Apr-2026 to last month |
| `setupMonthlyTrigger()` | (Re)create the monthly schedule |

## Rules used (match the Nov-2026 manual file)
- Month = pickup date (inbound date if no pickup scan).
- SLA "Met" = completed and first valid delivery attempt ≤ 1 working day (Mon–Sat) after pickup.
- Damage rate = total damaged ÷ completed; Lost rate = declared lost ÷ completed.
