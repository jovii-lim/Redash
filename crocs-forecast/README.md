# Maersk Crocs Monthly Forecast

`Code.gs` is a Google Apps Script. Every night at about 12:30am Singapore time it loads new "Maersk Crocs forecast"
emails into the Google Sheet, fills in yesterday's orders from Redash (read-only) and refreshes the Summary tab.

## One-time setup

1. Open https://script.new, name the project, and replace everything in `Code.gs` with this file's contents.
2. Project Settings (gear icon): set the time zone to Singapore, then under Script Properties add
   `REDASH_API_KEY` with your Redash API key (Redash > your profile).
3. Back in the editor, choose `setup` in the function list, click Run and approve the access request.

Keep the script as its own project instead of attaching it to the sheet: anyone who can edit the sheet
could otherwise open the script and see the key.

## Definitions

- Shipper: MAERSK CROCS (global shipper ID 11523390). Days are Singapore dates.
- Actual Order Created: every order created that day, including ones cancelled later.
- Delivery Completed: orders created in that month whose status is now Completed or Returned to Sender.
