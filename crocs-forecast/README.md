# Maersk Crocs Monthly Forecast

`Code.gs` is a Google Apps Script. Every night at about 12:30am Singapore time it fills in
yesterday's orders from Redash (read-only) and refreshes the Summary tab. In the last two weeks of each month it also
loads new "Maersk Crocs forecast" emails. To load a late email straight away, run `runNow`.
When a forecast is filled in, it replies to all on that email ("Hi <name>, Noted with thanks." plus your Gmail signature),
unless you already replied. Set `REPLY_TO_FORECAST` to `false` to stop the replies.
To limit the orders to the last two weeks too, set `ORDERS_EVERY_NIGHT` to `false`.

## One-time setup

1. Open https://script.new, name the project, and replace everything in `Code.gs` with this file's contents.
2. Project Settings (gear icon): set the time zone to Singapore, then under Script Properties add
   `REDASH_API_KEY` with your Redash API key (Redash > your profile), and
   `GCHAT_WEBHOOK_URL` with the webhook link of the Google Chat space to post in when a forecast is filled in.
   Without the webhook, that message comes by email.
3. In the editor, click + next to Services, choose Gmail API and click Add (needed for the reply and your signature).
4. Choose `setup` in the function list, click Run and approve the access request.

Keep the script as its own project instead of attaching it to the sheet: anyone who can edit the sheet
could otherwise open the script and see the key.

## Definitions

- Shipper: MAERSK CROCS (global shipper ID 11523390). Days are Singapore dates.
- Actual Order Created: every order created that day, including ones cancelled later.
- Delivery Completed: orders created in that month whose status is now Completed or Returned to Sender.
