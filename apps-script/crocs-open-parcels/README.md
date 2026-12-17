# Crocs Open Parcel Report – Apps Script

Every Singapore working day (Monday to Friday, skipping Singapore public holidays), at about 8am (so the email is out before 9am), this script:

1. Pulls Crocs' open parcels from Redash (query 3182, shipper ID 11523390). Crocs is Singapore only.
2. Builds "Crocs Open Parcels <d Mon yyyy>" (Summary + Open Parcels tabs) and saves it as a Google Sheet in the Drive folder.
3. Sends the email "Crocs Open Parcel Update as at <d Mon yyyy>" to the Maersk Crocs team with the usual CCs and an Excel copy attached. The email has Summary, Lost and damaged, and Returns sections. To get a draft to check first instead, set `SEND_EMAIL_DIRECTLY: false` at the top of `Code.gs`.
4. Tells you it's done: a Google Chat message, or an email to you if no Chat link is set. If anything fails, it tells you the error instead.

SLA is 1 calendar day from pickup (the "3 Days" delivery type in the raw data is an error and is ignored).

## One-time setup (about 10 minutes)

Use a **separate** Apps Script project from LEGO, so each has its own schedule.

1. Go to https://script.google.com, click **New project**, name it "Crocs Open Parcel Report".
2. Replace the contents of `Code.gs` with this folder's `Code.gs`.
3. Project Settings (gear icon): tick **Show "appsscript.json" manifest file**, then paste this folder's `appsscript.json` into it. Check the time zone shows Asia/Singapore.
4. Project Settings > **Script Properties** > add:
   - `REDASH_API_KEY`: the same Redash key you used for LEGO.
   - `GCHAT_WEBHOOK_URL` (optional): the same Chat link as LEGO, or leave it out to get the alert by email.
5. Choose `testSendToMe` and click **Run**. Approve the permissions. It does the whole run but emails only you, with "[TEST]" in the subject. The sheet is saved in the folder like a real run. Check the email, the attachment and the log at the bottom.
6. Choose `setupDailyTrigger` and click **Run**. Done: it now runs by itself every working day.

## Good to know

- The email does not include the "Backlog progress" paragraph (revised clearing dates); that needs a person's judgement. If you want it, switch to drafts (`SEND_EMAIL_DIRECTLY: false`) and add it before sending.
- Recipients: Maersk changes them from time to time. Update `EMAIL_TO` / `EMAIL_CC` at the top of `Code.gs`.
- To run outside the schedule (e.g. an afternoon update), run `runReport`. This one **does** email Maersk.

## If something goes wrong

| Message says | What to do |
| --- | --- |
| `REDASH_API_KEY is not set` | Add the script property (step 4). |
| `Redash ... returned 401/403` | The API key is wrong, or your Redash account can't run query 3182. |
| `Redash ... returned 404`, or a timeout reaching Redash | Google's servers may not be able to reach redash-sg.ninjavan.co. Ask the data team to allow it, or run the report manually. |
| Nothing arrives on a working day | Check Triggers (clock icon) > Executions for errors. |
