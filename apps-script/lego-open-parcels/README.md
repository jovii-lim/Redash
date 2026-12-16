# LEGO Open Parcel Report – Apps Script

Every Singapore working day (Monday to Friday, skipping Singapore public holidays), at about 8am (so the email is out before 9am), this script:

1. Pulls LEGO's open parcels from Redash (SG parcels from query 3182, Malaysia parcels with a read-only SQL).
2. Builds "LEGO Open Parcels <d Mon yyyy>" (Summary + Open Parcels tabs, same layout as the manual file) and saves it as a Google Sheet in the LEGO report Drive folder (no date sub-folders).
3. Sends the email "LEGO Open Parcel Update as at <d Mon yyyy>" to Jenny with the usual CCs and an Excel copy attached (the Excel copy is not saved in Drive). To get a draft to check first instead, set `SEND_EMAIL_DIRECTLY: false` at the top of `Code.gs`.
4. Tells you it's done: a Google Chat message, or an email to you if no Chat link is set. If anything fails, it tells you the error instead.

## One-time setup (about 10 minutes)

1. Go to https://script.google.com, click **New project**, name it "LEGO Open Parcel Report".
2. Replace the contents of `Code.gs` with this folder's `Code.gs`.
3. Project Settings (gear icon): tick **Show "appsscript.json" manifest file**, then paste this folder's `appsscript.json` into it. Check the time zone shows Asia/Singapore.
4. Project Settings > **Script Properties** > add:
   - `REDASH_API_KEY`: your personal key from Redash (click your name, top right > Edit Profile > API Key).
   - `GCHAT_WEBHOOK_URL` (optional – without it, the "done" alert comes to your own email instead): in Google Chat, open the space you want the alert in (a space with only you is fine) > space name > Apps & integrations > Webhooks > Add webhook > copy the URL.
5. In the editor, choose `testChatAlert` and click **Run**. Approve the permissions. You should get a Chat message (or an email, if you skipped the Chat link).
6. Before the first test, set `SEND_EMAIL_DIRECTLY: false` so the test makes a draft, not a real email to Maersk. Choose `runReport` and click **Run**. Check the folder, the sheet and the Gmail draft. Then set it back to `true`.
7. Choose `setupDailyTrigger` and click **Run**. (If you set it up before, run it again so the new 8am time takes effect.) Done: it now runs by itself every working day.

## Things to check each day

- The draft covers the numbers. Add any personal notes (e.g. "X was delivered yesterday", revised addresses) before sending.
- **Malaysia parcels:** Redash only has the Singapore system. Malaysia parcels show as "In transit to Malaysia" until Malaysia marks them delivered and the status syncs back. Before sending, check past-SLA Malaysia parcels in the Operator MY order search, as the work instructions say.
- Recipients: Maersk changes them from time to time. Update `EMAIL_TO` / `EMAIL_CC` at the top of `Code.gs`.

## Changing settings

Everything is at the top of `Code.gs` in `CONFIG`: run hour, folder, recipients, SLA days, hub names, and `EXTRA_NON_WORKING_DAYS` for any extra day off. To run outside the schedule (e.g. an afternoon update), run `runReport`.

## If something goes wrong

| Chat message says | What to do |
| --- | --- |
| `REDASH_API_KEY is not set` | Add the script property (step 4). |
| `Redash ... returned 401/403` | The API key is wrong, or your Redash account can't run query 3182 / ad-hoc SQL on Core (SG). |
| `Redash ... returned 404`, or a timeout reaching Redash | Google's servers may not be able to reach redash-sg.ninjavan.co (e.g. it only opens on the office network/VPN). Ask the data team to allow it, or run the report manually. |
| Nothing arrives on a working day | Check Triggers (clock icon) > Executions for errors. |
