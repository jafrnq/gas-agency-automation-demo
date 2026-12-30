# Agency Automation Demo

A standalone portfolio demo for a Google Sheets lead intake, webhook delivery, and daily digest. The sample leads use reserved example addresses.

## One-minute setup

1. Open a blank Google Sheet, then choose **Extensions → Apps Script**. Paste [Code.gs](Code.gs) into the editor. In **Project Settings**, enable **Show "appsscript.json" manifest file in editor**, then replace it with [appsscript.json](appsscript.json) and save.
2. Reload the sheet and choose **Agency Ops → Setup Demo Sheets**. Authorize the script when prompted. Setup adds three sample intake rows and leaves existing demo data in place.
3. Set `WEBHOOK_URL` in **Config** to an HTTPS test endpoint you control. Choose **Agency Ops → Process New Leads**. Inspect **Intake**, **Processed**, and **Webhook_Log** for the validation, duplicate, and delivery results.
4. Choose **Agency Ops → Send Daily Summary**. With `DRY_RUN` enabled, open the latest execution in **Apps Script → Executions** to read the preview. To send an email, set `SUMMARY_EMAIL` to your address, set `DRY_RUN` to `FALSE`, and run the menu action again.

## How it works

- **Intake** accepts name, email, and source in columns A–C. The script stamps a lead ID and first-seen time on its first scan. Correct invalid inputs or delivery settings, then rerun to retry. The demo is intended for small batches.
- **Processed** records successful deliveries. A document lock serializes runs. A normalized email and a stable, spreadsheet-specific key identify a lead. A document property caches an acknowledged delivery while the script commits the sheet updates. The webhook receives the key in its header and JSON payload. The receiving endpoint should honor the key to prevent duplicate side effects if it accepts a request before the script can record success.
- **Webhook_Log** records outcomes with HTTP status, request attempts, and an error when applicable. HTTP 429 and 5xx responses get up to three attempts, with waits of 500 ms and 1,000 ms. A missing URL produces an actionable log entry with zero attempts. Dry run controls email delivery. Processing still posts to the configured webhook.
- **Daily summary** uses the spreadsheet time zone. New counts include intake rows first seen by the processor that day, including invalid rows and duplicates. Processed counts come from the success ledger. Duplicates and failures count logged outcomes. A failed row can count again if another run fails. GmailApp requires the [Gmail scope](https://developers.google.com/apps-script/reference/gmail/gmail-app#sendEmail(String,String,String,Object)).

Run the offline self-test from the workspace root with Node.js.

```sh
node portfolio/gas-agency-automation-demo/test_logic.mjs
```
