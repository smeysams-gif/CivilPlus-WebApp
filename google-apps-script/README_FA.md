# CivilPlus Customer Project Portal

This branch adds a Telegram Mini App customer portal and a Google Apps Script backend using Google Sheets and Google Drive. It does not require the owner's Windows PC to stay on. The backend runs on Google's infrastructure after deployment.

## Included

- Telegram Web App `initData` HMAC verification (server-side; never trust client-supplied Telegram IDs)
- Customer registration tied to Telegram account
- Design project requests and file uploads to a private Google Drive folder
- Customer project status, progress, dates, balance and drawing-control approval
- Payment receipt submissions and administrator approval/rejection
- Installment creation and automated reminders up to three days before due date
- Customer-to-admin and admin-to-customer Telegram messages
- Product progress management
- Google Sheets database with Users, Orders, Files, Payments, Installments, Messages, Products and Audit tabs

## Important deployment notes

This is a review branch. It has not been merged into `main`, deployed, or connected to the live bot. The existing bot token has not been changed.

### 1. Create the Apps Script project

1. Open https://script.google.com/ while signed into the Google account that owns the CivilPlus Drive folder.
2. Create a new standalone Apps Script project named `CivilPlus Project Portal`.
3. Replace the default `Code.gs` content with `google-apps-script/Code.gs` from this branch.
4. Add an HTML file named exactly `Index` (Apps Script editor: **+** → **HTML**) and paste `google-apps-script/Index.html`.
5. Open Project Settings and enable **Show "appsscript.json" manifest file in editor**. Replace the manifest with `google-apps-script/appsscript.json`.

### 2. Set private Script Properties

In Apps Script: **Project Settings → Script Properties**, add:

- `BOT_TOKEN`: the existing Telegram bot token (keep private; do not paste it into GitHub or chat)
- `ADMIN_TELEGRAM_IDS`: the administrator's numeric Telegram ID (one or more IDs separated by commas)
- `WEB_APP_URL`: leave empty until deployment; then set it to the deployed Web App URL
- `OWNER_EMAIL`: set automatically the first time `setupCivilPlus` runs; do not edit it manually.

Do not add the bot token to `Index.html`, GitHub, a public sheet, or a browser-side JavaScript file.

If Google displays **Google hasn't verified this app** while you authorize your own Apps Script project, this is the OAuth consent warning for an unverified project. Proceed only when the signed-in account is the account that owns the script and you have reviewed the code and requested permissions. This warning is separate from Telegram authentication; customers should open the deployed portal from the Telegram bot and should not be asked to authorize the owner's Google Drive.

### 3. Initialize storage

In the Apps Script editor, select and run `setupCivilPlus`. Approve the Google Sheets and Drive permissions. It creates a private spreadsheet and private upload folder in the executing Google account's Drive, and installs a daily reminder trigger.

The function returns the spreadsheet and upload-folder URLs. Keep them private.

### 4. Deploy the Web App

Deploy → New deployment → Web app:

- Execute as: **Me**
- Who has access: **Anyone**

Copy the deployed URL and set it as Script Property `WEB_APP_URL`. Run `configureTelegramMenu` once to add a **پنل CivilPlus** Web App menu button to the existing bot. This does not rotate or replace the bot token.

### 5. Verify

- Run `testTelegramConnection` in Apps Script.
- Open the bot in Telegram and use its new **پنل CivilPlus** menu button.
- Test registration, a sample order and an upload using non-sensitive test data.
- Verify that the customer cannot read another customer's records and that an administrator can review a payment and update project progress.

## Operational and security limits

- Apps Script is a managed cloud runtime, not a dedicated server. It has quotas and execution limits.
- This version limits each upload to 8 MB, at most 5 files per request and 20 MB total.
- Uploaded project files remain private in the Drive account; only administrators with Drive access can view them.
- Telegram authentication is verified on every API operation. The Web App must be opened from Telegram; opening the URL in an ordinary browser does not authenticate a customer.
- Owner-only maintenance functions (`setupCivilPlus`, `configureTelegramMenu`, `testTelegramConnection`, and manual `sendPaymentReminders`) verify that they are being run by the project owner from the Apps Script editor. The scheduled reminder trigger calls a private handler, not a public Web App function.
- Before production use, configure a custom domain if desired, restrict admin IDs carefully, test the reminder timezone and Drive permissions, and review Apps Script quotas.
- This implementation is an initial functional foundation. It does not include online payment-gateway integration, automatic reconciliation of bank transfers, or a legal/tax accounting ledger.
- Do not use real customer files or financial data until deployment and access-control tests are complete.

## Files

- `google-apps-script/Code.gs` — backend, authentication, database, Drive upload, Telegram messaging and reminders
- `google-apps-script/Index.html` — responsive Persian RTL Telegram Mini App
- `google-apps-script/appsscript.json` — Apps Script manifest
