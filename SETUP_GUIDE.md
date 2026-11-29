# Expenso setup and recovery

## Deploy a tracker

1. Upload the XLSX to Drive and save it as a native Google Sheet. For a fresh tracker, use the wizard’s `Expenso_New_Tracker.xlsx`. For testing, use a separate spreadsheet copy so its vault and reminder ownership have a distinct spreadsheet ID.
2. Open **Extensions → Apps Script** in that sheet. Paste `scripts/ExpensoSync.gs` into the editor and save. Reload the sheet and run **Expenso → Setup All Automated Triggers & Reminders**. Approve the requested access and confirm the Drive vault name in the setup summary.
3. Deploy as a web app with **Execute as → Me** and **Who has access → Only myself** for personal use. Sign in on your phone with the deployment account, open the URL, and add it to your home screen.
4. In the test spreadsheet, log a card purchase and confirm it appears in `Credit Card Transactions` and once in monthly spending. Use **Record paid card bill**, choose the card, payment date and bank, and confirm the fetched balance. Leave **Pay remaining balance** checked for a full payment. Uncheck it to enter a smaller payment. Verify the payment in `Card_Bill_Payments` and confirm the card balance falls while monthly spending stays the same.
5. Run **Sync Transactions to Drive Vault Now**. Inspect the test vault and check the purchase’s **Paid Via Bank** column in `Credit Card Transactions`. Confirm the upcoming due-date reminder for that paid cycle has been removed from Calendar. Use the test spreadsheet and test vault when exercising restore.

For a script-only update, use **Deploy → Manage deployments → Edit → New version** to keep your URL. Run **Setup All Automated Triggers & Reminders** again on the existing spreadsheet to install queued background sync, update formulas, and hide ledger metadata. Setup renames the existing `Card_Transactions` report to `Credit Card Transactions` and keeps your live expense and payment history in place. To adopt the latest workbook layout and formulas, convert and validate the updated XLSX in a separate Google Sheets copy first.

## Phone shortcut icon

For the deployed app’s browser icon, host `assets/expenso_app_icon.png` at a direct HTTPS URL that opens the PNG without signing in. In **Apps Script → Project settings → Script properties**, set `EXPENSO_ICON_URL` to that URL, then redeploy and recreate the home-screen shortcut so the phone can pick up the new icon. Apps Script serves the browser icon through its outer page. [Google Apps Script favicon documentation](https://developers.google.com/apps-script/reference/html/html-output#setFaviconUrl(String))

On an iPhone, if the browser’s home-screen shortcut still uses a generic icon, save the Expenso PNG to your phone. In **Shortcuts**, create an **Open URLs** shortcut with your deployment link. Choose **Add to Home Screen**, tap the icon, and choose the PNG from Photos or Files. [Apple’s custom shortcut icon instructions](https://support.apple.com/guide/shortcuts/add-a-shortcut-to-the-home-screen-apd735880972/ios)

## Drive vault isolation and recovery

A fresh setup uses `Expenso Vault/expenso_master_transactions.jsonl`. Expenso records the Drive IDs in Script Properties and records the spreadsheet ID on the vault folder. The daily trigger appends unsynced expenses and card payments to this one file, including entries missed by an earlier run. A separate 15-minute trigger refreshes `Credit Card Transactions` and removes covered due-date reminders when changes are queued. The monthly trigger schedules reminders. [Google Apps Script clock trigger reference](https://developers.google.com/apps-script/reference/script/clock-trigger-builder) [Google Apps Script Drive folder reference](https://developers.google.com/apps-script/reference/drive/folder)

An existing tracker keeps its bound folder and ledger IDs. Expenso renames the bound folder to **Expenso Vault** and moves any former daily snapshots and card configuration export to a separate `Expenso Vault Archive - <spreadsheet ID>` folder on the next backup. Use **Sync Transactions to Drive Vault Now** to run that backup immediately. If an older tracker’s vault cannot be identified from its saved bindings or its sheet-specific folder name, set `EXPENSO_VAULT_FOLDER_ID` and `EXPENSO_LEDGER_FILE_ID` in **Apps Script → Project settings → Script properties** before running setup. The file must be inside the selected folder. Expenso checks folder ownership so each spreadsheet uses its own ledger.

If an independent test copy inherited the production project’s Script Properties, clear `EXPENSO_SHEET_ID`, `EXPENSO_VAULT_SHEET_ID`, `EXPENSO_VAULT_FOLDER_ID`, and `EXPENSO_LEDGER_FILE_ID` **in the test copy’s script project** before running setup. Verify that the setup summary names the test copy’s folder.

**Rebuild Sheet from Drive Vault** validates the ledger and restores missing records to `Raw_Expenses` or `Card_Bill_Payments`, retaining existing rows. Review and merge any historical import export with the intended ledger before cloud recovery. Keep a copy of your spreadsheet and vault before merging histories.

## Card reminders

The scheduler uses the configured statement and due days, with a three-day lead time. It updates matching future reminders and removes stale or duplicate reminders owned by the current spreadsheet. **Single Due-Date Payment** removes that card’s statement reminders. The 15-minute refresh deletes upcoming due-date reminders owned by this tracker once the cycle is fully paid. A partial payment leaves the reminder until the cycle is covered. Use **Sync Transactions to Drive Vault Now** to run cleanup immediately. Expenso estimates due cycles from the card schedule and purchase dates. Check the Apps Script, spreadsheet, and Calendar time zones during setup.

Reminders created by an older version may have no spreadsheet owner. If you have a single legacy Expenso deployment and recognize its old reminders, you can migrate them by setting `EXPENSO_ADOPT_LEGACY_REMINDERS` to `true` in that original script project, then running **Setup All Automated Triggers & Reminders**. The migration option clears itself after a successful refresh. If you have multiple legacy trackers, review and remove outdated legacy events in Calendar individually so each tracker keeps its own reminders. [Google Apps Script Calendar event reference](https://developers.google.com/apps-script/reference/calendar/calendar-event)

## Local rebuilds, imports, and preview

- Run `python generate_tracker.py` to rebuild the existing master using its workbook settings. Optional `--config settings.json` applies supplied overrides. Prior versions are saved under `data/archive_backups`.
- Run `python ingest_past_transactions.py --file transactions.xlsx` to preview expense and paid bill records, then add `--apply` to import them. Imports retain separate full and partial payments. Payments with a matching record ID are merged. CSV, JSON, and JSONL remain available for supported records.
- Open `preview_expenso_web_app.html` directly or visit `/preview_expenso_web_app.html` from the local setup server. The demo resets on refresh.
