# Expenso

Expenso combines an Excel tracker, a Google Sheets mobile expense form, a Drive backup ledger, and Calendar reminders.

## Start or rebuild a tracker

- For a fresh tracker, run `Launch_Setup.bat` or `python setup_wizard.py`. Setup creates `Expenso_New_Tracker.xlsx`.
- Run `python generate_tracker.py` to rebuild an existing `Expenso_Master_Tracker.xlsx`. It reads categories, budgets, accounts, cards, historical settings, transactions, and paid bills from that workbook, reconciles the local vault, and saves a versioned copy of the previous workbook under `data/archive_backups`. The local JSON config supplies defaults when creating a tracker. Use `--config settings.json` to apply explicit settings to an existing workbook. Leave out settings you want to retain.
- To create a review copy with the source workbook’s data, run `python generate_tracker.py --from-workbook Expenso_Master_Tracker.xlsx --target Expenso_Tracker_Review.xlsx`.
- Open `preview_expenso_web_app.html` for the mobile demo. Demo data resets when you reload. After changing the Apps Script mobile UI, refresh the generated preview with `node scripts/build_preview.cjs`.

## Expenses, paid bills, and reminders

Card purchases count toward monthly spending when logged. In **Record paid card bill**, select the card and payment date to load its tracked remaining balance. **Pay remaining balance** is checked by default and locks the amount. Uncheck it to record a smaller payment. The tracker derives due cycles from the purchase dates and the card’s statement and due days.

`Card_Bill_Payments` holds actual payment amounts, dates, and funding banks. `Credit Card Transactions` shows every card purchase, its paid and remaining amounts, and which bank funded it. Payments cover the oldest purchases first. A purchase funded by two payments shows both banks and the amounts they contributed. The original expense stays in `Raw_Expenses`, and the payment leaves monthly spending unchanged.

The app saves expenses to the sheet and refreshes the card report immediately for credit card purchases. The daily Drive backup appends unsynced expenses and card payments to the single ledger at `Expenso Vault/expenso_master_transactions.jsonl`. It also catches up on entries from earlier days if a run was missed. Every 15 minutes, queued changes refresh the card activity report and remove upcoming due-date reminders for cycles fully covered by recorded payments. **Sync Transactions to Drive Vault Now** runs the backup and refreshes the report and paid reminders on demand. Rebuild the local XLSX to refresh the report from its ledgers.

Reminder scheduling runs monthly. **Two-Part Payment** schedules statement and due-date reminders. **Single Due-Date Payment** schedules only the due-date reminder. Card edits update existing reminders, and the short background job handles paid due-date cleanup.

## Import

Run `python ingest_past_transactions.py --file transactions.xlsx` to preview an import. Expenso workbooks contribute expense rows from `Raw_Expenses` and full or partial payment records from `Card_Bill_Payments`. CSV, JSON arrays, and JSONL are also supported. Add `--date-format "%d/%m/%Y"` for dates in that format. Pass `--mapping mapping.json` with `categories` and `accounts` objects to translate source labels. When the preview looks right, repeat with `--apply`. The import merges into the local vault and rebuilds the master using the master’s existing settings.

## Google deployment

Follow the [setup and recovery guide](SETUP_GUIDE.md). Each new spreadsheet gets its own Drive folder and its own Calendar event ownership. The guide covers connecting an existing vault and migrating legacy reminders.

## Local tests

Run `python -m unittest discover -s tests` and `node tests/test_card_bills.cjs` from the project folder. The Apps Script tests use simulated Drive, Sheets, and Calendar services.
