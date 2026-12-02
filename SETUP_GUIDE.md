# Expenso setup

## 1. Prepare the tracker

- **If you already use Expenso in Google Sheets**, make a dated copy of the live sheet for testing. It has the latest transactions.
- **For a fresh setup**, run `python scripts/setup_tracker.py` from the project folder. Complete **Preferences → Categories → Accounts → Review**, then download `Expenso_New_Tracker.xlsx`. Setup starts with INR, Cash, and the current month in the selected time zone. The download contains your settings and empty transaction ledgers. If the browser does not open, use the local URL shown in the terminal. Press **Ctrl+C** to stop setup after downloading.
- **For the mobile app**, upload a copy of the generated workbook, open it in Google Sheets, and choose **File → Save as Google Sheets**. Verify the seven tabs after conversion. [Google’s Excel conversion instructions](https://support.google.com/docs/answer/9331167)
- **For Excel-only use**, open the generated workbook directly. Verify the display using your Excel region settings. [Microsoft’s number-format guidance](https://support.microsoft.com/en-us/excel/review-guidelines-for-customizing-a-number-format)

When replacing an existing tracker, compare the **All Expenses** and **Card Bill Payments** row counts, transaction IDs, spending totals, and card balances with your active ledger. Carry over any records added during testing before switching.

## 2. Connect the Apps Script project

1. From the native Google Sheet, open **Extensions → Apps Script**. Copy the contents of [scripts/ExpensoSync.gs](scripts/ExpensoSync.gs) into the project and save. Use a single copy of the Expenso source in that project. [Google’s bound script guide](https://developers.google.com/apps-script/guides/bound)
2. Under **Project settings → Script properties**, add `EXPENSO_SHEET_ID`. Set it to the spreadsheet ID between `/d/` and `/edit` in the Google Sheets URL. Use the ID of the sheet this deployment should write to. The web app needs this property because Apps Script’s active-spreadsheet lookup is unavailable when the project runs as a web app. [Google’s bound script guide](https://developers.google.com/apps-script/guides/bound#special_methods)
3. Under **File → Settings**, set the spreadsheet locale to **India** for INR formatting and set its time zone to the one chosen in setup. Match the Apps Script time zone and **Settings → Preferences → Tracker Time Zone**. [Google’s locale and time-zone instructions](https://support.google.com/docs/answer/58515)
4. If upgrading an older deployment, open **Triggers** and remove any Expenso timers for `scheduleCreditCardReminders_`, `syncDailyTransactionsToDriveVault_`, or `syncRecentChanges_`. Saving a credit purchase or a bill payment refreshes credit activity. You can also run **Expenso → Refresh Card Activity** from the sheet. Review any remaining events from the previous version in Google Calendar.

## 3. Deploy or update the mobile app

**First deployment.** In Apps Script, choose **Deploy → New deployment → Web app**. For a personal tracker, set **Execute as** to **Me** and **Who has access** to **Only myself**. Deploy, approve the requested permissions, and open the deployment URL on the phone using the same Google account. [Google’s web app deployment guide](https://developers.google.com/apps-script/guides/web#deploy_a_script_as_a_web_app)

**Updating the same deployment.** Save the updated script, then choose **Deploy → Manage deployments → Edit → New version → Deploy**. This keeps the existing URL. If you switch to a different Google Sheets copy, bind the script to that copy, set its spreadsheet ID, and use its own deployment URL. [Google’s guide to creating a new version](https://developers.google.com/apps-script/guides/versions#create_a_version)

Suggested deployment description

> Expenso — Log cash, debit, and credit expenses, record card bill payments, and manage payment accounts in Google Sheets.

## 4. Verify the workflow on the test copy

1. Open **Dashboard** and **Trends**. Try an empty month in **Dashboard!G4** using a full month name and year. The category list should show ₹0.00 for every configured category. In **Trends!A4**, enter a four-digit year and check both charts and the **Total Spending** row.
2. Select the month and year you’re testing. Log a Cash or Debit purchase and confirm it appears once in **All Expenses**. Then log a credit purchase and confirm it also appears in **Credit Transactions** with **Not Paid Yet** in **Paid Via Bank**.
3. In **Record paid card bill**, select the card and the bank. **Payment Date** and **Statement Through** start at today. **Statement Through** follows the payment date until you choose an earlier cutoff. The quoted balance should match unpaid purchases through that cutoff.
4. Save the quoted full payment. Confirm the entry in **Card Bill Payments**, the reduced balance in **Credit Cards**, and the bank in **Credit Transactions**. Purchases after the cutoff stay outstanding, and the Dashboard’s purchase spending stays the same. To check a partial payment, uncheck **Pay full statement balance** and enter a smaller amount.
5. Check **Add**, **Update**, and **Delete** under **Add Account**. Add offers **Credit Card** and **Bank Account**. Delete removes an account from future choices and retains its history. Pay off a credit card before removing it.

## 5. Read card dates and refresh activity

- **Statement Through** is the purchase cutoff used for the payment quote and allocation. **Due Cycle** records the due month associated with the latest statement that had closed by that cutoff. **Payment Date** records when you actually paid.
- **Next Bill Payment Date** shows the next planned date on or after today. The main payment is planned for five calendar days before the due date. **Two-Part Payment** adds an earlier date 15 days before the main one. If the configured due day falls beyond the end of a short month, the formula uses that month’s last day.
- After editing **All Expenses** or **Card Bill Payments** directly, use **Expenso → Refresh Card Activity** to sort the expense ledger and rebuild the credit purchase view. The same command is available if the app reports that the transaction saved but the card view needs a refresh.

## 6. Add the phone shortcut

Open the deployment URL on the phone and add it to the home screen. Expenso uses its PNG by default for the browser icon and app header. To use a different image, set the optional `EXPENSO_ICON_URL` script property to a direct HTTPS PNG URL that opens without signing in. After redeploying, recreate any shortcut that still shows the older icon. [Google’s favicon documentation](https://developers.google.com/apps-script/reference/html/html-output#setFaviconUrl(String))

If Safari on iPhone shows a generic tile, save the [Expenso icon PNG](assets/expenso_app_icon.png) to Photos or Files. In **Shortcuts**, create an **Open URLs** shortcut pointing to the deployment URL. Choose **Add to Home Screen**, tap the icon, and select the saved PNG. [Apple’s custom shortcut icon instructions](https://support.apple.com/guide/shortcuts/add-a-shortcut-to-the-home-screen-apd735880972/ios)

## 7. Preview and test locally

With Node.js installed, run the following from the project folder.

```text
node scripts/build_preview.cjs
node tests/test_card_bills.cjs
```

Open `.preview/expenso.html` for the demo. Its fictional data comes from [scripts/preview_settings.json](scripts/preview_settings.json) and resets on reload. This is a local UI and business-logic check. Use a test Google Sheet to verify live sheet binding and deployment permissions.

## 8. Generate from JSON or check a starter release

To generate without the wizard, save a private `expenso_config.json` using the following shape. The wizard and JSON command share the same validation. The account lists can be empty for a Cash-only tracker.

```json
{
  "preferences": {"start_month": "2026-12", "time_zone": "Asia/Kolkata"},
  "categories": [{"name": "Housing", "budget": 15000}],
  "banks": ["Main Bank"],
  "cards": [{"name": "Rewards Card", "limit": 50000, "statement_day": 15, "due_day": 5, "strategy": "single_payment"}]
}
```

```text
python scripts/setup_tracker.py --config expenso_config.json
```

The command creates `outputs/Expenso_New_Tracker.xlsx`. Use `--output` to choose a new `.xlsx` filename for another copy. Existing files are protected from overwrites. Setup accepts `Asia/Kolkata` or `UTC` and the card strategies `single_payment` or `two_part`.

The [public starter](templates/Expenso_Starter.xlsx) is the layout used for fresh workbooks. To rebuild it after a layout change, run `python scripts/build_starter.py PATH_TO_LAYOUT_SOURCE.xlsx` with a local design copy. Run the package audit and regression tests before publishing the replacement.

The setup wizard carries over the starter’s fonts, colours, and chart styling. The mobile app copies the table’s row format when it appends a record. If you change the alternating row colours in the starter, update `TABLE_BODY_FILLS` in the [Apps Script](scripts/ExpensoSync.gs) to match.

```text
python scripts/build_starter.py --check
python -m unittest discover -s tests -p "test_tracker_setup.py"
node tests/test_card_bills.cjs
```

For a layout release, generate a Cash-only copy and one with a bank, a credit card, and more than twelve categories. Open them in Excel, then run the verification checklist on a converted test Google Sheet. Only the audited starter belongs in Git. Keep test downloads and local settings in ignored paths.
