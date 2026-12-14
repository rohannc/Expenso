# Expenso setup

## 1. Prepare the tracker

- **If you already use Expenso in Google Sheets**, make a dated copy of the live sheet. Use a copy with the current workbook layout to test the updated app. Keep the live ledger as your reference for any transactions logged during testing.
- **For a fresh setup**, run `python scripts/setup_tracker.py` from the project folder. Complete **Preferences → Categories → Accounts → Review**, then download `Expenso_New_Tracker.xlsx`. Setup starts with INR, Cash, and the current month in the selected time zone. The download contains your settings and empty transaction ledgers. If the browser does not open, use the local URL shown in the terminal. Press **Ctrl+C** to stop setup after downloading.
- **For the mobile app**, upload a copy of the generated workbook, open it in Google Sheets, and choose **File → Save as Google Sheets**. Verify the seven tabs after conversion. [Google’s Excel conversion instructions](https://support.google.com/docs/answer/9331167)
- **For Excel-only use**, open the generated workbook directly. Verify the display using your Excel region settings. [Microsoft’s number-format guidance](https://support.microsoft.com/en-us/excel/review-guidelines-for-customizing-a-number-format)

When replacing an existing tracker, compare the **All Expenses** and **Card Bill Payments** row counts, transaction IDs, spending totals, and card balances with your active ledger. Carry over any records added during testing before switching.

Use the updated workbook and Apps Script together for **Spending For**. Check that **All Expenses** and **Credit Transactions** have **Spending For** in column I and that **Credit Cards** has **Personal Outstanding**, **Others Outstanding**, and **Utilization Bar**. Older purchases default to **Personal**. To correct one, change column I in **All Expenses**. The credit purchase view links to that row by its transaction ID.

## 2. Connect the Apps Script project

1. From the native Google Sheet, open **Extensions → Apps Script**. Replace the previous Expenso script with the full contents of the repository’s Apps Script, then save. [Expenso Apps Script](scripts/ExpensoSync.gs) · [Google’s bound script guide](https://developers.google.com/apps-script/guides/bound)
2. Under **Project settings → Script properties**, add `EXPENSO_SHEET_ID`. Set it to the spreadsheet ID between `/d/` and `/edit` in the Google Sheets URL. Use the ID of the sheet this deployment should write to. The web app needs this property because Apps Script’s active-spreadsheet lookup is unavailable when the project runs as a web app. [Google’s bound script guide](https://developers.google.com/apps-script/guides/bound#special_methods)
3. Under **File → Settings**, set the spreadsheet locale to **India** for INR formatting and set its time zone to the one chosen in setup. Match the Apps Script time zone and **Settings → Preferences → Tracker Time Zone**. [Google’s locale and time-zone instructions](https://support.google.com/docs/answer/58515)
4. If upgrading an older deployment, open **Triggers** and remove any Expenso timers for `scheduleCreditCardReminders_`, `syncDailyTransactionsToDriveVault_`, or `syncRecentChanges_`. Saving a credit purchase or a bill payment refreshes credit activity. You can also run **Expenso → Refresh Card Activity** from the sheet. Review any remaining events from the previous version in Google Calendar.

Reopen the Google Sheet as an editor after saving the script. Expenso hides the columns after **L** on Dashboard, **I** on All Expenses and Credit Transactions, **H** on Card Bill Payments, and **O** on Credit Cards, Trends, and Settings. The transaction IDs and report formulas remain in hidden columns.

## 3. Deploy or update the mobile app

**First deployment.** In Apps Script, choose **Deploy → New deployment → Web app**. For a personal tracker, set **Execute as** to **Me** and **Who has access** to **Only myself**. Deploy, approve the requested permissions, and open the deployment URL on the phone using the same Google account. [Google’s web app deployment guide](https://developers.google.com/apps-script/guides/web#deploy_a_script_as_a_web_app)

**Updating the same deployment.** Save the updated script, then choose **Deploy → Manage deployments → Edit → New version → Deploy**. This keeps the existing URL. If you switch to a different Google Sheets copy, bind the script to that copy, set its spreadsheet ID, and use its own deployment URL. [Google’s guide to creating a new version](https://developers.google.com/apps-script/guides/versions#create_a_version)

Suggested deployment description

> Expenso — Log expenses, track reimbursable credit purchases, and record card bill payments in Google Sheets.

### Payment options and connection errors

Open the deployed `/exec` URL from **Manage deployments** after publishing a new version. Apps Script also offers an editor-only `/dev` URL for testing recently saved code. [Google’s test deployment guide](https://developers.google.com/apps-script/guides/web#test_a_web_app_deployment)

- **Cash** comes from the Cash account in **Settings**. **Debit** includes banks and wallets. **Credit** comes from **Credit Accounts** in Settings. The bill-payment form lists configured cards and eligible bank accounts.
- If **Credit** or **Debit** is empty, check the corresponding account list in **Settings**. A bank or wallet needs an **Account Kind**. For bill payments, check **Credit Cards** for the card’s limit, statement day, and due day.
- When the app shows **Could not load payment options**, follow the message and use **Retry**. For a binding error, compare `EXPENSO_SHEET_ID` to the ID of the native Google Sheet. A retry that gets no response times out after 15 seconds. In Apps Script, open **Executions** and check the latest `doGet` or `getAppSettings` run for the connection error. [Google’s execution logs guide](https://developers.google.com/apps-script/guides/logging#exception_logging)

## 4. Verify the workflow on the test copy

1. Open the deployed app and check Cash, Debit, Credit, and the spending categories against **Settings**. Try an empty month in **Dashboard!G4**. The monthly category list should show ₹0.00 for every configured category. In **Monthly Average vs Budget**, check that the cutoff shows today and the month count includes the current calendar month. In **Trends!A4**, enter a four-digit year and check both charts and the **Total Spending** row.
2. Select the month and year you’re testing and use a test card with zero outstanding. Log two purchases on that card, one for ₹3,000 marked **Personal** and one for ₹2,000 marked **For Someone Else**. Check that ledger spending increases by ₹3,000, **Credit Transactions** shows both purchases, and **Credit Cards** shows ₹5,000 outstanding. Change the second purchase’s **Spending For** in **All Expenses** and check that its linked classification changes too. Switch it back before testing the payment.
3. In **Record**, select the card and the bank. **Payment Date** and **Statement Through** start at today. **Statement Through** follows the payment date until you choose an earlier cutoff. The app fills in the full balance from unpaid purchases through that cutoff.
4. Save the quoted ₹5,000 full payment. Confirm the entry in **Card Bill Payments**, the reduced balance in **Credit Cards**, and the bank on both rows in **Credit Transactions**. Purchases after the cutoff stay outstanding, and personal spending stays at the amount shown before the payment.
5. Open **Add** and check the **Add**, **Update**, and **Delete** tabs. Add offers **Credit Card** and **Bank Account**. Delete removes an account from future choices and retains its history. Pay off a credit card before removing it.

If an older deployment left a row in **Credit Cards** after a failed add, retry **Add** with the same card name and details. The app reuses the row, applies the table’s currency, percentage, and date formats, and adds the account to **Settings**. If the card is already listed in the app, open **Update** and save its details to reapply the formatting.

### Monthly Average vs Budget

**Monthly Average vs Budget** starts at **Settings → Preferences → Tracking Start Month**. The setup wizard and JSON setup fill this from the start month you choose. The Dashboard adds each category’s personal expenses dated through today and divides by the number of calendar months since that start, including the current month from day one. Zero-spend months count too. Changing the selected reporting month in `Dashboard!G4` leaves the average’s date range unchanged. The report updates when Excel or Google Sheets recalculates, with no scheduled trigger.

**Avg. Left** is the average monthly budget remaining. **Total Budget Left** is the monthly category budget multiplied by the number of months included, minus total personal spending through today. Both appear in the comparison table and chart. The current month contributes its full budget from day one, and negative amounts show overspending across the period.

## 5. Card dates, balances, and formats

- Expenso saves dates as date values and shows them as `03 Dec 2026`. **Recorded At** shows the date and 24-hour time down to the second in the spreadsheet’s time zone. Amounts are numeric and display rupees with two decimal places. **Due Cycle** uses `YYYY-MM` text.
- **Statement Through** is the purchase cutoff used for the payment quote and allocation. **Due Cycle** records the due month associated with the latest statement that had closed by that cutoff. **Payment Date** records when you actually paid.
- **Next Bill Payment Date** shows the next planned date on or after today. The main payment is planned for five calendar days before the due date. **Two-Part Payment** adds an earlier date 15 days before the main one. If the configured due day falls beyond the end of a short month, the formula uses that month’s last day.
- **Available Limit** shows the credit left after all outstanding card purchases. The amount is green at up to 15% utilization, amber above 15% through 30%, and red above 30%.
- Editing **Spending For** updates the linked classification and reports. After changing a purchase date, amount, category, description, or payment account in **All Expenses**, use **Expenso → Refresh Card Activity** to rebuild the credit purchase view. Use the same command after editing **Card Bill Payments** directly or when the app reports that it saved a transaction and card activity needs a refresh.

## 6. Add the phone shortcut

Open the deployment URL on the phone and add it to the home screen. Expenso uses its PNG by default for the browser icon and app header. To use a different image, set the optional `EXPENSO_ICON_URL` script property to a direct HTTPS PNG URL that opens without signing in. After redeploying, recreate any shortcut that still shows the older icon. [Google’s favicon documentation](https://developers.google.com/apps-script/reference/html/html-output#setFaviconUrl(String))

If Safari on iPhone shows a generic tile, save the [Expenso icon PNG](assets/expenso_app_icon.png) to Photos or Files. In **Shortcuts**, create an **Open URLs** shortcut pointing to the deployment URL. Choose **Add to Home Screen**, tap the icon, and select the saved PNG. [Apple’s custom shortcut icon instructions](https://support.apple.com/guide/shortcuts/add-a-shortcut-to-the-home-screen-apd735880972/ios)

## 7. Preview and test locally

With Node.js installed, run the following from the project folder.

```text
node scripts/build_preview.cjs
node tests/test_card_bills.cjs
```

Open `.preview/expenso.html` for the demo. It loads fictional accounts with the page and resets purchases, payments, and account changes on reload. Use a test Google Sheet to verify the live binding and deployment permissions. [Preview settings](scripts/preview_settings.json)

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

Fresh workbooks use the public starter. For a layout release, make a local design copy from that starter and keep its tab order, tables, and charts intact. Run `python scripts/build_starter.py "PATH_TO_DESIGN_COPY.xlsx"`. The builder checks the workbook structure and audits the result before replacing the public template. Keep working ledgers and Google Sheets exports for daily use and backups. [Public starter workbook](templates/Expenso_Starter.xlsx)

The setup wizard carries over the starter’s fonts, colours, and chart styling. The mobile app copies the table’s row format when it appends a record. If you change the alternating row colours in the starter, update `TABLE_BODY_FILLS` in the [Apps Script](scripts/ExpensoSync.gs) to match.

```text
python scripts/build_starter.py --check
python -m unittest discover -s tests -p "test_tracker_setup.py"
node tests/test_card_bills.cjs
```

Generate a Cash-only copy and one with a bank, a credit card, and more than twelve categories. Open them in Excel, then run the verification checklist on a converted test Google Sheet. The audited starter is the workbook that belongs in Git. Keep test downloads and local settings in ignored paths.
