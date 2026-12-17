# Expenso setup

## 1. Prepare the tracker

The current [Apps Script](scripts/ExpensoSync.gs) requires the [annual workbook layout](README.md#annual-workbook). The public starter and Python wizard still generate the earlier layout. If you only have a fresh clone, use [the local preview](#7-preview-and-test-locally) to try the app.

- **If you already use Expenso in Google Sheets**, make a dated copy of the live sheet. Use a copy with the current workbook layout to test the updated app. Keep the live ledger as your reference for any transactions logged during testing.
- **For an annual tracker**, confirm the workbook year in `Settings!H6`, check the time zone and configure the category and budget table for each month you want to track. Check that **Credit Summary**, **Credit Card Transactions** and **Credit Bill Payments** are present. Preserve hidden ID columns and formula ranges.
- **For the mobile app**, upload a copy of the annual workbook if it is still in Excel, open it in Google Sheets, and choose **File → Save as Google Sheets**. Verify the seven tabs after conversion. [Google’s Excel conversion instructions](https://support.google.com/docs/answer/9331167)
- **For Excel-only use**, open the workbook directly. Verify the display using your Excel region settings. [Microsoft’s number-format guidance](https://support.microsoft.com/en-us/excel/review-guidelines-for-customizing-a-number-format)

When replacing an existing tracker, compare the **All Expenses** and **Credit Bill Payments** row counts, transaction IDs, spending totals, and card balances with your active ledger. Carry over any records added during testing before switching.

Use the annual workbook and its matching Apps Script together. In **Log**, check that **Spending For** appears for **Cash** (including wallets), **Bank Account** and **Credit Card**. Choose **For Someone Else** to assign the category automatically. The purchase stays in **All Expenses** and is excluded from personal spending. Only credit card purchases appear in **Credit Card Transactions**, linked by transaction ID.

## 2. Connect the Apps Script project

1. From the native Google Sheet, open **Extensions → Apps Script**. Replace the previous Expenso script with the full contents of the repository’s Apps Script, then save. [Expenso Apps Script](scripts/ExpensoSync.gs) · [Google’s bound script guide](https://developers.google.com/apps-script/guides/bound)
2. Under **Project settings → Script properties**, add `EXPENSO_SHEET_ID`. Set it to the spreadsheet ID between `/d/` and `/edit` in the Google Sheets URL. Use the ID of the sheet this deployment should write to. The web app needs this property because Apps Script’s active-spreadsheet lookup is unavailable when the project runs as a web app. [Google’s bound script guide](https://developers.google.com/apps-script/guides/bound#special_methods)
3. Under **File → Settings**, set the spreadsheet locale to **India** for INR formatting and set its time zone to the one in Settings. Match the Apps Script time zone and **Settings → Preferences → Tracker Time Zone**. [Google’s locale and time-zone instructions](https://support.google.com/docs/answer/58515)
4. If upgrading an older deployment, open **Triggers** and remove any Expenso timers for `scheduleCreditCardReminders_`, `syncDailyTransactionsToDriveVault_`, or `syncRecentChanges_`. Saving a credit purchase or a bill payment refreshes credit activity. You can also run **Expenso → Refresh Card Activity** from the sheet. Review any remaining events from the previous version in Google Calendar.

Reopen the Google Sheet as an editor after saving the script. The last visible columns are **L** on Dashboard, **H** on All Expenses, **M** on Credit Summary, **G** on Credit Card Transactions, **F** on Credit Bill Payments, **O** on Trends and **K** on Settings. Hidden columns retain transaction IDs and report formulas. Run **Expenso → Refresh Card Activity** to rebuild the credit view and apply the dedicated category to existing purchases marked **For Someone Else**.

## 3. Deploy or update the mobile app

**First deployment.** In Apps Script, choose **Deploy → New deployment → Web app**. For a personal tracker, set **Execute as** to **Me** and **Who has access** to **Only myself**. Deploy, approve the requested permissions, and open the deployment URL on the phone using the same Google account. [Google’s web app deployment guide](https://developers.google.com/apps-script/guides/web#deploy_a_script_as_a_web_app)

**Updating the same deployment.** Save the updated script, then choose **Deploy → Manage deployments → Edit → New version → Deploy**. This keeps the existing URL. If you switch to a different Google Sheets copy, bind the script to that copy, set its spreadsheet ID, and use its own deployment URL. [Google’s guide to creating a new version](https://developers.google.com/apps-script/guides/versions#create_a_version)

Suggested deployment description

> Expenso — Track personal and shared purchases, monitor monthly budgets and record full credit card payments in your annual Google Sheet.

### Payment options and connection errors

Open the deployed `/exec` URL from **Manage deployments** after publishing a new version. Apps Script also offers an editor-only `/dev` URL for testing recently saved code. [Google’s test deployment guide](https://developers.google.com/apps-script/guides/web#test_a_web_app_deployment)

- **Cash** includes digital wallets. **Bank Account** and **Credit Card** use their respective tables in **Settings**. **Record** lists eligible banks as payment sources.
- If a payment type has no accounts, check the table labels, account types and active entries in **Settings**. For credit cards, verify the limit, statement day, due day and payment strategy. If personal categories are empty, check the budget table for the purchase month.
- When the app shows **Could not load payment options**, follow the message and use **Retry**. For a binding error, compare `EXPENSO_SHEET_ID` to the ID of the native Google Sheet. A retry that gets no response times out after 15 seconds. In Apps Script, open **Executions** and check the latest `doGet` or `getAppSettings` run for the connection error. [Google’s execution logs guide](https://developers.google.com/apps-script/guides/logging#exception_logging)

## 4. Verify the workflow on the test copy

1. Compare the payment choices with **Settings**. Switch between months in `Dashboard!G4`. Check that personal categories follow the **purchase date** in the app. Confirm that `Trends!A4` displays the workbook year from `Settings!H6` and that the yearly totals reflect the monthly records.
2. Log a cash purchase and a bank purchase marked **For Someone Else**. Check that both get the automatic category and leave personal spending and card balances unchanged. On a card with zero outstanding, log ₹3,000 marked **Personal** and ₹2,000 marked **For Someone Else**. Personal spending should increase by ₹3,000. **Credit Card Transactions** should show both card purchases and **Credit Summary** should show ₹5,000 outstanding.
3. In **Record**, select the card and the bank. The app fills in the full unpaid balance through the selected payment date. **Spending For** should be hidden.
4. Save the ₹5,000 payment. Confirm the entry in **Credit Bill Payments**, the reduced balance in **Credit Summary**, and the bank on both rows in **Credit Card Transactions**. Personal spending should stay unchanged. Choose **Record Another Bill** and check that **Record** stays open with a fresh form.
5. Open **Add** and check the **Add**, **Update**, and **Delete** tabs. Add offers **Credit Card**, **Bank Account** and **Cash** for wallets. Delete removes an account from future choices and retains its history. Pay off a credit card before removing it.

If saving succeeds but a refresh is pending, use **Expenso → Refresh Card Activity** before retrying. Check **All Expenses** or **Credit Bill Payments** for the original entry to avoid recording it twice.

### Monthly Average vs Budget

**Monthly Average vs Budget** includes months marked **Ledger** in Settings through the reporting cutoff. A month with configured categories and no purchases counts from day one unless it uses an imported total. **Imported**, **No Data** and **Upcoming** months stay outside category averages. Changing the selected Dashboard month leaves this reporting period unchanged. The formulas recalculate without a scheduled trigger.

**Avg. Left** is the difference between average budget and average personal spend. **Total Budget Left** compares the budgets for the included months with personal spending over those months. A negative value means spending exceeded the combined budget.

## 5. Card dates, balances, and formats

- Expenso saves dates as date values and shows them as `03 Dec 2026`. **Recorded At** shows the date and 24-hour time down to the second in the spreadsheet’s time zone. Amounts are numeric and display rupees with two decimal places. **Due Cycle** uses `YYYY-MM` text.
- **Payment Date** is when you paid the bill and determines which purchases are covered. The app includes every unpaid purchase on that card through this date. **Due Cycle** identifies the due month of the latest closed statement. It does not reduce the quoted balance.
- **Next Payment Date** shows the next planned date on or after today. The main payment is planned for five calendar days before the due date. **Two-Part Payment** adds an earlier date 15 days before the main one. If the configured due day falls beyond the end of a short month, the formula uses that month’s last day.
- **Available Limit** is the credit limit less all unpaid card purchases. **Usage Status** shows the 15% and 30% utilization thresholds. The balance splits into personal purchases and purchases for others.
- Correct purchases in **All Expenses**. After changing the date, amount, category, description, account or **Spending For**, run **Expenso → Refresh Card Activity**. If you change a purchase back to **Personal**, choose its monthly category after refreshing. Preserve the transaction and payment IDs. Editing a receipt alone does not reallocate its payment links.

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

## 8. Earlier workbook wizard and JSON generator

This section applies only to the [earlier public starter](templates/Expenso_Starter.xlsx). Its output cannot be used directly with the annual Apps Script.

**For the earlier workbook**, run `python scripts/setup_tracker.py` from the project folder. Complete **Preferences → Categories → Accounts → Review**, then download `Expenso_New_Tracker.xlsx`. Setup starts with INR, Cash, and the current month in the selected time zone. The download contains your settings and empty transaction ledgers. If the browser does not open, use the local URL shown in the terminal. Press **Ctrl+C** to stop setup after downloading.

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

Fresh workbooks use the public starter. To maintain that version, make a local design copy from that starter and keep its tab order, tables, and charts intact. Run `python scripts/build_starter.py "PATH_TO_DESIGN_COPY.xlsx"`. The builder checks the workbook structure and audits the result before replacing the public template. Keep working ledgers and Google Sheets exports for daily use and backups. [Public starter workbook](templates/Expenso_Starter.xlsx)

The setup wizard carries over the starter’s fonts, colours and chart styling. The annual app has separate alternating row colours in `TABLE_BODY_FILLS` in the [Apps Script](scripts/ExpensoSync.gs).

```text
python scripts/build_starter.py --check
python -m unittest discover -s tests -p "test_tracker_setup.py"
```

Test the earlier generator with a Cash-only copy and one with banks, cards and more than twelve categories. Check the empty ledgers and formatting in Excel. Keep generated workbooks and local settings out of Git.
