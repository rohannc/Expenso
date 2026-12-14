# Expenso

Expenso is a personal expense tracker for Excel and Google Sheets. Use the local wizard to create a workbook, then use Excel directly or convert the workbook to Google Sheets for the mobile web app. Keep one active ledger so every purchase and bill payment goes to the same place.

## Create a tracker

With Python 3 installed, run this command from the project folder.

```sh
python scripts/setup_tracker.py
```

The browser wizard collects a tracking start month, time zone, categories, budgets, banks, and card details. It downloads `Expenso_New_Tracker.xlsx` with seven tabs and empty transaction ledgers. Cash is included. The same setup works from a local JSON file. [Blank starter workbook](templates/Expenso_Starter.xlsx) · [Setup and deployment guide](SETUP_GUIDE.md)

For the phone app, convert the workbook to Google Sheets, bind the Apps Script to that copy, and deploy it as a web app. Cash, Debit, and Credit use the accounts in **Settings**. The app loads the account list with the page and offers **Retry** if the tracker connection fails. [Payment options troubleshooting](SETUP_GUIDE.md#payment-options-and-connection-errors)

## Workbook

| Tab | Purpose |
| --- | --- |
| **Dashboard** | View one month’s personal spending, budget, and activity. Enter a full month and year in `G4`. **Monthly Average vs Budget** compares each category’s spending through today with its monthly budget. |
| **All Expenses** | The source of truth for purchases. The **Spending For** dropdown sets or corrects who a credit purchase was for. |
| **Credit Transactions** | Shows all card purchases, who they were for, the amounts paid and outstanding, and the banks that paid each purchase. Unpaid purchases show **Not Paid Yet**. |
| **Credit Cards** | Available credit, personal and others’ outstanding amounts, a colour-coded utilization bar, and the next planned payment date. |
| **Card Bill Payments** | The history of bill payments, including the card, paying bank, due cycle, statement cutoff, payment date, amount, and status. |
| **Trends** | Compare January through December for the year in `A4`. Imported historical totals appear in the Monthly Summary, and totals from the ledger use personal purchases. |
| **Settings** | Categories and budgets, credit and debit accounts, tracker preferences, and imported monthly totals. |

## Daily use

- Use **Log** for Cash, Credit, or Debit purchases. Credit defaults to **Personal**. Choose **For Someone Else** when someone is covering the cost. That purchase uses the card’s limit and is included in the bill. Personal reports exclude it.
- Correct **Spending For** on the purchase in **All Expenses**. The linked credit view and reports use the new classification. A reimbursement into your bank leaves the card balance outstanding until you pay the card.
- Use **Record** to log a paid card bill. The app fills in the full tracked balance through the selected **Statement Through** date and records that amount. Bill payments settle the balance and stay out of monthly spending.
- **Available Limit** shows the credit left on each card. Its colour follows utilization. Green is up to 15% used, amber is over 15% through 30%, and red is over 30%.
- Open **Add** to add a **Credit Card** or **Bank Account**, update an existing account, or remove it from future selections while retaining its history.
- **Next Bill Payment Date** is a planning date calculated from the card’s due day and payment strategy. Actual payments are recorded in **Card Bill Payments**.
- Add categories and edit monthly budgets in **Settings**. The app loads its category choices from that table. **Monthly Average vs Budget** divides personal spending through today by the number of calendar months since **Tracking Start Month**, including the current month from day one and months with zero spending. The workbook recalculates the report automatically.
- **Total Budget Left** in the comparison table and chart shows each category’s monthly budget multiplied by the months included, minus its personal spending through today. A negative amount means the category is over its combined budget.

## Repository

| File | Purpose |
| --- | --- |
| [templates/Expenso_Starter.xlsx](templates/Expenso_Starter.xlsx) | Public layout, formulas, charts, and styles with empty ledgers. |
| [scripts/setup_tracker.py](scripts/setup_tracker.py) and [scripts/setup_wizard.html](scripts/setup_wizard.html) | Local setup server, four-step wizard, and JSON command. |
| [scripts/tracker_workbook.py](scripts/tracker_workbook.py) and [scripts/build_starter.py](scripts/build_starter.py) | Validate setup inputs, fill a fresh copy, build the clean starter, and audit its package. |
| [scripts/ExpensoSync.gs](scripts/ExpensoSync.gs) | Single-file Apps Script deployment. It renders the mobile app, loads payment accounts, writes purchases and bill payments, and rebuilds the credit purchase view. |
| [scripts/build_styles.cjs](scripts/build_styles.cjs) | Regenerates the app’s bundled Tailwind CSS. |
| [scripts/build_preview.cjs](scripts/build_preview.cjs) | Builds `.preview/expenso.html` from the deployable script with the same startup flow. |
| [scripts/preview_settings.json](scripts/preview_settings.json) | Fictional accounts and categories for the local preview. |
| [tests/test_tracker_setup.py](tests/test_tracker_setup.py) and [tests/test_card_bills.cjs](tests/test_card_bills.cjs) | Tests for starter safety, workbook generation, logging, bill payments, and account management. |
| [assets/expenso_app_icon.png](assets/expenso_app_icon.png) | Expenso’s browser, app header, and shortcut artwork. |

The blank starter is the only workbook in Git. Keep your working tracker, local configuration, transaction exports, and dated backups in ignored paths. The JSON command defaults to `outputs/`, and the local app preview goes under `.preview/`. The wizard downloads through your browser. Before changing an active workbook, make a dated copy and verify that it retains all transactions.

## Preview and tests

Run these commands from the project folder. The setup wizard and starter tests use Python’s standard library. The mobile preview and app tests use Node.js.

```text
python scripts/build_starter.py --check
python -m unittest discover -s tests -p "test_tracker_setup.py"
node scripts/build_preview.cjs
node tests/test_card_bills.cjs
```

Open `.preview/expenso.html` after building the preview. Demo purchases, payments, and account changes reset on reload. The automated checks cover starter safety, workbook generation, payment-option startup, and the purchase-to-payment workflow. [Live deployment checklist](SETUP_GUIDE.md#4-verify-the-workflow-on-the-test-copy)

### Rebuild app styles

When changing Tailwind classes in the app, regenerate the stylesheet inside `ExpensoSync.gs`. The checked-in script already includes the CSS needed for deployment and the local preview.

```sh
npm install --prefix .preview/tailwind --no-save --no-package-lock tailwindcss@3.4.17
node scripts/build_styles.cjs
node scripts/build_preview.cjs
```
