# Expenso

Expenso is a personal expense tracker for Excel and Google Sheets. Use the local wizard to create a workbook, then use Excel directly or convert the workbook to Google Sheets for the mobile web app. Keep one active ledger so every purchase and bill payment goes to the same place.

## Create a tracker

With Python 3 installed, run this command from the project folder.

```sh
python scripts/setup_tracker.py
```

The browser wizard collects a tracking start month, time zone, categories, budgets, banks, and card details. It downloads `Expenso_New_Tracker.xlsx` with empty ledgers. You can also open the [blank starter](templates/Expenso_Starter.xlsx) to see the layout before setup. The [setup guide](SETUP_GUIDE.md) covers JSON input, Google Sheets deployment, and how to test a separate copy.

## Workbook

| Tab | Purpose |
| --- | --- |
| **Dashboard** | View one month’s spending, budget, and activity. Enter a full month and year in `G4`. A month with no purchases shows the configured categories at ₹0.00 and **No Account Activity**. |
| **All Expenses** | The source of truth for purchases. It records the date, amount, category, payment account, account type, description, and a transaction ID. |
| **Credit Transactions** | A view of card purchases, amounts paid and outstanding, and the banks that paid each purchase. Unpaid purchases show **Not Paid Yet**. |
| **Credit Cards** | Card limits, balances, utilization, statement and due days, payment strategies, and the next planned payment date. |
| **Card Bill Payments** | The history of bill payments, including the card, paying bank, due cycle, statement cutoff, payment date, amount, and status. |
| **Trends** | Compare January through December for the year in `A4`. The category table includes monthly and yearly totals. Imported historical totals appear in the Monthly Summary, and category totals come from recorded purchases. |
| **Settings** | Categories and budgets, credit and debit accounts, tracker preferences, and imported monthly totals. |

## Daily use

- Use **Log expense** for Cash, Credit, or Debit purchases. A card purchase counts as spending when it is logged.
- Use **Record paid card bill** when paying a card. The app calculates the unpaid amount through the selected **Statement Through** date. Full payment is selected by default. Bill payments settle the balance and stay out of monthly spending.
- Use **Add Account** to add a **Credit Card** or **Bank Account**, update an existing account, or remove it from future selections while retaining its history.
- **Next Bill Payment Date** is a planning date calculated from the card’s due day and payment strategy. Actual payments are recorded in **Card Bill Payments**.

## Repository

| File | Purpose |
| --- | --- |
| [templates/Expenso_Starter.xlsx](templates/Expenso_Starter.xlsx) | Public layout, formulas, charts, and styles with empty ledgers. |
| [scripts/setup_tracker.py](scripts/setup_tracker.py) and [scripts/setup_wizard.html](scripts/setup_wizard.html) | Local setup server, four-step wizard, and JSON command. |
| [scripts/tracker_workbook.py](scripts/tracker_workbook.py) and [scripts/build_starter.py](scripts/build_starter.py) | Validate setup inputs, fill a fresh copy, build the clean starter, and audit its package. |
| [scripts/ExpensoSync.gs](scripts/ExpensoSync.gs) | The complete Google Apps Script deployment, including the mobile UI and ledger logic. |
| [scripts/build_preview.cjs](scripts/build_preview.cjs) | Builds the local mobile preview from the deployable script. |
| [scripts/preview_settings.json](scripts/preview_settings.json) | Fictional accounts and categories for the local preview. |
| [tests/test_tracker_setup.py](tests/test_tracker_setup.py) and [tests/test_card_bills.cjs](tests/test_card_bills.cjs) | Tests for starter safety, workbook generation, logging, bill payments, and account management. |
| [assets/expenso_app_icon.png](assets/expenso_app_icon.png) | Expenso’s browser, app header, and shortcut artwork. |

The blank starter is the only workbook in Git. Keep working trackers, local configurations, exports, and backups in ignored paths. Before changing an active workbook, make a dated copy and verify that it retains all transactions.

## Preview and tests

Run these commands from the project folder. The setup wizard and starter tests use Python’s standard library. The mobile preview and app tests use Node.js.

```text
python scripts/build_starter.py --check
python -m unittest discover -s tests -p "test_tracker_setup.py"
node scripts/build_preview.cjs
node tests/test_card_bills.cjs
```

Open `.preview/expenso.html` after building the preview. The demo uses fictional data and resets on reload. The app tests simulate Google Sheets. Verify live deployment separately using the setup guide.
