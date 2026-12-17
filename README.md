# Expenso

Expenso tracks personal spending, monthly budgets and credit card bills in one workbook per calendar year. The mobile app writes to a Google Sheets copy of that workbook. Excel can open the workbook independently.

## Current status

The [Apps Script](scripts/ExpensoSync.gs) and the working seven-tab annual workbook are largely updated. The annual workbook contains personal data and stays outside Git.

| What you have | Where to start |
| --- | --- |
| An annual workbook with the seven tabs below | Make a dated copy, then follow the [setup and deployment guide](SETUP_GUIDE.md). |
| A fresh clone | Run `node scripts/build_preview.cjs` and open `.preview/expenso.html` to try the app with fictional accounts. Reloading clears demo entries. |
| The [public starter](templates/Expenso_Starter.xlsx) or a workbook created by the Python wizard | These still use the earlier layout. The current Apps Script requires the annual layout, including new fields and twelve monthly budget tables. Renaming tabs alone is insufficient. |

**Next milestone** — Publish a clean annual starter and align the setup wizard, JSON generator and starter checks with it. Verify a fresh workbook in Excel and a converted copy in Google Sheets before switching a live tracker.

## Daily use

- **Log** a purchase with Cash (including wallets), Bank Account or Credit Card. **Spending For** defaults to **Personal**. The purchase date determines which month's categories appear. Changing the payment type keeps the current selection.
- **For Someone Else** hides the category picker and assigns **👥 For Someone Else** automatically. The purchase stays in **All Expenses** and is excluded from personal reports. A credit card purchase still uses the card's limit and counts towards its bill.
- **Record** a bill you have already paid. Choose the payment date, card and paying bank. Expenso calculates the full unpaid balance through that date and records it without creating another expense. **Record Another Bill** opens a fresh form on the same tab.
- **Add** opens account management. Add or update a card, bank account or wallet. Deleting an account hides it from future selections and preserves its history. A card must have no unpaid purchases before removal.

## Annual workbook

| Tab | What it contains |
| --- | --- |
| **Dashboard** | Personal spending, budget, category details, account activity and purchases for the reporting month in `G4`. Enter a full month and year, such as `December 2026`. |
| **All Expenses** | One row per purchase, including date, amount, category, payment account, account type, description, who it was for and the recording time. Hidden IDs link purchases to card payments. |
| **Credit Summary** | Limits, outstanding and available balances, utilization, personal and other balances, payment strategy and next planned payment date. |
| **Credit Card Transactions** | Card purchases linked to All Expenses by transaction ID. **Paid Via Bank** shows **Not Paid Yet** until a payment is linked. This tab supplies card balances. |
| **Credit Bill Payments** | One row per full payment with due cycle, card, payment date, amount, bank, recording time and a hidden payment ID. |
| **Trends** | Monthly totals and category spending for the workbook year. The year comes from Settings. |
| **Settings** | Workbook year, time zone, accounts, card terms, imported monthly totals and one category and budget table per month. |

**Reports.** Monthly Average vs Budget includes each month marked **Ledger** through the reporting cutoff. A configured month counts from day one even with zero spending. Imported totals can fill gaps in Trends without inventing a category breakdown. **Total Budget Left** compares cumulative category budgets with cumulative personal spending. [How reporting works](SETUP_GUIDE.md#monthly-average-vs-budget)

**Corrections.** For manual changes to a purchase, edit **All Expenses** and run **Expenso → Refresh Card Activity**. Keep the hidden IDs intact. A reimbursement from another person does not settle a card bill.

## Repository

| File | Purpose |
| --- | --- |
| [scripts/ExpensoSync.gs](scripts/ExpensoSync.gs) | Deployable mobile UI, settings lookup, purchase logging, card reconciliation and account management. |
| [scripts/build_preview.cjs](scripts/build_preview.cjs) and [scripts/preview_settings.json](scripts/preview_settings.json) | Local app preview and fictional sample data. |
| [scripts/build_styles.cjs](scripts/build_styles.cjs) and [app icon](assets/expenso_app_icon.png) | Bundled CSS build and phone artwork. |
| [scripts/setup_tracker.py](scripts/setup_tracker.py) and [scripts/setup_wizard.html](scripts/setup_wizard.html) | Earlier workbook setup flow for the browser and command line. |
| [scripts/tracker_workbook.py](scripts/tracker_workbook.py) and [scripts/build_starter.py](scripts/build_starter.py) | Generate and audit copies of the earlier public starter. |
| [App tests](tests/test_card_bills.cjs) and [setup tests](tests/test_tracker_setup.py) | Annual app tests with synthetic data and separate checks for the earlier workbook generator. |

Keep personal workbooks, local configuration, transaction exports, backups and the generated preview out of Git. The only tracked spreadsheet is the clean starter. Before editing a working tracker, make a dated copy and verify transaction counts, IDs and balances.

## Preview and tests

Run the app checks from the project folder with Node.js.

```sh
node scripts/build_preview.cjs
node tests/test_card_bills.cjs
```

The app tests cover all payment types, category changes after sorting, full bill payments, interrupted saves and account management. For live verification, use the [test-copy checklist](SETUP_GUIDE.md#4-verify-the-workflow-on-the-test-copy).

Run the separate public starter checks with Python 3. These checks cover the earlier layout only.

```sh
python scripts/build_starter.py --check
python -m unittest discover -s tests -p "test_tracker_setup.py"
```

### Rebuild app styles

When changing Tailwind classes in the app, regenerate the stylesheet inside `ExpensoSync.gs`. The checked-in script already includes the CSS needed for deployment and the local preview.

```sh
npm install --prefix .preview/tailwind --no-save --no-package-lock tailwindcss@3.4.17
node scripts/build_styles.cjs
node scripts/build_preview.cjs
```
