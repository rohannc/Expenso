# 💳 Expenso — The Expense Tracker (₹)

> **Expenso — The Expense Tracker** is a dedicated, zero-maintenance personal expense tracking ecosystem calibrated for Indian Rupees (₹) with Indian number formatting (`₹#,##,##0.00`). It pairs the speed of a dark-mode mobile FinTech Web App with an executive 16:9 widescreen Google Sheet Dashboard, automated Google Calendar credit card bill reminders, and an immutable Google Drive JSONL ledger vault.

---

## 🏛️ System Architecture & File Map

Expenso is structured into four connected pillars: a zero-latency mobile web app, an executive analytical spreadsheet workbook, a cloud-scheduled billing reminder engine, and a decoupled transaction ledger vault.

### Repository Directory Layout

```text
Project Expense Tracker/
+-- assets/
    +-- expenso_app_icon.jpg         High-resolution application branding emblem
    +-- expenso_app_icon.png         Square application icon for iOS and Android home screen shortcuts
    +-- expenso_app_icon.svg         Scalable vector icon for modern web viewports
+-- data/
    +-- .gitkeep                     Tracks the data directory in version control
    +-- expenso_cards_config.json    Active local card metadata (git-ignored for privacy)
    +-- expenso_master_transactions.jsonl  Immutable local transaction ledger (git-ignored for privacy)
    +-- archive_backups/             Automated safety snapshots and historical backups (git-ignored)
+-- scripts/
    +-- ExpensoSync.gs               Google Apps Script sync service, web app and automated triggers
+-- .gitignore                       Security filter protecting personal financial data and virtual envs
+-- expenso_config.example.json      Sanitized blueprint configuration schema for repository cloners
+-- expenso_config.json              Active personal configuration (git-ignored for privacy)
+-- generate_tracker.py              Core Python spreadsheet compiler and layout engine
+-- ingest_past_transactions.py      Historical CSV, Excel, and JSON transaction migration utility
+-- Launch_Setup.bat                 One-click Windows launcher for the local visual setup wizard
+-- preview_expenso_web_app.html     Mobile web app interface simulator for browser testing
+-- README.md                        System documentation, architecture and accounting guide
+-- requirements.txt                 Python dependencies (openpyxl)
+-- SETUP_GUIDE.md                   Step-by-step mobile deployment and cloud sync walkthrough
+-- setup_ui.py                      Local web server hosting the visual setup wizard
+-- setup_wizard.html                Visual dark-mode onboarding wizard user interface
+-- setup_wizard.py                  Interactive terminal CLI onboarding wizard
+-- Expenso_Master_Tracker.xlsx      Generated 7-sheet production Excel workbook (git-ignored)
```

---

## 🌟 The Four Connected Pillars

1. **Bespoke FinTech Mobile Web App**
   • Dark-mode mobile interface with frosted glass aesthetic and tactile haptic feedback
   • 10 one-tap spending category envelopes customizable to your lifestyle
   • 3 Core Payment Categories: Bank Account, Credit, and Wallet
   • Dynamic payment methods engine with support for Savings Banks, Credit Cards, and Wallets
   • Configurable Credit Limits, Statement Generation Dates, and Due Dates
   • Dual Credit Card Strategies: Option 1 (2-Part Pre-Payment) and Option 2 (Single Payment Optimizer)
   • 1-Tap Bill Settlement: records credit card bill repayments from bank accounts with zero double counting
   • Live CIBIL Credit Utilization Ratio (CUR) badge with 30% caution and 15% optimal thresholds
   • Interactive date picker with Quick Day Chips (Today, Yesterday, 2 Days Ago) and 2D Calendar Matrix
   • Real-time error boundary HUD and accidental double-tap submission prevention

2. **Executive 16:9 Widescreen Google Sheet Tracker (7 Tabs)**
   • 7 dedicated, cleanly separated tabs with zero clutter and zero overlapping charts
   • Dashboard featuring executive command center banner (🏛️), 16:9 widescreen layout (Cols A through Q), 6 KPI summary cards, and the Credit Liability and Bank Settlement Tracker
   • Visual Charts tab with 2x2 analytical chart grid (20.2cm x 11.2cm symmetrical widescreen layout matching heading banners)
   • Dedicated Credit Cards tab with 3 specialized intelligence zones (CIBIL monitor, Dual Payment Strategies, and dedicated transaction feed)
   • Raw Expenses tab storing complete chronological transactions with native data validation dropdowns
   • Monthly Matrix dedicated to the 12-month category spending distribution and real-time live envelope allocation
   • Historical Archive tab housing pre-Expenso monthly spends (Jan–Oct 2026) and multi-year ledger archive
   • Settings and Categories tab with Column F categorizing every account into Bank Account, Credit, or Wallet

3. **Google Calendar Automated Reminder Engine (Zero Cost)**
   • Automated monthly trigger running on the 1st of every month at 8:00 AM
   • Automatic purge of previous month's Expenso reminders to keep calendar spotless
   • Part 1 Mid-Cycle Pre-Payment Reminders scheduled 3 days before Statement Date
   • Part 2 Final Bill Due Reminders scheduled 3 days before Due Date
   • Native phone pop-up alerts and email notifications 24 hours in advance

4. **Decoupled Immutable Data Vault & Ingestion Engine**
   • Automated Ingestion Script (`ingest_past_transactions.py`): ingests past CSV, Excel, or JSON transactions and standardizes them
   • Google Drive JSONL Vault: mirrors every transaction to `Expenso_Drive_Vault/expenso_master_transactions.jsonl`
   • Card metadata vault: saves limits and billing dates to `Expenso_Drive_Vault/expenso_cards_config.json`
   • Local Data Vault: mirrors transactions to `data/expenso_master_transactions.jsonl`
   • 1-Click Disaster Recovery: rebuilds Raw_Expenses from the Drive vault anytime with zero data loss

---

## 🗂️ 7-Tab Workbook Architecture

The master workbook (`Expenso_Master_Tracker.xlsx`) contains 7 specialized tabs:

• **01. Dashboard**
  Widescreen command center displaying:
  • Executive command center branding banner (🏛️ EXPENSO — FINANCIAL INTELLIGENCE COMMAND CENTER).
  • 6 KPI summary cards: Total Spent, Active Monthly Budget, Remaining Runway, Budget Utilized %, Daily Burn Rate, and Safe Daily Runway.
  • Clean Context Bar in Row 3 displaying the active calendar month.
  • Section 1: Budget vs Actual Envelope Breakdown for active month.
  • Section 2: 12-Month Spending vs Budget Trajectory.
  • Section 3: Payment Sources & The Credit Liability Command Center:
    • Direct Bank & Cash Outflows (Amount paid directly from bank accounts and cash)
    • Credit Card Incurred Spends (Amount paid via Credit Cards that needs to be paid by bank account later)
    • Total True Monthly Spends (Combined true household expenses)
    • Credit Card Bills Settled via Bank (Bill payments transferred from bank account to credit cards)
    • Net Credit Liability Pending (Current unsettled credit debt to pay later from bank)
    • Credit Spend Share %
  • Dynamic Live Recent Activity Feed dynamically positioned below all summary sections with a guaranteed 1-row gap buffer.

• **02. Visual_Charts**
  Executive 2x2 grid housing 4 connected analytical charts perfectly sized (20.2cm x 11.2cm matching the merged section heading banners B4:K4 and M4:V4) with dedicated spacer rows guaranteeing zero overlap:
  • Chart 01: Current Month Category Expense Allocation (Donut Chart)
  • Chart 02: 12-Month Spending vs Approved Budget Cap Trajectory (Bar Chart)
  • Chart 03: Payment Channel Outflow Distribution: Bank vs Credit vs Cash (Bar Chart)
  • Chart 04: 12-Month Remaining Budget Runway Trajectory (Line Chart)

• **03. Credit_Cards (Executive Credit Card Intelligence & CIBIL Strategy)**
  Designed for credit optimization with three specialized zones:
  • **Zone 1: Active Credit Cards & Live CUR Monitor**
    Live spend tracking from `Raw_Expenses`, available credit, real-time Credit Utilization Ratio (CUR %), CIBIL health status (`🟢 Optimal (<15%)`, `🟡 Caution (15-30%)`, `🔴 High Risk (>30%)`), 30% safe spend caps, 15% optimal targets, statement generation date, and payment due date. Includes a Portfolio Total summary row and a dedicated spacer row.
  • **Zone 2: 2-Part Payment Strategy & Cycle Action Plan**
    Presents two distinct strategy options side-by-side for every card:
    • **Option 1 (The 2-Part Strategy)**: Pre-pays mid-cycle balance 3 days before statement generation so reported CUR stays under 15%, then clears remaining balance 3 days before due date for zero interest.
    • **Option 2 (The Single-Payment Optimizer)**: Automatically computes the single best date to pay:
      • If Current Spends > 15% Limit: Best Single Date is 3 days before Statement Date (settles 100% of balance early to report near-zero CUR to CIBIL and protect credit score).
      • If Current Spends <= 15% Limit: Best Single Date is 3 days before Due Date (maximizes liquidity and interest-free period since CUR is already safe).
    Includes a dedicated spacer row below Zone 2 guaranteeing that adding cards never collides with Zone 3.
  • **Zone 3: Dedicated Credit Card Transaction Feed**
    Filtered chronological record of all credit card transactions, preserving timestamp, date, amount, category, card used, and description. Displays a clean empty-state notice when no card transactions have been logged.

• **04. Raw_Expenses**
  Chronological master ledger of all recorded expenses. Columns: Submission Time Stamp, Date, Amount (₹), Category, Payment Mode / Bank, Description, Tags, Month_Year. Features native data validation dropdowns in Category (Col D) and Payment Account (Col E).

• **05. Monthly_Matrix (12-Month Category Spending Distribution)**
  Dedicated exclusively to the rolling 12-month category budget matrix (January through December) with real-time live SUMIFS tracking for each budget category envelope, Tracked Total (₹), Monthly Avg (₹), Monthly Budget Cap, and Remaining Budget Variance.

• **06. Historical_Archive (Pre-Expenso Monthly Spends & Annual Archive)**
  Dedicated historical and multi-year ledger tab containing:
  • **Section 1: 2026 Historical Monthly Spends & Budget Caps (Jan 2026 – Oct 2026)**: Preserves past monthly spending totals, budgets, variances, % spent, and tracking notes.
  • **Section 2: Multi-Year Annual Performance Archive**: Consolidates historical spend totals and live Expenso tracking year-over-year into a perpetual annual performance ledger.

• **07. Settings_and_Categories**
  Configuration control center holding category budget caps, registered payment sources, active calendar year, currency formatting, and Column F categorizing every account into Bank Account, Credit, or Wallet.

---

## 💳 Credit Card Bill Settlement & Zero Double-Counting Accounting

A major challenge in personal finance tracking is avoiding double-counting credit card transactions. Expenso solves this through a dedicated settlement accounting model:

1. **When You Swipe a Credit Card**
   • Example: On Nov 5th, you spend ₹1,500 on Dining using your credit card.
   • Transaction: Category = `🍱 Food & Dining`, Payment Mode = `💳 Rewards Credit Card`.
   • Result: Your Food budget correctly reflects ₹1,500 spent. Your bank balance has not changed yet. Your credit card liability increases by ₹1,500.

2. **When You Pay the Credit Card Bill from Your Bank**
   • Example: On Nov 28th, you pay the ₹1,500 bill using your primary bank account.
   • Transaction: Category = `💳 Credit Card Bill Settlement`, Payment Mode = `🏦 Primary Checking Bank`.
   • Result:
     • In Category Envelopes: `💳 Credit Card Bill Settlement` is an internal account transfer, NOT an expense envelope. It is NOT added to your Food or Housing budget, preventing double-counting!
     • In Bank Tracking: ₹1,500 is debited from your checking bank account.
     • On Dashboard Section 3: Credit Card Bills Settled increases by ₹1,500, and Net Credit Debt Pending reduces back to ₹0!
     • Transaction History: Persisted permanently in `Raw_Expenses` with the `#CardSettlement` tag.

3. **Dashboard Clarity**
   At all times, Dashboard Section 3 clearly displays:
   • Direct Bank & Cash Outflows: Money paid directly out of your bank accounts and cash.
   • Credit Card Incurred Spends: Amount paid on credit cards that needs to be paid by bank later.
   • Credit Card Bills Settled: Bill payments already paid from bank accounts to credit cards.
   • Net Credit Debt Pending: Outstanding credit balance you still owe from your bank.

---

## 💳 Credit Score Strategy: Statement Date vs. Due Date

Understanding the critical difference between Statement Generation Date and Payment Due Date is essential for maximizing credit scores:

1. **Why Banks Report on Statement Date, Not Due Date**
   Credit bureaus (CIBIL, Experian, Equifax, CRIF High Mark) do NOT receive your balance on the payment due date. Banks take a snapshot of your outstanding balance on your **Statement Generation Date** and transmit that exact figure to credit bureaus.

2. **Strategy Option 1: The 2-Part Pre-Payment Strategy**
   • Part 1 (Mid-Cycle Pre-Payment): Pay the portion exceeding 15% CUR 3 to 5 days before your Statement Date. This locks your reported statement balance under 15% CUR.
   • Part 2 (Final Settlement): Pay 100% of the remaining balance 3 days before your Due Date for zero interest.

3. **Strategy Option 2: The Single-Payment Optimizer**
   • If your spends are low (CUR <= 15%): Pay 100% on the Due Date to maximize liquidity.
   • If your spends are high (CUR > 15%): Pay 100% 3 days before Statement Date so the statement generates with a ₹0 balance, protecting your CIBIL score.

---

## 📥 Ingesting Past Transactions (`ingest_past_transactions.py`)

If you have historical transactions from bank statements or existing spreadsheets, Expenso can ingest and normalize them automatically:

1. **Supported Formats**:
   • CSV files (`.csv`)
   • Excel workbooks (`.xlsx`, `.xls`)
   • JSON files (`.json`, `.jsonl`)

2. **Standard Columns Recognized**:
   • `Date`: Transaction date (e.g., `2026-11-05`)
   • `Amount`: Numeric spend amount
   • `Category`: Spending category (automatically mapped to standard envelopes)
   • `Payment Mode / Bank`: Bank account, credit card, or wallet used
   • `Description`: Optional transaction notes
   • `Tags`: Optional search tags (e.g. `#OfficeLunch`, `#Commute`)

3. **CLI Ingest Command**:
   ```bash
   .venv\Scripts\python ingest_past_transactions.py --source my_past_spends.csv
   ```

---

## 🛠️ The Python Spreadsheet Compiler (`generate_tracker.py`)

The Python generation engine in `generate_tracker.py` builds the pristine production workbook:

### Function A: `generate_blank_tracker(target_file, config)`
• **Purpose**: Generates the complete 7-sheet Excel workbook structure WITHOUT any transactions.
• **State**: `Raw_Expenses` contains only Row 1 headers (max_row = 1). `Credit_Cards` Zone 3 displays a clean empty-state notice. All formulas, charts, and categories are ready to evaluate.
• **CLI Command**:
  ```bash
  .venv\Scripts\python generate_tracker.py --blank --target Expenso_Master_Tracker.xlsx
  ```

### Function B: `generate_populated_tracker(target_file, config, transactions, source_file)`
• **Purpose**: Builds the complete 7-sheet Excel workbook and POPULATES it with all existing transactions.
• **State**: `Raw_Expenses` is filled with transaction rows with alternating row colors and number formats. `Credit_Cards` Zone 3 contains card-specific transactions. Automatically creates a safety backup in `data/archive_backups/`.
• **CLI Command**:
  ```bash
  .venv\Scripts\python generate_tracker.py --populated
  ```

---

## 🚀 Getting Started & Onboarding

Every new user starts clean from base. You can personalize Expenso before generating your workbook using your preferred onboarding interface:

1. **Visual Setup Web Wizard (Recommended)**:
   Double-click `Launch_Setup.bat` (or run `python setup_ui.py`). This opens the bespoke dark-mode Setup Wizard in your browser at `http://localhost:5050`.
   • Step 1: Set your name, currency (₹ INR by default, or USD, EUR, GBP, Custom), and numbering convention (Indian Lakhs vs. International Millions).
   • Step 2: Add your custom budget category envelopes with monthly spending caps. Starts completely clean from base.
   • Step 3: Add your bank accounts, credit cards (with limits and billing dates), and wallets.
   • Step 4: Click **📥 Download Expenso Tracker (.xlsx)** to download your customized `Expenso_Master_Tracker.xlsx` file directly to your browser.
   • Walkthrough: An interactive 4-step modal guides you through uploading to Google Drive and deploying the Web App.

2. **Interactive Terminal CLI**:
   Run `python setup_wizard.py` for a guided step-by-step terminal prompt that updates `expenso_config.json` and compiles your master tracker.

3. **Google Apps Script Cloud Deployment**:
   Open Extensions > Apps Script in Google Sheets, paste `scripts/ExpensoSync.gs`, and follow [SETUP_GUIDE.md](file:///d:/Desktop/Project%20Expense%20Tracker/SETUP_GUIDE.md) to deploy your private web app and automated triggers.
