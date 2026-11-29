# 🚀 Expenso — The Expense Tracker: Complete Setup & Mobile Deployment Guide

Welcome to **Expenso — The Expense Tracker** — a high-performance personal expense tracking ecosystem designed for Indian Rupees (₹) with a widescreen 16:9 Dashboard, dedicated Credit Cards intelligence tab, Google Calendar bill reminders, and an immutable Google Drive JSONL ledger vault.

---

## 🏛️ Project Directory Architecture

```text
Project Expense Tracker/
+-- assets/
    +-- expenso_app_icon.jpg         Application branding emblem
    +-- expenso_app_icon.png         Square icon for iOS and Android home screen shortcuts
    +-- expenso_app_icon.svg         Vector icon for web browsers
+-- data/
    +-- .gitkeep                     Tracks the data directory in version control
    +-- expenso_cards_config.json    Active local card metadata (git-ignored)
    +-- expenso_master_transactions.jsonl  Local transaction ledger (git-ignored)
    +-- archive_backups/             Automated safety backups (git-ignored)
+-- scripts/
    +-- ExpensoSync.gs               Google Apps Script sync service and web app
+-- .gitignore                       Protects private financial data and environments
+-- expenso_config.example.json      Sanitized blueprint schema for cloning
+-- expenso_config.json              Active personal configuration (git-ignored)
+-- generate_tracker.py              Core Python spreadsheet compiler
+-- ingest_past_transactions.py      Historical CSV, Excel, and JSON transaction migration
+-- Launch_Setup.bat                 One-click Windows launcher for setup wizard
+-- preview_expenso_web_app.html     Mobile web app simulator for browser testing
+-- README.md                        System documentation and architecture guide
+-- requirements.txt                 Python dependencies (openpyxl)
+-- SETUP_GUIDE.md                   Step-by-step deployment walkthrough
+-- setup_ui.py                      Local web server hosting the visual setup wizard
+-- setup_wizard.html                Visual dark-mode onboarding wizard UI
+-- setup_wizard.py                  Interactive terminal CLI onboarding wizard
+-- Expenso_Master_Tracker.xlsx      Generated 7-sheet production Excel workbook (git-ignored)
```

---

## 📑 Quick Navigation

0. [Step 0: Personalize with the Visual Setup Wizard](#step-0-personalize-with-the-visual-setup-wizard)
1. [Step 1: Upload Expenso to Google Drive](#step-1-upload-expenso-to-google-drive)
2. [Step 2: Deploy the Bespoke FinTech Web App](#step-2-deploy-the-bespoke-fintech-web-app)
3. [Step 3: Add to Phone Home Screen](#step-3-add-to-phone-home-screen)
4. [Step 4: Credit Cards Tab & The CIBIL 2-Part Payment Strategy](#step-4-credit-cards-tab--the-cibil-2-part-payment-strategy)
5. [Step 5: Automated Google Calendar Bill Reminders](#step-5-automated-google-calendar-bill-reminders)
6. [Step 6: Google Drive JSONL Ledger Vault & 1-Click Disaster Recovery](#step-6-google-drive-jsonl-ledger-vault--1-click-disaster-recovery)
7. [Step 7: Local Data Vault & Safe Sheet Structure Updates](#step-7-local-data-vault--safe-sheet-structure-updates)
8. [Step 8: Updating an Existing Deployment (Preserving Live Data)](#step-8-updating-an-existing-deployment-preserving-live-data)
9. [Step 9: Testing Locally in Your Browser](#step-9-testing-locally-in-your-browser)

---

## Step 0: Personalize with the Visual Setup Wizard

Before uploading to Google Drive, you can personalize your tracker through the browser UI:

1. Double-click `Launch_Setup.bat` in the project folder (or run `python setup_ui.py` in your terminal).
2. Your default web browser opens automatically to `http://localhost:5050`.
3. In the dark-mode setup wizard:
   • Profile & Currency: Enter your name and select your base currency (`₹ INR` by default, or USD, EUR, GBP, Custom) and numbering convention (Indian Lakhs vs. International Millions).
   • Categories & Budgets: Every user starts from a clean base. Click **+ Add Category** to create your monthly budget envelopes. Watch the live monthly budget counter update in real time.
   • Accounts & Cards:
     • Bank Accounts: Click **+ Add Bank** to enter your savings and checking accounts (e.g. HDFC Bank, ICICI Bank, SBI).
     • Credit Cards: Click **+ Add Credit Card** to configure your cards with approved limits, statement generation days, payment due days, and payment strategy (Option 1: 2-Part Pre-Pay or Option 2: Single Pay Optimizer).
     • Wallets: Initialized with `💵 Cash` as the fixed base reserve, with an option to add digital wallets (e.g. Paytm, Amazon Pay).
   • Review & Compile: Click **📥 Download Expenso Tracker (.xlsx)**. Your browser immediately compiles and downloads your customized `Expenso_Master_Tracker.xlsx` file directly to your computer with 0 transactions.
4. The wizard immediately reveals a visual step-by-step walkthrough guiding you through uploading to Google Drive and configuring Google Sheets.

---

## Step 1: Upload Expenso to Google Drive

1. Open [Google Drive](https://drive.google.com/) on your laptop or desktop browser.
2. Drag and drop the master workbook: `Expenso_Master_Tracker.xlsx`.
3. Right-click `Expenso_Master_Tracker.xlsx` in Drive and select **Open with > Google Sheets**.
4. In the Google Sheets menu, click **File > Save as Google Sheets**.
   • This creates the live cloud version that supports automated Apps Script execution and instant mobile sync.
   • Bookmark this sheet for instant access.

---

## Step 2: Deploy the Bespoke FinTech Web App

1. In your newly created Google Sheet, click **Extensions > Apps Script** in the top menu.
2. In the Apps Script code editor, delete any placeholder code inside `Code.gs`.
3. Open `scripts/ExpensoSync.gs` on your laptop, copy all its code, and paste it into `Code.gs`.
4. Click the **💾 Save** icon (or press Ctrl + S / Cmd + S).
5. Refresh your Google Sheets tab in your browser. You will notice a new custom menu in the top bar: **💳 Expenso**.
6. In Google Sheets, click **💳 Expenso > 1. ⚙️ Install Automated 1st-of-Month Trigger**.
   • This enables the zero-maintenance monthly cron trigger for calendar bill reminders and Drive backups.
7. Return to the Apps Script editor tab and click the blue **Deploy > New deployment** button (top right).
   • Select type: Click the gear icon next to "Select type" and choose **Web app**.
   • Description: Enter `Expenso Mobile v1.0`.
   • Execute as: Select **Me (your-email@gmail.com)**.
   • Who has access: Select **Anyone** (allows seamless mobile shortcut access without repeated session timeouts).
8. Click **Deploy**.
9. Grant standard Google Permissions when prompted:
   • Click "Review permissions" and choose your Google account.
   • Click "Advanced" and then click "Go to Expenso Sync (unsafe)".
   • Click "Allow" to enable Sheet, Drive, and Calendar synchronization.
10. Copy the generated **Web App URL** (e.g. `https://script.google.com/macros/s/.../exec`).

---

## Step 3: Add to Phone Home Screen

### For iPhone (Safari)
1. Send the Web App URL to your iPhone (via AirDrop, WhatsApp, or email) and open it in **Safari**.
2. Tap the **Share** button (box with an upward arrow at the bottom).
3. Scroll down and tap **Add to Home Screen**.
4. Name it `Expenso` and tap **Add**.
5. It now appears as a standalone app with the bespoke dark-emerald Expenso icon on your home screen!

### For Android (Chrome)
1. Open the Web App URL in **Google Chrome**.
2. Tap the three dots menu (top right) and select **Add to Home screen** (or **Install app**).
3. Confirm the name `Expenso` and tap **Add**.
4. Enjoy full-screen standalone performance with zero browser address bar clutter!

---

## Step 4: Credit Cards Tab & The CIBIL 2-Part Payment Strategy

The dedicated `Credit_Cards` tab in your spreadsheet is engineered with 3 specialized intelligence zones:

• **Zone 1: Active Credit Cards & Live CUR Monitor**
  Displays approved limits, live spends via `=SUMIFS` from `Raw_Expenses`, available credit, Credit Utilization Ratio (CUR %), CIBIL health badge, 30% safe spend cap, 15% optimal score target, statement date, and due date. Includes a Portfolio Total summary row.

• **Zone 2: 2-Part Payment Strategy & Cycle Action Plan**
  Operationalizes the CIBIL score hack:
  1. **Statement Date vs Due Date Secret**:
     Banks report your balance to CIBIL on your **Statement Generation Date**, NOT on your payment due date. If you wait until the due date to pay, your statement generates with a high balance, hurting your CIBIL score even if you pay 100% on the due date.
  2. **Part 1: Mid-Cycle Pre-Payment**:
     Pay the amount exceeding 15% CUR 3 to 5 days before your Statement Date. This locks reported utilization under 15%.
  3. **Part 2: Final Settlement**:
     Pay the remaining balance 3 days before your Due Date for 100% zero interest.
  4. **Option 2: Single-Payment Optimizer**:
     If you prefer paying only once per month, the engine automatically calculates whether paying early (if CUR > 15%) or paying on the due date (if CUR <= 15%) is optimal for your financial health.

• **Zone 3: Dedicated Credit Cards Transaction Feed**
  Contains a complete, filtered chronological stream of all transactions made on credit cards, updating in real time.

---

## Step 5: Automated Google Calendar Bill Reminders

Never miss a statement pre-payment or payment due date:

1. In Google Sheets, click **💳 Expenso > 1. ⚙️ Install Automated 1st-of-Month Trigger**.
2. On the 1st of every month at 8:00 AM, Google Apps Script runs autonomously in the cloud:
   • Reads active credit card limits, statement days, and due days from `Credit_Cards`.
   • Searches your Google Calendar for any past Expenso reminders from previous months and cleans them up.
   • Creates **Mid-Cycle Pre-Payment Reminders** (3 days before statement generation) with 24-hour advance mobile notifications.
   • Creates **Final Due Date Reminders** (3 days before payment due date) with 24-hour advance mobile notifications.
3. You can also test or refresh reminders anytime by clicking **💳 Expenso > 2. 📅 Set Monthly Credit Card Reminders (Calendar)**.

---

## Step 6: Google Drive JSONL Ledger Vault & 1-Click Disaster Recovery

Expenso protects your financial history through a decoupled, immutable cloud vault:

1. **Automatic Cloud Mirroring**:
   Every expense submitted through the Web App is appended to both Google Sheets and an immutable JSONL file:
   `Expenso_Drive_Vault/expenso_master_transactions.jsonl`
2. **1-Click Sheet Rebuilding**:
   If a sheet tab is accidentally modified or deleted:
   • Click **💳 Expenso > 7. 🔄 Rebuild Sheet from Drive JSONL Vault**.
   • Apps Script reads the immutable JSONL file and restores 100% of your transaction history into `Raw_Expenses` with perfect formatting!

---

## Step 7: Local Data Vault & Safe Sheet Structure Updates

Expenso also maintains an immutable local ledger so you can regenerate or upgrade your local spreadsheet structure with zero data loss:

1. **Local Vault Location**:
   • Transactions: `data/expenso_master_transactions.jsonl`
   • Card Metadata: `data/expenso_cards_config.json`
2. **Upgrading Spreadsheet Structure**:
   If you ever modify `generate_tracker.py` to change formulas, chart layouts, or tab styling, run:
   ```bash
   python generate_tracker.py
   ```
   • `generate_tracker.py` reads existing transactions from `Expenso_Master_Tracker.xlsx`.
   • If the workbook is missing or empty, it automatically restores all transactions from `data/expenso_master_transactions.jsonl`.
   • It creates a safety backup (`Expenso_Master_Tracker_Backup.xlsx`) before saving the upgraded workbook.
   • Your live transactions remain 100% safe and intact.

---

## Step 8: Updating an Existing Deployment (Preserving Live Data)

When updating your Google Apps Script backend:

1. In your Google Sheet, open **Extensions > Apps Script**.
2. Select all code in `Code.gs`, delete it, and paste the updated contents of `scripts/ExpensoSync.gs`.
3. Click **💾 Save**.
4. Click **Deploy > Manage deployments**.
5. Click the **Pencil (Edit)** icon next to your active deployment.
6. Under **Version**, select **New version**.
7. Click **Deploy**.
   • Your existing Web App URL remains identical, so your phone home-screen shortcut continues working without any re-installation.
   • All existing transactions in `Raw_Expenses` remain completely untouched.

---

## Step 9: Testing Locally in Your Browser

You can preview and test the complete Web App locally on your laptop without any server:

1. Double-click `preview_expenso_web_app.html` or open it in Chrome, Safari, Edge, or Firefox.
2. Test adding expenses across your spending category envelopes.
3. Test adding a new Credit Card: enter card name, credit limit, statement day, and due day.
4. Test editing card details: click **Manage**, then click the pencil icon (`✏️`) on any credit card chip to modify its approved limit or statement date.
5. Notice the live CIBIL info badge updating dynamically when selecting any credit card.
6. Notice symmetrical layout: odd number of options automatically expands the final option to full row width.
7. Click **Manage** and delete an account: notice the safety dialog confirming that sheet transaction history is never deleted.
