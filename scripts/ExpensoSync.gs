/**
 * ==============================================================================
 * EXPENSO — THE EXPENSE TRACKER (Google Apps Script Engine) - v3.0
 * ==============================================================================
 * This script provides TWO entry experiences:
 *
 * 1. 🌟 BESPOKE FINTECH WEB APP (Recommended - High-End App UI)
 *    • Dark-mode mobile interface with frosted glass styling
 *    • Big interactive touch chips for all 10 Categories
 *    • Payment Options: 4 Quick-select Bank Accounts (HDFC, Federal, SBI, Slice) + Cash
 *    • Quick amount shortcuts (+₹100, +₹500, +₹2000)
 *    • Instant haptic feedback and real-time append to Raw_Expenses
 *
 * 2. 📋 SIMPLIFIED GOOGLE FORM (Fallback)
 *    • Clean question sequence configured with Payment Modes, Categories & Description
 * ==============================================================================
 */

/**
 * ==============================================================================
 * EXPENSO CONFIGURATION (GENERIC USER CONFIGURATION)
 * ==============================================================================
 * Default settings for currency, Drive vault, and automated calendar reminders.
 * Users can customize these settings here or manage them dynamically via the
 * 'Settings_and_Categories' tab in Google Sheets!
 * ==============================================================================
 */
const EXPENSO_CONFIG = {
  currency: {
    symbol: "₹",
    code: "INR",
    format: '"₹"#,##,##0.00'
  },
  driveVault: {
    folderName: "Expenso_Drive_Vault",
    fileName: "expenso_master_transactions.jsonl"
  },
  calendar: {
    calendarId: "primary",
    reminderTime: "09:00"
  }
};

// Custom Menu added when Google Sheet opens
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('💳 Expenso')
    .addItem('1. 📱 Open Mobile Web App', 'showWebAppDeploymentInstructions')
    .addItem('2. 🔄 Sync Transactions to Drive Vault Now', 'syncDailyTransactionsToDriveVault')
    .addItem('3. ⚡ Setup All Automated Triggers & Reminders', 'setupAllAutomatedTriggers')
    .addItem('4. 🔄 Rebuild Sheet from Drive Vault', 'rebuildSheetFromVault')
    .addToUi();
}

/**
 * ==============================================================================
 * WEB APP HANDLER (Serves the high-end mobile FinTech interface)
 * ==============================================================================
 */
function doGet() {
  return HtmlService.createHtmlOutput(getFintechAppHtml())
    .setTitle("Expenso — The Expense Tracker")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag(
      "viewport",
      "width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no",
    );
}

/**
 * Backend API: Called asynchronously by the Web App to log transactions
 */
function logExpenseFromWebApp(data) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let rawSheet = ss.getSheetByName("Raw_Expenses");
    if (!rawSheet) {
      return { success: false, error: "Raw_Expenses sheet not found" };
    }

    const amount = Number(data.amount);
    if (!amount || isNaN(amount) || amount <= 0) {
      return {
        success: false,
        error: "Please enter a valid expense amount greater than 0.",
      };
    }
    const category = data.category ? String(data.category).trim() : "";
    if (!category) {
      return {
        success: false,
        error: "Please select a spending category envelope.",
      };
    }
    const account = data.account ? String(data.account).trim() : "";
    if (!account) {
      return {
        success: false,
        error: "Please select a payment mode or debited bank account.",
      };
    }

    const timestamp = Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone() || "Asia/Kolkata",
      "yyyy-MM-dd HH:mm:ss",
    );
    const txDate = data.date
      ? String(data.date).trim()
      : Utilities.formatDate(
          new Date(),
          Session.getScriptTimeZone() || "Asia/Kolkata",
          "yyyy-MM-dd",
        );
    const txType = "Expense";
    const description = data.description ? String(data.description).trim() : "";
    const tags = data.tags || "";

    // Direct YYYY-MM ensures bulletproof matching with SUMIFS and Dashboard
    const monthYear = txDate.substring(0, 7);

    // Auto-update Column A and F headers if legacy
    if (rawSheet.getLastRow() >= 1) {
      const a1Val = rawSheet.getRange(1, 1).getValue();
      if (
        a1Val === "Timestamp" ||
        a1Val === "Date & Timestamp" ||
        a1Val === "Date & Time Stamp"
      ) {
        rawSheet.getRange(1, 1).setValue("Submission Time Stamp");
      }
      const f1Val = rawSheet.getRange(1, 6).getValue();
      if (f1Val === "Bank Account" || f1Val === "Account") {
        rawSheet.getRange(1, 6).setValue("Payment Mode / Bank");
      }
    }

    rawSheet.appendRow([
      timestamp,
      txDate,
      amount,
      category,
      account,
      description,
      tags,
      monthYear,
    ]);

    const newRow = rawSheet.getLastRow();
    if (newRow > 2) {
      rawSheet.getRange(newRow - 1, 1, 1, 8).copyTo(
        rawSheet.getRange(newRow, 1, 1, 8),
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
      );
    }
    rawSheet.getRange(newRow, 1).setNumberFormat("@").setValue(timestamp);
    rawSheet.getRange(newRow, 2).setNumberFormat("@").setValue(txDate);
    rawSheet.getRange(newRow, 8).setNumberFormat("@").setValue(monthYear);
    // Apply currency formatting to the amount cell (Column 3)
    rawSheet.getRange(newRow, 3).setNumberFormat('"₹"#,##,##0.00');

    // If payment mode is a credit card, also append to Credit_Cards sheet Zone 3
    if (
      account.indexOf("💳") !== -1 ||
      account.toLowerCase().indexOf("card") !== -1
    ) {
      try {
        const cardsSheet = ss.getSheetByName("Credit_Cards");
        if (cardsSheet) {
          const lastCardRow = cardsSheet.getLastRow();
          const lastVal = lastCardRow > 0 ? String(cardsSheet.getRange(lastCardRow, 1).getValue()) : "";
          const cardRowVals = [timestamp, txDate, amount, category, account, description];
          let targetCardRow;
          if (lastVal.indexOf("No credit card transactions logged yet") !== -1) {
            targetCardRow = lastCardRow;
            cardsSheet.getRange(targetCardRow, 1, 1, cardsSheet.getMaxColumns()).breakApart();
            cardsSheet.getRange(targetCardRow, 1, 1, 6).setValues([cardRowVals]);
          } else {
            cardsSheet.appendRow(cardRowVals);
            targetCardRow = cardsSheet.getLastRow();
            if (targetCardRow > 19) {
              cardsSheet.getRange(targetCardRow - 1, 1, 1, 6).copyTo(
                cardsSheet.getRange(targetCardRow, 1, 1, 6),
                SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
                false
              );
            }
          }
          cardsSheet.getRange(targetCardRow, 1, 1, 6).setFontColor("#0f172a");
          cardsSheet.getRange(targetCardRow, 1).setNumberFormat("@").setValue(timestamp);
          cardsSheet.getRange(targetCardRow, 2).setNumberFormat("@").setValue(txDate);
          cardsSheet.getRange(targetCardRow, 3).setNumberFormat('"₹"#,##,##0.00');
        }
      } catch (cardErr) {
        // Continue safely even if secondary card sheet append is skipped
      }
    }

    // Mirror transaction to Google Drive Immutable JSONL Ledger Vault
    appendTransactionToDriveVault({
      "Submission Time Stamp": timestamp,
      Date: txDate,
      "Amount (₹)": amount,
      Category: category,
      "Payment Mode / Bank": account,
      Description: description,
      Tags: tags,
      Month_Year: monthYear,
    });

    return {
      success: true,
      message: `Logged ₹${amount.toLocaleString("en-IN")} to ${category}`,
    };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * Backend API: Returns list of configured categories from Settings_and_Categories Column A
 */
function getCategoriesFromSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settingsSheet = ss.getSheetByName("Settings_and_Categories");
    if (!settingsSheet) return [];
    const cats = getColumnValues(settingsSheet, "A", 2);
    return cats.filter((c) => c && String(c).trim() !== "" && !String(c).includes("TOTAL"));
  } catch (e) {
    return [];
  }
}

/**
 * Backend API: Returns configuration key-values from Settings_and_Categories Columns D & E
 */
function getConfigFromSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settingsSheet = ss.getSheetByName("Settings_and_Categories");
    if (!settingsSheet) return {};
    const keys = getColumnValues(settingsSheet, "D", 2);
    const vals = getColumnValues(settingsSheet, "E", 2);
    const configMap = {};
    for (let i = 0; i < keys.length; i++) {
      if (keys[i] && String(keys[i]).trim() !== "") {
        configMap[String(keys[i]).trim()] = vals[i];
      }
    }
    return configMap;
  } catch (e) {
    return {};
  }
}

/**
 * Backend API: Returns list of configured payment accounts/cards from Settings_and_Categories
 */
function getPaymentAccountsFromSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settingsSheet = ss.getSheetByName("Settings_and_Categories");
    if (!settingsSheet) return [];
    const accounts = getColumnValues(settingsSheet, "C", 2);
    // Filter out empty and Cash (Cash is permanently pinned in the UI segmented control)
    return accounts.filter((acc) => acc && !acc.includes("Cash"));
  } catch (e) {
    return [];
  }
}

/**
 * Backend API: Returns categorized payment accounts (Bank Account, Credit, Wallet)
 */
function getCreditCardBalancesFromSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cardsSheet = ss.getSheetByName("Credit_Cards");
    if (!cardsSheet) return {};
    const lastRow = cardsSheet.getLastRow();
    const balances = {};
    for (let r = 6; r <= Math.min(lastRow, 20); r++) {
      const name = String(cardsSheet.getRange(r, 1).getValue() || "").trim();
      if (!name || name === "TOTAL PORTFOLIO" || name.indexOf("ZONE 2") !== -1) break;
      const spend = Number(cardsSheet.getRange(r, 3).getValue()) || 0;
      balances[name] = spend;
    }
    return balances;
  } catch (e) {
    return {};
  }
}

function getCategorizedPaymentAccountsFromSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settingsSheet = ss.getSheetByName("Settings_and_Categories");
    if (!settingsSheet) return { bank_accounts: [], credit: [], wallet: [] };
    const accounts = getColumnValues(settingsSheet, "D", 2);
    const categories = getColumnValues(settingsSheet, "E", 2);
    const result = { bank_accounts: [], credit: [], wallet: [] };
    for (let i = 0; i < accounts.length; i++) {
      const acc = accounts[i];
      if (!acc) continue;
      const cat = (categories[i] || "").toLowerCase();
      if (cat.includes("credit") || acc.includes("💳")) {
        result.credit.push(acc);
      } else if (cat.includes("wallet") || acc.includes("💵") || acc.includes("📱")) {
        result.wallet.push(acc);
      } else {
        result.bank_accounts.push(acc);
      }
    }
    return result;
  } catch (e) {
    return { bank_accounts: [], credit: [], wallet: [] };
  }
}

/**
 * Backend API: Logs a credit card bill settlement from a bank account
 * Deducting from bank account, clearing credit liability, without double-counting expense envelopes!
 */
function logCreditCardBillPayment(data) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rawSheet = ss.getSheetByName("Raw_Expenses");
    if (!rawSheet) return { success: false, error: "Raw_Expenses sheet not found" };

    const amount = Number(data.amount);
    if (!amount || amount <= 0) return { success: false, error: "Invalid bill amount" };

    const bankAccount = String(data.bankAccount || "").trim();
    const creditCard = String(data.creditCard || "").trim();
    const dateStr = String(data.date || Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyy-MM-dd')).trim();
    const monthYear = dateStr.slice(0, 7);
    const timeStamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss');
    const desc = data.description || `Credit card bill payment for ${creditCard}`;
    const tags = data.tags || "#CardSettlement";

    // Row layout: Timestamp, Date, Amount, Category, Payment Mode / Bank, Description, Tags, Month_Year
    rawSheet.appendRow([
      timeStamp,
      dateStr,
      amount,
      "💳 Credit Card Bill Settlement",
      bankAccount,
      desc,
      tags,
      monthYear
    ]);

    // Mirror to Drive Vault
    try {
      syncDailyTransactionsToDriveVault();
    } catch (e) {}

    return {
      success: true,
      message: `✅ Logged ₹${amount.toLocaleString('en-IN')} bill payment for ${creditCard} from ${bankAccount}!`
    };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * UI Dialog: Shows interactive modal in Google Sheets to record a credit card bill payment
 */
function showCreditCardPaymentDialog() {
  const categorized = getCategorizedPaymentAccountsFromSheet();
  const bankOptions = categorized.bank_accounts.length > 0 
    ? categorized.bank_accounts 
    : ["🏦 HDFC Bank", "🏦 Federal Bank", "🏦 State Bank Of India", "🏦 Slice Small Finance Bank"];
  const cardOptions = categorized.credit.length > 0
    ? categorized.credit
    : ["💳 Google Pay Flex SBI Card", "💳 Amazon Pay Later"];

  const html = `
    <div style="font-family: -apple-system, sans-serif; padding: 18px; color: #1e293b;">
      <h3 style="margin-top:0; color: #0f172a; display: flex; align-items:center; gap:8px;">
        <span>💳</span> Record Credit Card Bill Payment
      </h3>
      <p style="font-size: 12px; color: #64748b; line-height: 1.4;">
        Logs the payment debited from your bank account to settle your credit card bill.
        This updates your bank outflow and clears your credit debt without double-counting your category expenses!
      </p>
      
      <div style="margin-bottom: 12px;">
        <label style="font-size: 11px; font-weight: bold; text-transform: uppercase; color: #475569;">Credit Card Being Paid</label>
        <select id="cardSelect" style="width: 100%; padding: 8px 10px; border-radius: 8px; border: 1px solid #cbd5e1; margin-top: 4px; font-size: 13px;">
          ${cardOptions.map(c => `<option value="${c}">${c}</option>`).join('')}
        </select>
      </div>

      <div style="margin-bottom: 12px;">
        <label style="font-size: 11px; font-weight: bold; text-transform: uppercase; color: #475569;">Bank Account Paying The Bill</label>
        <select id="bankSelect" style="width: 100%; padding: 8px 10px; border-radius: 8px; border: 1px solid #cbd5e1; margin-top: 4px; font-size: 13px;">
          ${bankOptions.map(b => `<option value="${b}">${b}</option>`).join('')}
        </select>
      </div>

      <div style="margin-bottom: 12px;">
        <label style="font-size: 11px; font-weight: bold; text-transform: uppercase; color: #475569;">Amount Paid (₹)</label>
        <input type="number" id="billAmount" placeholder="e.g. 5000" style="width: 100%; padding: 8px 10px; border-radius: 8px; border: 1px solid #cbd5e1; margin-top: 4px; font-size: 13px; box-sizing: border-box;" />
      </div>

      <div style="margin-bottom: 16px;">
        <label style="font-size: 11px; font-weight: bold; text-transform: uppercase; color: #475569;">Payment Date</label>
        <input type="date" id="billDate" value="${new Date().toISOString().slice(0, 10)}" style="width: 100%; padding: 8px 10px; border-radius: 8px; border: 1px solid #cbd5e1; margin-top: 4px; font-size: 13px; box-sizing: border-box;" />
      </div>

      <button onclick="submitBillPayment()" id="btnSubmit" style="width: 100%; padding: 10px; border-radius: 8px; background: #059669; color: white; border: none; font-weight: bold; font-size: 13px; cursor: pointer;">
        ⚡ Record Settlement
      </button>

      <div id="statusMsg" style="margin-top: 10px; font-size: 12px; font-weight: bold; text-align: center;"></div>

      <script>
        function submitBillPayment() {
          const amt = document.getElementById('billAmount').value;
          if (!amt || Number(amt) <= 0) {
            alert('Please enter a valid amount');
            return;
          }
          const btn = document.getElementById('btnSubmit');
          btn.disabled = true;
          btn.innerText = 'Recording...';
          const data = {
            creditCard: document.getElementById('cardSelect').value,
            bankAccount: document.getElementById('bankSelect').value,
            amount: amt,
            date: document.getElementById('billDate').value
          };
          google.script.run
            .withSuccessHandler(function(res) {
              if (res.success) {
                document.getElementById('statusMsg').style.color = '#059669';
                document.getElementById('statusMsg').innerText = res.message;
                setTimeout(function() { google.script.host.close(); }, 1500);
              } else {
                document.getElementById('statusMsg').style.color = '#e11d48';
                document.getElementById('statusMsg').innerText = res.error;
                btn.disabled = false;
                btn.innerText = '⚡ Record Settlement';
              }
            })
            .withFailureHandler(function(err) {
              document.getElementById('statusMsg').style.color = '#e11d48';
              document.getElementById('statusMsg').innerText = err.toString();
              btn.disabled = false;
              btn.innerText = '⚡ Record Settlement';
            })
            .logCreditCardBillPayment(data);
        }
      </script>
    </div>
  `;

  const htmlOutput = HtmlService.createHtmlOutput(html)
    .setWidth(400)
    .setHeight(420);
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, 'Record Bill Settlement');
}

/**
 * Backend API: Adds a new card or bank account to Settings_and_Categories Column C & updates Dashboard
 */
function addPaymentAccountToSheet(accountName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settingsSheet = ss.getSheetByName("Settings_and_Categories");
    if (!settingsSheet)
      return { success: false, error: "Settings sheet not found" };

    const name = String(accountName).trim();
    if (!name) return { success: false, error: "Empty account name" };

    const accounts = getColumnValues(settingsSheet, "C", 2);
    const cleanNew = name
      .toLowerCase()
      .replace(/^[🏦💳]\s*/, "")
      .trim();
    const exists = accounts.some(
      (a) =>
        a
          .toLowerCase()
          .replace(/^[🏦💳]\s*/, "")
          .trim() === cleanNew,
    );
    if (exists) {
      return { success: false, error: "Account already exists" };
    }

    // Insert new account before Cash if Cash exists, otherwise append
    const cashIndex = accounts.findIndex((a) => a.includes("Cash"));
    let newAccountsList = accounts.slice();
    if (cashIndex !== -1) {
      newAccountsList.splice(cashIndex, 0, name);
    } else {
      newAccountsList.push(name);
      newAccountsList.push("💵 Cash");
    }

    // Write back to Settings_and_Categories Column C
    const startRow = 2;
    for (let i = 0; i < newAccountsList.length; i++) {
      settingsSheet.getRange(startRow + i, 3).setValue(newAccountsList[i]);
    }

    // Auto-reflect in Dashboard Section 3
    updateDashboardPaymentAccounts(newAccountsList);

    return {
      success: true,
      accounts: newAccountsList.filter((a) => !a.includes("Cash")),
    };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * Backend API: Removes an account from Settings_and_Categories Column C & updates Dashboard
 */
function removePaymentAccountFromSheet(accountName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settingsSheet = ss.getSheetByName("Settings_and_Categories");
    if (!settingsSheet)
      return { success: false, error: "Settings sheet not found" };

    const name = String(accountName).trim();
    const accounts = getColumnValues(settingsSheet, "C", 2);
    const cleanRemove = name
      .toLowerCase()
      .replace(/^[🏦💳]\s*/, "")
      .trim();

    const filtered = accounts.filter(
      (a) =>
        a
          .toLowerCase()
          .replace(/^[🏦💳]\s*/, "")
          .trim() !== cleanRemove,
    );

    // Clear column C from row 2 down
    const lastRow = Math.max(settingsSheet.getLastRow(), 20);
    settingsSheet.getRange(2, 3, lastRow - 1, 1).clearContent();

    // Write back filtered list
    for (let i = 0; i < filtered.length; i++) {
      settingsSheet.getRange(2 + i, 3).setValue(filtered[i]);
    }

    // Auto-reflect in Dashboard Section 3
    updateDashboardPaymentAccounts(filtered);

    return {
      success: true,
      accounts: filtered.filter((a) => !a.includes("Cash")),
    };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * Updates Dashboard rows M11:Q17 with the current payment accounts list
 */
function updateDashboardPaymentAccounts(accountsList) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashSheet = ss.getSheetByName("Dashboard");
    if (!dashSheet) return;

    for (let i = 0; i < accountsList.length && i < 7; i++) {
      const row = 11 + i;
      dashSheet.getRange("M" + row).setValue(accountsList[i]);
      dashSheet
        .getRange("N" + row)
        .setFormula(
          "=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, M" +
            row +
            ', Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))',
        );
      dashSheet
        .getRange("O" + row)
        .setFormula("=IF($A$6>0, N" + row + "/$A$6, 0)");
      dashSheet
        .getRange("P" + row)
        .setFormula(
          "=COUNTIFS(Raw_Expenses!$E:$E, M" +
            row +
            ', Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))',
        );
      dashSheet
        .getRange("Q" + row)
        .setFormula("=IF(P" + row + ">0, N" + row + "/P" + row + ", 0)");
      dashSheet.getRange("N" + row).setNumberFormat('"₹"#,##,##0.00');
      dashSheet.getRange("O" + row).setNumberFormat("0.0%");
      dashSheet.getRange("P" + row).setNumberFormat("#,##0");
      dashSheet.getRange("Q" + row).setNumberFormat('"₹"#,##,##0.00');
    }

    // Clean clear unused rows between accounts list and Row 18
    if (accountsList.length < 7) {
      for (let r = 11 + accountsList.length; r <= 17; r++) {
        dashSheet.getRange("M" + r + ":Q" + r).clearContent();
      }
    }
  } catch (e) {}
}

/**
 * ==============================================================================
 * GOOGLE DRIVE IMMUTABLE JSONL VAULT ENGINE
 * ==============================================================================
 * Automatically mirrors every transaction as an immutable JSON line in Drive:
 * Path: Google Drive -> Expenso_Vault -> expenso_master_transactions.jsonl
 * Also stores card configuration metadata in expenso_cards_config.json
 * This completely decouples raw transaction data from spreadsheet formatting.
 */
function getOrCreateVaultFolder() {
  const folderName = "Expenso_Vault";
  const folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(folderName);
}

function appendTransactionToDriveVault(txRecord) {
  try {
    const folder = getOrCreateVaultFolder();
    const fileName = "expenso_master_transactions.jsonl";
    const files = folder.getFilesByName(fileName);
    const jsonLine = JSON.stringify(txRecord) + "\n";
    if (files.hasNext()) {
      const file = files.next();
      const existing = file.getBlob().getDataAsString("UTF-8");
      file.setContent(existing + jsonLine);
    } else {
      folder.createFile(fileName, jsonLine, MimeType.PLAIN_TEXT);
    }
  } catch (e) {
    Logger.log("Drive Vault Append Notice: " + e.toString());
  }
}

/**
 * Daily Incremental Sync Engine:
 * Reads all transactions in Raw_Expenses, checks against Expenso_Vault/expenso_master_transactions.jsonl in Drive,
 * and appends ONLY transactions that are not already present in the Drive JSONL file.
 * Runs automatically every day at 11:00 PM via time-driven trigger, or manually anytime.
 */
function syncDailyTransactionsToDriveVault() {
  let ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {}

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rawSheet = ss.getSheetByName('Raw_Expenses');
    if (!rawSheet || rawSheet.getLastRow() < 2) {
      Logger.log('Drive Vault Sync: No transactions found in Raw_Expenses.');
      if (ui) ui.alert('Drive Vault Sync', 'No transactions found in Raw_Expenses to sync.', ui.ButtonSet.OK);
      return { success: true, appended: 0, total: 0 };
    }

    const folder = getOrCreateVaultFolder();
    const fileName = 'expenso_master_transactions.jsonl';
    const files = folder.getFilesByName(fileName);

    let existingContent = '';
    const existingSignatures = new Set();
    let existingFile = null;

    if (files.hasNext()) {
      existingFile = files.next();
      existingContent = existingFile.getBlob().getDataAsString('UTF-8');
      const lines = existingContent.split('\n');
      for (let i = 0; i < lines.length; i++) {
        const line = lines[i].trim();
        if (!line) continue;
        try {
          const parsed = JSON.parse(line);
          existingSignatures.add(makeTxSignature(parsed));
        } catch (parseErr) {}
      }
    }

    // Read sheet transactions (Columns A to H: 8 columns)
    const lastRow = rawSheet.getLastRow();
    const data = rawSheet.getRange(2, 1, lastRow - 1, 8).getValues();

    const missingLines = [];
    for (let r = 0; r < data.length; r++) {
      const row = data[r];
      const timeStampStr = row[0] ? (row[0] instanceof Date ? Utilities.formatDate(row[0], Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss') : String(row[0]).trim()) : '';
      const dateStr = row[1] ? (row[1] instanceof Date ? Utilities.formatDate(row[1], Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyy-MM-dd') : String(row[1]).trim()) : '';
      const amountVal = Number(row[2]) || 0;
      const categoryStr = row[3] ? String(row[3]).trim() : '';
      const accountStr = row[4] ? String(row[4]).trim() : '';
      const descStr = row[5] ? String(row[5]).trim() : '';
      const tagsStr = row[6] ? String(row[6]).trim() : '';
      const monthYearStr = row[7] ? String(row[7]).trim() : '';

      const txRecord = {
        'Submission Time Stamp': timeStampStr,
        'Date': dateStr,
        'Amount (₹)': amountVal,
        'Category': categoryStr,
        'Payment Mode / Bank': accountStr,
        'Description': descStr,
        'Tags': tagsStr,
        'Month_Year': monthYearStr
      };

      const sig = makeTxSignature(txRecord);
      if (!existingSignatures.has(sig)) {
        missingLines.push(JSON.stringify(txRecord));
        existingSignatures.add(sig); // Prevent duplicate append within the same batch
      }
    }

    if (missingLines.length > 0) {
      const newContentToAppend = missingLines.join('\n') + '\n';
      if (existingFile) {
        const separator = (existingContent.length > 0 && !existingContent.endsWith('\n')) ? '\n' : '';
        existingFile.setContent(existingContent + separator + newContentToAppend);
      } else {
        folder.createFile(fileName, newContentToAppend, MimeType.PLAIN_TEXT);
      }
      Logger.log(`Drive Vault Sync: Appended ${missingLines.length} new transactions to ${fileName}.`);
    } else {
      if (!existingFile) {
        folder.createFile(fileName, '', MimeType.PLAIN_TEXT);
      }
      Logger.log(`Drive Vault Sync: All ${data.length} transactions already present in ${fileName}. Zero missing.`);
    }

    // Also sync card metadata
    syncCardsConfigToDriveVault();

    const totalInVault = existingSignatures.size;
    const msg = missingLines.length > 0
      ? `✅ Synced ${missingLines.length} new transaction(s) to Google Drive Vault. Total in vault: ${totalInVault}.`
      : `✅ Google Drive Vault is fully up to date! All ${totalInVault} transactions are present.`;

    if (ui) {
      ui.alert('Drive Vault Sync', msg, ui.ButtonSet.OK);
    }

    return { success: true, appended: missingLines.length, total: totalInVault };
  } catch (err) {
    Logger.log('Drive Vault Sync Error: ' + err.toString());
    if (ui) {
      ui.alert('Drive Vault Sync Error', err.toString(), ui.ButtonSet.OK);
    }
    return { success: false, error: err.toString() };
  }
}

/**
 * Creates a unique signature string for deduplication
 */
function makeTxSignature(tx) {
  const ts = String(tx['Submission Time Stamp'] || '').trim();
  const dt = String(tx['Date'] || '').trim();
  const amt = Number(tx['Amount (₹)']) || 0;
  const cat = String(tx['Category'] || '').trim();
  const acc = String(tx['Payment Mode / Bank'] || '').trim();
  const desc = String(tx['Description'] || '').trim();
  return `${ts}|${dt}|${amt}|${cat}|${acc}|${desc}`;
}

/**
 * Syncs credit card metadata from Credit_Cards sheet to Google Drive expenso_cards_config.json
 */
function syncCardsConfigToDriveVault() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cardsSheet = ss.getSheetByName('Credit_Cards');
    const folder = getOrCreateVaultFolder();
    const fileName = 'expenso_cards_config.json';
    const cards = [];

    if (cardsSheet && cardsSheet.getLastRow() >= 6) {
      const lastR = cardsSheet.getLastRow();
      for (let r = 6; r <= lastR; r++) {
        const name = cardsSheet.getRange(r, 1).getValue();
        if (!name || String(name).startsWith('TOTAL') || String(name).startsWith('🎯') || String(name).startsWith('📜') || String(name).startsWith('📊')) break;
        const limit = Number(cardsSheet.getRange(r, 2).getValue()) || 50000;
        const stmtRaw = String(cardsSheet.getRange(r, 9).getValue());
        const dueRaw = String(cardsSheet.getRange(r, 10).getValue());
        const stmtMatch = stmtRaw.match(/\d+/);
        const dueMatch = dueRaw.match(/\d+/);
        const stmtDay = stmtMatch ? parseInt(stmtMatch[0], 10) : 15;
        const dueDay = dueMatch ? parseInt(dueMatch[0], 10) : 5;
        cards.push({ name: String(name), creditLimit: limit, statementDay: stmtDay, dueDay: dueDay });
      }
    }

    const payload = JSON.stringify({ cards: cards, lastSynced: new Date().toISOString() }, null, 2);
    const existing = folder.getFilesByName(fileName);
    if (existing.hasNext()) {
      existing.next().setContent(payload);
    } else {
      folder.createFile(fileName, payload, MimeType.PLAIN_TEXT);
    }
    Logger.log(`Cards Config Sync: Saved ${cards.length} card(s) to ${fileName}.`);
  } catch (err) {
    Logger.log('syncCardsConfig notice: ' + err.toString());
  }
}

/**
 * Backwards-compatible alias for manual full backup
 */
function backupAllDataToDriveVault() {
  return syncDailyTransactionsToDriveVault();
}

/**
 * Sets an automated time-driven trigger to run syncDailyTransactionsToDriveVault()
 * every day at 11:00 PM (23:00)
 */
function setupDailyVaultSyncTrigger() {
  let ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {}

  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'syncDailyTransactionsToDriveVault') {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }

    ScriptApp.newTrigger('syncDailyTransactionsToDriveVault')
      .timeBased()
      .everyDays(1)
      .atHour(23)
      .create();

    // Immediately run a sync so user doesn't have an empty vault right now
    const syncRes = syncDailyTransactionsToDriveVault();

    const logMsg = `Daily Drive Vault trigger scheduled for 11:00 PM every night. Initial sync: ${syncRes.appended} transaction(s) appended. Total in vault: ${syncRes.total}.`;
    Logger.log(logMsg);

    if (ui) {
      ui.alert(
        '✅ Daily Vault Sync Configured',
        `Automated trigger set to sync transactions to Google Drive Vault every night at 11:00 PM.\n\nInitial sync: ${syncRes.appended} new transaction(s) saved to Expenso_Vault/expenso_master_transactions.jsonl! Total in vault: ${syncRes.total}.`,
        ui.ButtonSet.OK
      );
    }
    return { success: true, trigger: 'Daily 11:00 PM', sync: syncRes };
  } catch (err) {
    Logger.log('Daily trigger setup error: ' + err.toString());
    if (ui) {
      ui.alert('Setup Error', err.toString(), ui.ButtonSet.OK);
    }
    return { success: false, error: err.toString() };
  }
}

/**
 * One-click unified trigger & reminder setup (idempotent — skips if already done):
 * 1. Daily 11:00 PM Drive Vault Sync trigger
 * 2. Monthly 1st 8:00 AM Credit Card Calendar Reminders trigger
 * 3. Current month's Credit Card Calendar Reminders
 */
function setupAllAutomatedTriggers() {
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}

  const triggers = ScriptApp.getProjectTriggers();
  const hasDailySync = triggers.some(t => t.getHandlerFunction() === 'syncDailyTransactionsToDriveVault');
  const hasMonthlyTrigger = triggers.some(t => t.getHandlerFunction() === 'scheduleCreditCardReminders');

  const summary = [];

  // 1. Daily Drive Vault Sync (11:00 PM)
  if (hasDailySync) {
    summary.push('• Daily Drive Sync (11:00 PM): ⏭️ Already active (skipped)');
  } else {
    ScriptApp.newTrigger('syncDailyTransactionsToDriveVault')
      .timeBased()
      .everyDays(1)
      .atHour(23)
      .create();
    summary.push('• Daily Drive Sync (11:00 PM): ✅ Created');
  }

  // 2. Monthly Calendar Reminder Trigger (1st of every month at 8:00 AM)
  if (hasMonthlyTrigger) {
    summary.push('• Monthly Reminder Trigger (1st @ 8 AM): ⏭️ Already active (skipped)');
  } else {
    ScriptApp.newTrigger('scheduleCreditCardReminders')
      .timeBased()
      .onMonthDay(1)
      .atHour(8)
      .create();
    summary.push('• Monthly Reminder Trigger (1st @ 8 AM): ✅ Created');
  }

  // 3. Current Month Credit Card Bill Reminders
  const props = PropertiesService.getScriptProperties();
  const currentMonthKey = 'EXPENSO_REMINDERS_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyy-MM');
  if (props.getProperty(currentMonthKey) === 'done') {
    summary.push('• This Month Credit Card Reminders: ⏭️ Already scheduled (skipped)');
  } else {
    try {
      scheduleCreditCardReminders();
      props.setProperty(currentMonthKey, 'done');
      summary.push('• This Month Credit Card Reminders: ✅ Scheduled');
    } catch (err) {
      summary.push('• This Month Credit Card Reminders: ⚠️ ' + err.toString());
    }
  }

  if (ui) {
    ui.alert(
      '⚡ Automated Triggers & Reminders',
      summary.join('\n'),
      ui.ButtonSet.OK
    );
  }
  return { success: true, summary: summary };
}

function rebuildSheetFromVault() {
  let ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {
    // Running from editor directly
  }

  if (ui) {
    const response = ui.alert(
      "🔄 Rebuild Sheet from Drive JSONL Vault",
      "This will read the immutable transactions from Expenso_Vault/expenso_master_transactions.jsonl and restore them into Raw_Expenses. Continue?",
      ui.ButtonSet.YES_NO,
    );
    if (response !== ui.Button.YES) return;
  }

  try {
    const folder = getOrCreateVaultFolder();
    const files = folder.getFilesByName("expenso_master_transactions.jsonl");
    if (!files.hasNext()) {
      Logger.log("Vault Not Found: Could not find expenso_master_transactions.jsonl in Expenso_Vault folder.");
      if (ui) {
        ui.alert(
          "Vault Not Found",
          "Could not find expenso_master_transactions.jsonl in Expenso_Vault folder on Google Drive.",
          ui.ButtonSet.OK,
        );
      }
      return;
    }

    const content = files.next().getBlob().getDataAsString("UTF-8");
    const lines = content.split("\n").filter((l) => l.trim().length > 0);
    if (lines.length === 0) {
      Logger.log("Vault Empty: The JSONL ledger file is empty.");
      if (ui) {
        ui.alert(
          "Vault Empty",
          "The JSONL ledger file is empty.",
          ui.ButtonSet.OK,
        );
      }
      return;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let rawSheet = ss.getSheetByName("Raw_Expenses");
    if (!rawSheet) {
      rawSheet = ss.insertSheet("Raw_Expenses");
    }

    const headers = [
      "Submission Time Stamp",
      "Date",
      "Amount (₹)",
      "Category",
      "Payment Mode / Bank",
      "Description",
      "Tags",
      "Month_Year",
    ];
    rawSheet.getRange(1, 1, 1, headers.length).setValues([headers]);

    if (rawSheet.getLastRow() > 1) {
      rawSheet.getRange(2, 1, rawSheet.getLastRow() - 1, 8).clearContent();
    }

    const rowsToInsert = [];
    lines.forEach((line) => {
      try {
        const item = JSON.parse(line);
        const dt = String(item["Date"] || item.txDate || "").trim();
        const dtStr = dt.length >= 10 ? dt.substring(0, 10) : dt;
        const myStr = dtStr.length >= 7 ? dtStr.substring(0, 7) : (String(item["Month_Year"] || "").trim().substring(0, 7));
        rowsToInsert.push([
          item["Submission Time Stamp"] || item.timestamp || "",
          dtStr,
          Number(item["Amount (₹)"] || item.amount || 0),
          item["Category"] || item.category || "",
          item["Payment Mode / Bank"] || item.account || "",
          item["Description"] || item.description || "",
          item["Tags"] || item.tags || "",
          myStr,
        ]);
      } catch (err) {}
    });

    if (rowsToInsert.length > 0) {
      rawSheet.getRange(2, 1, rowsToInsert.length, 8).setValues(rowsToInsert);
      // Format Column B as Date (yyyy-mm-dd)
      rawSheet.getRange(2, 2, rowsToInsert.length, 1).setNumberFormat('yyyy-mm-dd');
      // Format Column C as Currency (₹)
      rawSheet.getRange(2, 3, rowsToInsert.length, 1).setNumberFormat('"₹"#,##,##0.00');
      // Format Column H as Plain Text (@) so it never converts to a Date timestamp
      rawSheet.getRange(2, 8, rowsToInsert.length, 1).setNumberFormat('@');
      fixMonthYearAlignment();
    }

    Logger.log(`Rebuild Complete: Successfully restored ${rowsToInsert.length} transactions from Google Drive vault.`);
    if (ui) {
      ui.alert(
        "✅ Rebuild Complete",
        `Successfully restored ${rowsToInsert.length} transactions from the Google Drive immutable JSONL ledger. All Dashboard & Budget formulas are active!`,
        ui.ButtonSet.OK,
      );
    }
  } catch (err) {
    Logger.log("Rebuild failed: " + err.toString());
    if (ui) {
      ui.alert("Error", "Rebuild failed: " + err.toString(), ui.ButtonSet.OK);
    }
  }
}

/**
 * Aligns Month_Year in Column H of Raw_Expenses to "YYYY-MM" (e.g. "2026-11")
 * based on the Expense Date in Column B. This ensures all SUMIFS formulas across
 * Dashboard and Monthly_Matrix compute with 100% precision.
 */
function fixMonthYearAlignment() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName('Raw_Expenses');
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}

  if (!rawSheet || rawSheet.getLastRow() < 2) {
    Logger.log('fixMonthYearAlignment: No rows to align.');
    if (ui) ui.alert('Align Notice', 'No transaction rows found to align.', ui.ButtonSet.OK);
    return;
  }

  const lastRow = rawSheet.getLastRow();
  const numRows = lastRow - 1;
  const dateVals = rawSheet.getRange(2, 2, numRows, 1).getValues();
  const myVals = [];

  for (let i = 0; i < dateVals.length; i++) {
    const d = dateVals[i][0];
    let s = '';
    if (d instanceof Date) {
      s = Utilities.formatDate(d, Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyy-MM');
    } else if (typeof d === 'string' && d.trim().length >= 7) {
      s = d.trim().substring(0, 7);
    }
    if (!s || s.length < 7) {
      s = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyy-MM');
    }
    myVals.push([s]);
  }

  rawSheet.getRange(2, 8, numRows, 1).setNumberFormat('@').setValues(myVals);
  SpreadsheetApp.flush();

  Logger.log(`Successfully aligned Month_Year to YYYY-MM for all ${numRows} rows.`);
  if (ui) {
    ui.alert(
      '✅ Sheet Intelligence Aligned',
      `Successfully aligned Month_Year for all ${numRows} transactions!\n\nAll Dashboard KPI cards, Category Budgets, and Monthly Matrix columns are now active and calculating.`,
      ui.ButtonSet.OK
    );
  }
}

/**
 * ==============================================================================
 * GOOGLE CALENDAR AUTOMATED REMINDER ENGINE (Option A - Zero Cost Native)
 * ==============================================================================
 * 1. Cleans up past Expenso calendar reminders from previous months
 * 2. Schedules Mid-Cycle Pre-Payment Reminders (3 days before statement date)
 * 3. Schedules Final Bill Due Reminders (3 days before due date)
 * 4. Adds native 24-hr advance popup alert notifications
 */
function scheduleCreditCardReminders() {
  const cal = CalendarApp.getDefaultCalendar();
  const now = new Date();
  const year = now.getFullYear();
  const month = now.getMonth();

  // 1. Clean up past Expenso reminders within past 60 days
  const pastStartDate = new Date(year, month - 2, 1);
  const pastEvents = cal.getEvents(pastStartDate, now);
  let cleanedCount = 0;
  for (let i = 0; i < pastEvents.length; i++) {
    const title = pastEvents[i].getTitle();
    if (title && title.indexOf("[Expenso Remind]") !== -1) {
      pastEvents[i].deleteEvent();
      cleanedCount++;
    }
  }

  // 2. Fetch registered cards from Credit_Cards sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cardsSheet = ss.getSheetByName("Credit_Cards");
  let cards = [];
  if (cardsSheet && cardsSheet.getLastRow() >= 6) {
    const lastR = cardsSheet.getLastRow();
    for (let r = 6; r <= lastR; r++) {
      const name = cardsSheet.getRange(r, 1).getValue();
      if (
        !name ||
        String(name).startsWith("TOTAL") ||
        String(name).startsWith("🎯") ||
        String(name).startsWith("📜")
      )
        break;
      const limit = Number(cardsSheet.getRange(r, 2).getValue()) || 50000;
      const stmtRaw = String(cardsSheet.getRange(r, 9).getValue());
      const dueRaw = String(cardsSheet.getRange(r, 10).getValue());
      const stmtMatch = stmtRaw.match(/\d+/);
      const dueMatch = dueRaw.match(/\d+/);
      const stmtDay = stmtMatch ? parseInt(stmtMatch[0], 10) : 15;
      const dueDay = dueMatch ? parseInt(dueMatch[0], 10) : 5;
      cards.push({
        name: String(name),
        creditLimit: limit,
        statementDay: stmtDay,
        dueDay: dueDay,
      });
    }
  }

  if (cards.length === 0) {
    Logger.log(
      "No credit cards found in Credit_Cards sheet to schedule reminders.",
    );
    return {
      cleaned: cleanedCount,
      scheduled: 0,
      message: "No credit cards registered yet.",
    };
  }

  // 3. Schedule current month reminders
  let scheduledCount = 0;
  for (let j = 0; j < cards.length; j++) {
    const card = cards[j];

    // Mid-cycle reminder (3 days before statement date)
    const midCycleDay = card.statementDay > 3 ? card.statementDay - 3 : 28;
    const midCycleDate = new Date(year, month, midCycleDay, 9, 0, 0);
    const midCycleEnd = new Date(year, month, midCycleDay, 9, 30, 0);
    const midTitle = `💳 [Expenso Remind] Mid-Cycle Payment: ${card.name}`;
    const midDesc = `CIBIL Score Hack: Pre-pay your active balance today so your reported Credit Utilization Ratio (CUR) stays under 15% when statement generates on the ${card.statementDay}th.`;

    const midEvent = cal.createEvent(midTitle, midCycleDate, midCycleEnd, {
      description: midDesc,
    });
    midEvent.addPopupReminder(1440);
    midEvent.addEmailReminder(1440);
    scheduledCount++;

    // Final due reminder (3 days before due date)
    const finalPayDay = Math.max(1, card.dueDay - 3);
    const finalDate = new Date(year, month, finalPayDay, 9, 0, 0);
    const finalEnd = new Date(year, month, finalPayDay, 9, 30, 0);
    const finalTitle = `🚨 [Expenso Remind] Final Bill Due: ${card.name}`;
    const finalDesc = `Zero-Interest Settlement: Pay 100% of your billed statement balance today (Due on ${card.dueDay}th). Never pay just minimum due!`;

    const finalEvent = cal.createEvent(finalTitle, finalDate, finalEnd, {
      description: finalDesc,
    });
    finalEvent.addPopupReminder(1440);
    finalEvent.addEmailReminder(1440);
    scheduledCount++;
  }

  return { cleaned: cleanedCount, scheduled: scheduledCount };
}

function setupMonthlyCalendarTrigger() {
  let ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {
    // Running from Apps Script editor directly without attached spreadsheet UI
  }

  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === "scheduleCreditCardReminders") {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }

    ScriptApp.newTrigger("scheduleCreditCardReminders")
      .timeBased()
      .onMonthDay(1)
      .atHour(8)
      .create();

    const result = scheduleCreditCardReminders();

    Logger.log(
      `Automated trigger set for 1st of every month at 8:00 AM. Purged ${result.cleaned} past reminder(s) and scheduled ${result.scheduled} new reminder(s).`,
    );

    if (ui) {
      ui.alert(
        "✅ Monthly Calendar Reminders Configured",
        `Automated trigger set for 1st of every month at 8:00 AM.\n\nCurrent month: Purged ${result.cleaned} past reminder(s) and scheduled ${result.scheduled} new reminder(s) on your Google Calendar with 24-hr advance alerts!`,
        ui.ButtonSet.OK,
      );
    }
  } catch (err) {
    Logger.log("Calendar trigger setup notice: " + err.toString());
    if (ui) {
      ui.alert(
        "Setup Notice",
        "Calendar trigger setup notice: " + err.toString(),
        ui.ButtonSet.OK,
      );
    }
  }
}

/**
 * Generates the complete HTML/CSS/JS for the Bespoke FinTech Mobile Web App
 */
function getFintechAppHtml() {
  return `
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
  <title>Expenso — The Expense Tracker</title>
  <link rel="icon" type="image/svg+xml" href="assets/expenso_app_icon.svg">
  <link rel="alternate icon" type="image/png" href="assets/expenso_app_icon.png">
  <link rel="apple-touch-icon" href="assets/expenso_app_icon.png">
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet">
  <style>
    * { font-family: 'Plus Jakarta Sans', -apple-system, sans-serif; -webkit-tap-highlight-color: transparent; }
    body { background-color: #090d16; color: #f8fafc; }
    .glass-card { background: rgba(18, 24, 38, 0.85); backdrop-filter: blur(12px); border: 1px solid rgba(255, 255, 255, 0.08); }
    .chip-btn { transition: all 0.15s ease; border: 1px solid rgba(255, 255, 255, 0.1); background: #131c2e; }
    .chip-btn:active { transform: scale(0.96); }
    .chip-selected { background: #059669 !important; border-color: #10b981 !important; color: #ffffff !important; box-shadow: 0 0 15px rgba(16, 185, 129, 0.4); }
    .account-selected { background: #2563eb !important; border-color: #3b82f6 !important; color: #ffffff !important; box-shadow: 0 0 15px rgba(59, 130, 246, 0.4); }
    ::-webkit-scrollbar { width: 5px; height: 5px; }
    ::-webkit-scrollbar-track { background: rgba(15, 23, 42, 0.4); border-radius: 9999px; }
    ::-webkit-scrollbar-thumb { background: rgba(71, 85, 105, 0.7); border-radius: 9999px; }
    ::-webkit-scrollbar-thumb:hover { background: rgba(16, 185, 129, 0.6); }
    
    /* 2D Liquid Glass Calendar */
    .cal-cell {
      aspect-ratio: 1;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      border-radius: 10px;
      cursor: pointer;
      font-size: 12px;
      font-weight: 600;
      transition: all 0.15s cubic-bezier(0.4, 0, 0.2, 1);
      position: relative;
    }
    .cal-cell:active { transform: scale(0.92); }
    .cal-cell-today {
      border: 1.5px solid #10b981 !important;
      color: #10b981 !important;
      font-weight: 800;
    }
    .cal-cell-selected {
      background: linear-gradient(135deg, #10b981 0%, #059669 100%) !important;
      color: #ffffff !important;
      font-weight: 800 !important;
      border-color: #10b981 !important;
      box-shadow: 0 0 16px rgba(16, 185, 129, 0.6) !important;
      transform: translateY(-1px);
    }
    .cal-cell-empty { pointer-events: none; opacity: 0; }

    /* Validation & Alert Animations */
    @keyframes shake {
      0%, 100% { transform: translateX(0); }
      15%, 45%, 75% { transform: translateX(-6px); }
      30%, 60%, 90% { transform: translateX(6px); }
    }
    .shake {
      animation: shake 0.4s cubic-bezier(0.36, 0.07, 0.19, 0.97) both;
    }
    .field-error {
      border: 1.5px solid #f43f5e !important;
      box-shadow: 0 0 22px rgba(244, 63, 94, 0.5), inset 0 0 12px rgba(244, 63, 94, 0.15) !important;
      background: rgba(244, 63, 94, 0.04) !important;
    }

    /* Floating Alert HUD Animation */
    #alertHud {
      transition: transform 0.4s cubic-bezier(0.16, 1, 0.3, 1), opacity 0.3s ease;
    }
    #alertHud.hud-visible {
      transform: translateY(0) scale(1);
      opacity: 1;
      pointer-events: auto;
    }
    #alertHud.hud-hidden {
      transform: translateY(-130%) scale(0.95);
      opacity: 0;
      pointer-events: none;
    }
  </style>
</head>
<body class="min-h-screen flex flex-col items-center p-4 pb-12 max-w-md mx-auto relative">

  <!-- Floating FinTech Dynamic Island Alert HUD -->
  <div id="alertHud" class="hud-hidden fixed top-3 left-3 right-3 max-w-md mx-auto z-50">
    <div id="alertHudCard" class="rounded-2xl p-3.5 bg-slate-900/95 backdrop-blur-2xl border border-slate-700/80 shadow-2xl shadow-black/90 flex items-start gap-3 relative overflow-hidden cursor-pointer" onclick="handleHudClick()">
      <!-- Ambient Glow Orb -->
      <div id="alertHudGlow" class="absolute -top-10 -left-10 w-28 h-28 rounded-full bg-rose-500/20 blur-2xl pointer-events-none transition-all duration-500"></div>

      <!-- Icon Pill -->
      <div id="alertHudIconWrap" class="w-9 h-9 rounded-xl flex items-center justify-center shrink-0 text-base shadow-inner bg-rose-500/20 border border-rose-500/40 text-rose-300 mt-0.5">
        <span id="alertHudIcon">⚠️</span>
      </div>

      <!-- Content -->
      <div class="flex-1 min-w-0 pr-6">
        <div class="flex items-center gap-1.5">
          <span id="alertHudBadge" class="text-[9px] font-black uppercase tracking-widest px-2 py-0.5 rounded-md bg-rose-500/20 text-rose-300 border border-rose-500/40">ACTION REQUIRED</span>
          <span class="text-[10px] text-slate-500 font-bold">•</span>
          <span id="alertHudHint" class="text-[10px] text-slate-400 font-semibold">Tap to fix</span>
        </div>
        <div id="alertHudTitle" class="text-xs font-black text-white mt-1 leading-snug">Missing Expense Amount</div>
        <div id="alertHudMsg" class="text-[11px] font-medium text-slate-300 mt-0.5 leading-snug">Please enter a valid expense amount greater than 0.</div>
      </div>

      <!-- Close Button -->
      <button type="button" onclick="event.stopPropagation(); hideAlertHud();" class="absolute top-2.5 right-2.5 w-6 h-6 rounded-lg bg-slate-800/80 hover:bg-slate-700 text-slate-400 hover:text-white flex items-center justify-center text-xs transition-all active:scale-90">
        ✕
      </button>

      <!-- Auto-dismiss Progress Countdown Line -->
      <div class="absolute bottom-0 left-0 right-0 h-1 bg-slate-800/70">
        <div id="alertHudProgress" class="h-full bg-rose-500 transition-all duration-0 ease-linear w-full"></div>
      </div>
    </div>
  </div>

  <!-- High-End FinTech Success Receipt Pop-Up Modal -->
  <div id="successModal" onclick="if(event.target === this) closeSuccessModal()" class="hidden fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/80 backdrop-blur-xl transition-all duration-300 opacity-0 pointer-events-none">
    <div id="successCard" class="relative w-full max-w-sm rounded-3xl bg-[#0e1626] border border-emerald-500/30 p-6 text-center shadow-2xl shadow-emerald-950/80 transform scale-95 transition-all duration-300 overflow-hidden">
      
      <!-- Ambient Emerald Glow Orbs -->
      <div class="absolute -top-16 -left-16 w-36 h-36 rounded-full bg-emerald-500/20 blur-3xl pointer-events-none"></div>
      <div class="absolute -bottom-16 -right-16 w-36 h-36 rounded-full bg-teal-500/20 blur-3xl pointer-events-none"></div>

      <!-- Quick Close Button -->
      <button type="button" onclick="closeSuccessModal()" class="absolute top-4 right-4 w-7 h-7 rounded-full bg-slate-800/80 hover:bg-slate-700 text-slate-400 hover:text-white flex items-center justify-center text-xs transition-all active:scale-90">
        ✕
      </button>

      <!-- Animated Success Checkmark Ring with Glow -->
      <div class="mx-auto w-16 h-16 rounded-3xl bg-emerald-500/15 border border-emerald-500/40 p-1.5 shadow-xl shadow-emerald-500/25 flex items-center justify-center mb-3">
        <div class="w-full h-full bg-gradient-to-tr from-emerald-600 to-teal-500 rounded-2xl flex items-center justify-center shadow-lg shadow-emerald-600/40">
          <svg class="w-8 h-8 text-white animate-pulse" fill="none" stroke="currentColor" stroke-width="3" viewBox="0 0 24 24">
            <path stroke-linecap="round" stroke-linejoin="round" d="M4.5 12.75l6 6 9-13.5"></path>
          </svg>
        </div>
      </div>

      <!-- Badge & Title -->
      <div class="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-emerald-500/10 border border-emerald-500/30 text-emerald-400 text-[10px] font-extrabold uppercase tracking-widest mb-1">
        <svg class="w-3 h-3 text-emerald-400 shrink-0" fill="none" stroke="currentColor" stroke-width="2.5" viewBox="0 0 24 24">
          <path stroke-linecap="round" stroke-linejoin="round" d="M9 12.75L11.25 15 15 9.75M21 12a9 9 0 11-18 0 9 9 0 0118 0z"></path>
        </svg>
        <span>EXPENSE RECORDED</span>
      </div>
      <h3 class="text-sm font-bold text-slate-300">Successfully Saved to Sheet</h3>

      <!-- Hero Recorded Amount Card -->
      <div class="my-4 py-3 px-4 rounded-2xl bg-gradient-to-b from-slate-900 to-[#10192e] border border-slate-800/90 shadow-inner flex items-center justify-between">
        <div class="text-left">
          <div class="text-[10px] font-extrabold uppercase tracking-widest text-slate-400 flex items-center gap-1.5">
            <span>DEBIT AMOUNT</span>
            <span class="w-1.5 h-1.5 rounded-full bg-emerald-400 animate-pulse"></span>
          </div>
          <div class="text-xs text-slate-500 font-semibold mt-0.5">Recorded Outflow</div>
        </div>
        <div class="flex items-center gap-1.5">
          <div class="w-7 h-7 rounded-xl bg-emerald-500/20 border border-emerald-500/30 flex items-center justify-center text-emerald-400 font-extrabold text-sm shadow-sm shadow-emerald-500/20">₹</div>
          <span id="modalAmount" class="text-2xl font-black text-white tracking-tight">0.00</span>
        </div>
      </div>

      <!-- Transaction Receipt Summary Breakdown with Icon Pills -->
      <div class="rounded-2xl bg-slate-900/70 border border-slate-800/80 p-3.5 space-y-2.5 text-left mb-5">
        
        <!-- Date Row -->
        <div class="flex items-center justify-between text-xs pb-2 border-b border-slate-800/60">
          <span class="text-slate-400 font-semibold flex items-center gap-2">
            <span class="w-6 h-6 rounded-lg bg-blue-500/15 border border-blue-500/30 flex items-center justify-center text-blue-400 shrink-0">
              <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M6.75 3v2.25M17.25 3v2.25M3 18.75V7.5a2.25 2.25 0 012.25-2.25h13.5A2.25 2.25 0 0121 7.5v11.25m-18 0A2.25 2.25 0 005.25 21h13.5A2.25 2.25 0 0021 18.75m-18 0v-7.5A2.25 2.25 0 015.25 9h13.5A2.25 2.25 0 0121 11.25v7.5"></path></svg>
            </span>
            <span>Date</span>
          </span>
          <span id="modalDate" class="text-white font-bold text-right truncate max-w-[170px]">-</span>
        </div>

        <!-- Category Row -->
        <div class="flex items-center justify-between text-xs pb-2 border-b border-slate-800/60">
          <span class="text-slate-400 font-semibold flex items-center gap-2">
            <span class="w-6 h-6 rounded-lg bg-purple-500/15 border border-purple-500/30 flex items-center justify-center text-purple-400 shrink-0">
              <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M9.568 3H5.25A2.25 2.25 0 003 5.25v4.318c0 .597.237 1.17.659 1.591l9.581 9.581c.699.699 1.78.872 2.607.33a18.095 18.095 0 005.223-5.223c.542-.827.369-1.908-.33-2.607L11.16 3.66A2.25 2.25 0 009.568 3z"></path><path stroke-linecap="round" stroke-linejoin="round" d="M6 6h.008v.008H6V6z"></path></svg>
            </span>
            <span>Category</span>
          </span>
          <span id="modalCategory" class="text-white font-bold text-right truncate max-w-[170px]">-</span>
        </div>

        <!-- Payment Mode Row -->
        <div class="flex items-center justify-between text-xs pb-2 border-b border-slate-800/60" id="modalAccountRow">
          <span class="text-slate-400 font-semibold flex items-center gap-2">
            <span class="w-6 h-6 rounded-lg bg-emerald-500/15 border border-emerald-500/30 flex items-center justify-center text-emerald-400 shrink-0">
              <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M2.25 8.25h19.5M2.25 9h19.5m-16.5 5.25h6m-6 2.25h3m-3-10.5h16.5a2.25 2.25 0 012.25 2.25v10.5a2.25 2.25 0 01-2.25 2.25H4.5a2.25 2.25 0 01-2.25-2.25V6.75A2.25 2.25 0 014.5 4.5z"></path></svg>
            </span>
            <span>Paid Via</span>
          </span>
          <span id="modalAccount" class="text-emerald-400 font-bold text-right truncate max-w-[170px]">-</span>
        </div>

        <!-- Description Note Row (Auto-hides if empty!) -->
        <div id="modalDescRow" class="flex items-center justify-between text-xs">
          <span class="text-slate-400 font-semibold flex items-center gap-2">
            <span class="w-6 h-6 rounded-lg bg-amber-500/15 border border-amber-500/30 flex items-center justify-center text-amber-400 shrink-0">
              <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M16.862 4.487l1.687-1.688a1.875 1.875 0 112.652 2.652L10.582 16.07a4.5 4.5 0 01-1.897 1.13L6 18l.8-2.685a4.5 4.5 0 011.13-1.897l8.932-8.931zm0 0L19.5 7.125M18 14v4.75A2.25 2.25 0 0115.75 21H5.25A2.25 2.25 0 013 18.75V7.5A2.25 2.25 0 015.25 5.25H10"></path></svg>
            </span>
            <span>Note</span>
          </span>
          <span id="modalDescription" class="text-slate-200 font-medium text-right truncate max-w-[170px]">-</span>
        </div>
      </div>

      <!-- Log Another Expense CTA Button with Icon -->
      <button type="button" onclick="closeSuccessModal()" class="w-full py-3.5 rounded-2xl bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 font-extrabold text-sm text-white tracking-wide shadow-lg shadow-emerald-600/30 active:scale-[0.98] transition-all flex items-center justify-center gap-2">
        <svg class="w-4 h-4 shrink-0" fill="none" stroke="currentColor" stroke-width="2.5" viewBox="0 0 24 24">
          <path stroke-linecap="round" stroke-linejoin="round" d="M12 4.5v15m7.5-7.5h-15"></path>
        </svg>
        <span>Log Another Expense</span>
      </button>

      <!-- Auto-dismiss subtle timer indicator with Icon -->
      <div class="mt-3 text-[10px] text-slate-500 font-medium flex items-center justify-center gap-1.5">
        <svg class="w-3 h-3 text-slate-500 shrink-0" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24">
          <path stroke-linecap="round" stroke-linejoin="round" d="M12 6v6h4.5m4.5 0a9 9 0 11-18 0 9 9 0 0118 0z"></path>
        </svg>
        <span>Auto-closing in</span>
        <span id="modalCountdown" class="text-slate-400 font-bold">6s</span>
      </div>
    </div>
  </div>

  <!-- Add Payment Method Modal -->
  <div id="addAccountModal" class="hidden fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/80 backdrop-blur-xl transition-all duration-300 opacity-0 pointer-events-none" onclick="if(event.target === this) closeAddAccountModal()">
    <div class="relative w-full max-w-sm rounded-3xl bg-[#0e1626] border border-blue-500/30 p-5 text-center shadow-2xl shadow-blue-950/80 transform scale-95 transition-all duration-300 overflow-hidden" onclick="event.stopPropagation()">
      
      <!-- Ambient Glow Orbs -->
      <div class="absolute -top-16 -left-16 w-36 h-36 rounded-full bg-blue-500/20 blur-3xl pointer-events-none"></div>
      <div class="absolute -bottom-16 -right-16 w-36 h-36 rounded-full bg-indigo-500/20 blur-3xl pointer-events-none"></div>

      <!-- Quick Close Button -->
      <button type="button" onclick="closeAddAccountModal()" class="absolute top-4 right-4 w-7 h-7 rounded-full bg-slate-800/80 hover:bg-slate-700 text-slate-400 hover:text-white flex items-center justify-center text-xs transition-all active:scale-90">
        ✕
      </button>

      <!-- Modal Header -->
      <div class="flex items-center gap-2.5 text-left mb-4">
        <div class="w-9 h-9 rounded-xl bg-blue-500/20 border border-blue-500/40 flex items-center justify-center text-blue-400 text-base shadow-sm">
          💳
        </div>
        <div>
          <h3 class="text-sm font-extrabold text-white">Add Payment Option</h3>
          <p class="text-[11px] text-slate-400">Add a credit card or bank account</p>
        </div>
      </div>

      <!-- Type Switcher: Credit Card vs Bank Account -->
      <div class="grid grid-cols-2 gap-2 p-1 bg-[#101726] rounded-xl border border-slate-700/60 mb-3.5">
        <button type="button" id="newAccTypeCardBtn" onclick="setNewAccountType('card')" class="py-2 px-3 rounded-lg text-xs font-black flex items-center justify-center gap-1.5 transition-all bg-blue-600 text-white shadow-md border border-blue-500">
          <span>💳</span><span>Credit Card</span>
        </button>
        <button type="button" id="newAccTypeBankBtn" onclick="setNewAccountType('bank')" class="py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-1.5 transition-all text-slate-400 hover:text-white border border-transparent">
          <span>🏦</span><span>Bank Account</span>
        </button>
      </div>

      <!-- Name Input -->
      <div class="text-left mb-3">
        <label class="text-[10px] font-extrabold uppercase tracking-wider text-slate-400 mb-1 block px-1">Card / Bank Name</label>
        <input type="text" id="newAccountNameInput" placeholder="e.g. ICICI Coral, HDFC Millennia" 
               class="w-full bg-[#131c2e] border border-slate-700/70 rounded-xl px-3 py-2.5 text-xs text-white placeholder-slate-500 focus:outline-none focus:border-blue-500 transition-all font-semibold"
               onkeydown="if(event.key === 'Enter'){ event.preventDefault(); handleAddAccountSubmit(); }">
      </div>

      <!-- Card Details (Only visible when Credit Card type is active) -->
      <div id="newCardDetailsSection" class="text-left mb-3 space-y-2">
        <div>
          <label class="text-[10px] font-extrabold uppercase tracking-wider text-slate-400 mb-1 block px-1">Approved Credit Limit (₹)</label>
          <input type="number" id="newCardLimitInput" placeholder="e.g. 50000" min="1000" step="1000"
                 class="w-full bg-[#131c2e] border border-slate-700/70 rounded-xl px-3 py-2 text-xs text-white placeholder-slate-500 focus:outline-none focus:border-blue-500 transition-all font-semibold">
        </div>
        <div class="grid grid-cols-2 gap-2">
          <div>
            <label class="text-[10px] font-extrabold uppercase tracking-wider text-slate-400 mb-1 block px-1">Statement Day</label>
            <input type="number" id="newCardStmtDayInput" placeholder="e.g. 15" min="1" max="31"
                   class="w-full bg-[#131c2e] border border-slate-700/70 rounded-xl px-3 py-2 text-xs text-white placeholder-slate-500 focus:outline-none focus:border-blue-500 transition-all font-semibold">
          </div>
          <div>
            <label class="text-[10px] font-extrabold uppercase tracking-wider text-slate-400 mb-1 block px-1">Due Day</label>
            <input type="number" id="newCardDueDayInput" placeholder="e.g. 5" min="1" max="31"
                   class="w-full bg-[#131c2e] border border-slate-700/70 rounded-xl px-3 py-2 text-xs text-white placeholder-slate-500 focus:outline-none focus:border-blue-500 transition-all font-semibold">
          </div>
        </div>
        <p class="text-[9.5px] text-emerald-400 font-medium px-1">💡 Optimal CIBIL score: keep spends under 15% before statement day.</p>
      </div>

      <!-- Quick Suggested Shortcuts -->
      <div class="text-left mb-4">
        <div class="text-[9px] font-extrabold uppercase tracking-wider text-slate-500 mb-1.5 px-1">Quick Suggestions</div>
        <div class="flex flex-wrap gap-1.5" id="newAccountSuggestions"></div>
      </div>

      <!-- Modal Action Buttons -->
      <div class="grid grid-cols-2 gap-2">
        <button type="button" onclick="closeAddAccountModal()" class="py-2.5 rounded-xl bg-slate-800 text-slate-300 font-bold text-xs hover:bg-slate-700 transition-all active:scale-95">
          Cancel
        </button>
        <button type="button" onclick="handleAddAccountSubmit()" class="py-2.5 rounded-xl bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 font-extrabold text-xs text-white shadow-lg shadow-blue-600/30 transition-all active:scale-95 flex items-center justify-center gap-1.5">
          <span>+ Add Option</span>
        </button>
      </div>

    </div>
  </div>

  <!-- Confirm Delete Payment Method Modal -->
  <div id="confirmDeleteAccountModal" class="hidden fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/80 backdrop-blur-xl transition-all duration-300 opacity-0 pointer-events-none" onclick="if(event.target === this) closeDeleteAccountModal()">
    <div class="relative w-full max-w-xs rounded-3xl bg-[#0e1626] border border-rose-500/30 p-5 text-center shadow-2xl shadow-rose-950/80 transform scale-95 transition-all duration-300 overflow-hidden" onclick="event.stopPropagation()">
      <div class="w-11 h-11 rounded-2xl bg-rose-500/20 border border-rose-500/40 mx-auto flex items-center justify-center text-rose-400 text-lg mb-2.5">
        🗑️
      </div>
      <h3 class="text-sm font-extrabold text-white mb-1">Remove Payment Method?</h3>
      <p id="deleteAccountTargetName" class="text-xs font-bold text-rose-400 mb-1 truncate px-2"></p>
      <p class="text-[11px] text-slate-400 mb-4">Removes this option from quick-entry buttons. Past transaction history in your sheet remains 100% safe and preserved.</p>
      <div class="grid grid-cols-2 gap-2">
        <button type="button" onclick="closeDeleteAccountModal()" class="py-2.5 rounded-xl bg-slate-800 text-slate-300 font-bold text-xs hover:bg-slate-700 transition-all active:scale-95">
          Cancel
        </button>
        <button type="button" onclick="executeAccountRemoval()" class="py-2.5 rounded-xl bg-rose-600 hover:bg-rose-500 text-white font-extrabold text-xs shadow-lg shadow-rose-600/30 transition-all active:scale-95">
          Remove
        </button>
      </div>
    </div>
  </div>

  <!-- Edit Credit Card Limit & Dates Modal -->
  <div id="editCardModal" class="hidden fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/80 backdrop-blur-xl transition-all duration-300 opacity-0 pointer-events-none" onclick="if(event.target === this) closeEditCardModal()">
    <div class="relative w-full max-w-sm rounded-3xl bg-[#0e1626] border border-blue-500/30 p-5 text-center shadow-2xl shadow-blue-950/80 transform scale-95 transition-all duration-300 overflow-hidden" onclick="event.stopPropagation()">
      <button type="button" onclick="closeEditCardModal()" class="absolute top-4 right-4 w-7 h-7 rounded-full bg-slate-800/80 hover:bg-slate-700 text-slate-400 hover:text-white flex items-center justify-center text-xs transition-all active:scale-90">
        ✕
      </button>

      <div class="flex items-center gap-2.5 text-left mb-4">
        <div class="w-9 h-9 rounded-xl bg-blue-500/20 border border-blue-500/40 flex items-center justify-center text-blue-400 text-base shadow-sm">
          💳
        </div>
        <div>
          <h3 class="text-sm font-extrabold text-white">Update Card Limit & Dates</h3>
          <p id="editCardNameSubtitle" class="text-[11px] text-blue-400 font-bold truncate max-w-[200px]">-</p>
        </div>
      </div>

      <input type="hidden" id="editCardTargetName">

      <div class="space-y-3 mb-4 text-left">
        <div>
          <label class="text-[10px] font-extrabold uppercase tracking-wider text-slate-400 mb-1 block px-1">Approved Credit Limit (₹)</label>
          <input type="number" id="editCardLimitInput" min="1000" step="1000"
                 class="w-full bg-[#131c2e] border border-slate-700/70 rounded-xl px-3 py-2 text-xs text-white placeholder-slate-500 focus:outline-none focus:border-blue-500 transition-all font-semibold">
        </div>
        <div class="grid grid-cols-2 gap-2">
          <div>
            <label class="text-[10px] font-extrabold uppercase tracking-wider text-slate-400 mb-1 block px-1">Statement Day</label>
            <input type="number" id="editCardStmtDayInput" min="1" max="31"
                   class="w-full bg-[#131c2e] border border-slate-700/70 rounded-xl px-3 py-2 text-xs text-white placeholder-slate-500 focus:outline-none focus:border-blue-500 transition-all font-semibold">
          </div>
          <div>
            <label class="text-[10px] font-extrabold uppercase tracking-wider text-slate-400 mb-1 block px-1">Due Day</label>
            <input type="number" id="editCardDueDayInput" min="1" max="31"
                   class="w-full bg-[#131c2e] border border-slate-700/70 rounded-xl px-3 py-2 text-xs text-white placeholder-slate-500 focus:outline-none focus:border-blue-500 transition-all font-semibold">
          </div>
        </div>
        <div class="p-2.5 rounded-xl bg-blue-500/10 border border-blue-500/20 text-[10px] text-slate-300 space-y-1">
          <p>🎯 <span class="font-bold text-white">Optimal CUR (&lt;15%):</span> Maximizes CIBIL credit score elevation.</p>
          <p>⚠️ <span class="font-bold text-amber-400">Caution Threshold (30%):</span> Safe spend ceiling before bill generation.</p>
        </div>
      </div>

      <div class="grid grid-cols-2 gap-2">
        <button type="button" onclick="closeEditCardModal()" class="py-2.5 rounded-xl bg-slate-800 text-slate-300 font-bold text-xs hover:bg-slate-700 transition-all active:scale-95">
          Cancel
        </button>
        <button type="button" onclick="saveEditedCardDetails()" class="py-2.5 rounded-xl bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 font-extrabold text-xs text-white shadow-lg shadow-blue-600/30 transition-all active:scale-95 flex items-center justify-center gap-1.5">
          <span>Save Changes</span>
        </button>
      </div>
    </div>
  </div>
  
  <!-- Top Header -->
  <header class="w-full flex items-center justify-between py-3 mb-3 border-b border-slate-800">
    <div class="flex items-center gap-2.5">
      <div class="w-9 h-9 rounded-xl bg-gradient-to-tr from-emerald-600/30 to-teal-500/20 border border-emerald-500/40 p-1.5 flex items-center justify-center shadow-md shadow-emerald-500/20 overflow-hidden shrink-0">
        <svg viewBox="0 0 24 24" fill="none" class="w-full h-full text-emerald-400" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="5" width="20" height="14" rx="2"/><line x1="2" y1="10" x2="22" y2="10"/></svg>
      </div>
      <div>
        <span class="font-extrabold tracking-tight text-lg text-white">EXPENSO</span>
        <span class="text-[10px] text-slate-400 font-semibold block leading-tight">The Expense Tracker</span>
      </div>
    </div>
    <div class="text-xs font-semibold px-2.5 py-1 rounded-full bg-slate-800/80 text-emerald-400 border border-emerald-500/20 flex items-center gap-1.5">
      <span class="w-1.5 h-1.5 rounded-full bg-emerald-400 animate-pulse"></span>
      FinTech App
    </div>
  </header>

  <form id="expenseForm" novalidate onsubmit="handleFormSubmit(event)" class="w-full space-y-4">

    <!-- 1. HERO AMOUNT CARD (PURE EXPENSE) -->
    <div id="amountCard" class="glass-card rounded-2xl p-4 text-center shadow-xl transition-all">
      
      <!-- High-End Expense Amount Header -->
      <div class="flex items-center justify-between pb-3 mb-2 border-b border-slate-800">
        <div class="flex items-center gap-2.5 text-left">
          <div class="w-8 h-8 rounded-xl bg-rose-500/20 border border-rose-500/30 flex items-center justify-center text-rose-400 font-bold text-sm shadow-sm shadow-rose-500/20">
            💸
          </div>
          <div>
            <div class="text-[10px] font-extrabold uppercase tracking-widest text-slate-400 flex items-center gap-1.5">
              <span>EXPENSE AMOUNT</span>
              <span class="w-1.5 h-1.5 rounded-full bg-rose-400 animate-pulse"></span>
            </div>
            <div class="text-xs font-bold text-slate-300 mt-0.5">
              Pure Outflow Tracker
            </div>
          </div>
        </div>
        <div class="flex items-center gap-1.5">
          <span id="amountCardBadge" class="hidden text-[9px] font-black uppercase tracking-wider px-2 py-0.5 rounded-md bg-rose-500/25 text-rose-300 border border-rose-500/40 animate-pulse">⚠️ Enter Amount</span>
          <div class="text-[10px] font-extrabold uppercase tracking-wider px-2.5 py-1 rounded-lg bg-rose-500/10 text-rose-400 border border-rose-500/20">
            DEBIT ₹
          </div>
        </div>
      </div>
      <input type="hidden" id="selectedType" value="Expense">

      <!-- Dynamic Amount Input -->
      <div id="amountWrap" class="flex items-center justify-center gap-1.5 my-3 p-1 rounded-xl transition-all">
        <span class="text-4xl font-black text-rose-400" id="currencySymbol">₹</span>
        <input type="number" id="amount" step="any" placeholder="0" autofocus
               oninput="clearCardError('amountCard')"
               class="w-52 text-4xl font-extrabold bg-transparent text-white text-center focus:outline-none placeholder-slate-600">
      </div>

      <!-- Quick Amount Presets -->
      <div class="flex justify-center items-center gap-1.5 mt-2 flex-wrap">
        <button type="button" onclick="addAmount(100)" class="text-xs font-bold px-3 py-1.5 rounded-lg bg-slate-800 text-slate-300 hover:bg-slate-700 active:scale-95 transition-all border border-slate-700/60">+₹100</button>
        <button type="button" onclick="addAmount(500)" class="text-xs font-bold px-3 py-1.5 rounded-lg bg-slate-800 text-slate-300 hover:bg-slate-700 active:scale-95 transition-all border border-slate-700/60">+₹500</button>
        <button type="button" onclick="addAmount(1000)" class="text-xs font-bold px-3 py-1.5 rounded-lg bg-slate-800 text-slate-300 hover:bg-slate-700 active:scale-95 transition-all border border-slate-700/60">+₹1,000</button>
        <button type="button" onclick="addAmount(2000)" class="text-xs font-bold px-3 py-1.5 rounded-lg bg-slate-800 text-slate-300 hover:bg-slate-700 active:scale-95 transition-all border border-slate-700/60">+₹2,000</button>
        <button type="button" onclick="clearAmount()" class="text-xs font-bold px-2.5 py-1.5 rounded-lg bg-rose-500/10 text-rose-400 hover:bg-rose-500/20 active:scale-95 transition-all border border-rose-500/20">✕</button>
      </div>
    </div>

    <!-- 2. UPGRADED DATE SELECTOR CARD -->
    <div id="dateCard" class="glass-card rounded-2xl p-4 shadow-lg space-y-3 transition-all">
      
      <!-- High-End Date Header -->
      <div class="flex items-center justify-between pb-3 border-b border-slate-800">
        <div class="flex items-center gap-2.5">
          <div class="w-8 h-8 rounded-xl bg-emerald-500/20 border border-emerald-500/30 flex items-center justify-center text-emerald-400 font-bold text-sm shadow-sm shadow-emerald-500/20">
            📅
          </div>
          <div>
            <div class="text-[10px] font-extrabold uppercase tracking-widest text-slate-400 flex items-center gap-1.5">
              <span>TRANSACTION DATE</span>
              <span class="w-1.5 h-1.5 rounded-full bg-emerald-400 animate-pulse"></span>
            </div>
            <div id="activeDateDisplay" class="text-sm font-black text-white tracking-tight mt-0.5">
              Sun, 08 Nov 2026
            </div>
          </div>
        </div>
        <span id="dateCardBadge" class="hidden text-[9px] font-black uppercase tracking-wider px-2 py-0.5 rounded-md bg-rose-500/20 text-rose-300 border border-rose-500/40 animate-pulse">Select Date</span>
      </div>

      <!-- 2D Month Calendar Grid Container -->
      <div class="bg-[#131c2e] border border-slate-700/60 rounded-xl p-3 shadow-inner">
        <!-- Month Navigation Bar -->
        <div class="flex items-center justify-between mb-2.5 px-1">
          <button type="button" onclick="changeMonth(-1)" class="w-7 h-7 rounded-lg bg-slate-800 border border-slate-700 flex items-center justify-center text-xs text-slate-300 hover:text-emerald-400 active:scale-95 transition-all">
            ◀
          </button>
          <span id="monthYearTitle" class="text-xs font-black uppercase tracking-wider text-white">November 2026</span>
          <button type="button" onclick="changeMonth(1)" class="w-7 h-7 rounded-lg bg-slate-800 border border-slate-700 flex items-center justify-center text-xs text-slate-300 hover:text-emerald-400 active:scale-95 transition-all">
            ▶
          </button>
        </div>

        <!-- Weekday Headers -->
        <div class="grid grid-cols-7 gap-1 text-center text-[10px] font-black uppercase tracking-wider text-slate-400 mb-1">
          <span class="text-rose-400">Su</span>
          <span>Mo</span>
          <span>Tu</span>
          <span>We</span>
          <span>Th</span>
          <span>Fr</span>
          <span class="text-emerald-400">Sa</span>
        </div>

        <!-- 2D Month Matrix Days -->
        <div class="grid grid-cols-7 gap-1 text-center" id="calendarDays">
          <!-- Rendered dynamically by JS -->
        </div>
      </div>

      <input type="hidden" id="txDate" value="">
    </div>

    <!-- 3. PAYMENT METHOD & SOURCE SECTION -->
    <div id="accountCard" class="glass-card rounded-2xl p-4 shadow-lg space-y-3 transition-all">
      <div class="flex items-center justify-between px-1">
        <label class="text-[11px] font-bold uppercase tracking-wider text-slate-400 block">Payment Method & Source</label>
        <span id="accountCardBadge" class="text-[10px] font-bold text-rose-400/90 tracking-wide transition-all">*Required</span>
      </div>

      <!-- Segmented Mode Switcher: Bank/Cards vs Cash -->
      <div class="grid grid-cols-2 gap-2 p-1 bg-[#101726] rounded-xl border border-slate-700/60">
        <button type="button" id="modeBankBtn" onclick="setPaymentMode('bank')" class="py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent">
          <span>🏦</span><span>Bank & Cards</span>
        </button>
        <button type="button" id="modeCashBtn" onclick="setPaymentMode('cash')" class="py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent">
          <span>💵</span><span>Cash</span>
        </button>
      </div>

      <!-- Dedicated Full-Row Mode: Settle Credit Card Bill -->
      <button type="button" id="modeCCSettleBtn" onclick="setPaymentMode('cc_settle')" class="w-full py-2 px-3 rounded-xl text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 bg-[#101726] hover:text-white border border-slate-700/60">
        <span>💳</span><span>Settle Credit Card Bill</span>
      </button>

      <!-- Credit Card Bill Settlement Card Picker (Visible when mode is cc_settle) -->
      <div id="ccSettleContainer" class="hidden space-y-2 p-3 rounded-xl bg-emerald-950/20 border border-emerald-500/30">
        <div class="flex items-center justify-between">
          <span class="text-[10px] font-extrabold uppercase tracking-wider text-emerald-400">1. Select Credit Card to Settle</span>
          <span class="text-[10px] text-slate-400">Amount auto-locked</span>
        </div>
        <div id="ccSettleChips" class="grid grid-cols-1 gap-1.5"></div>
        <input type="hidden" id="selectedSettleCC" value="">
      </div>

      <!-- Bank & Card Accounts Selection Grid (Hidden by default until Bank & Cards or Settle CC is selected) -->
      <div id="bankAccountsContainer" class="hidden space-y-2">
        <div class="flex items-center justify-between px-1">
          <div class="text-[10px] font-extrabold uppercase tracking-wider text-slate-400 flex items-center gap-1.5">
            <span>Debited Account / Card</span>
            <span id="accountCountBadge" class="px-1.5 py-0.5 rounded-md bg-slate-800 text-[9px] text-slate-400 font-bold border border-slate-700/50">4</span>
          </div>
          <div class="flex items-center gap-1.5">
            <button type="button" onclick="toggleManageAccountsMode()" id="manageAccountsBtn" class="text-[10px] font-bold text-slate-400 hover:text-blue-400 transition-colors flex items-center gap-1 px-2 py-0.5 rounded-md hover:bg-slate-800/60 border border-slate-700/60">
              <span id="manageAccountsIcon">⚙️</span>
              <span id="manageAccountsLabel">Manage</span>
            </button>
            <button type="button" onclick="openAddAccountModal()" class="text-[10px] font-bold text-emerald-400 hover:text-emerald-300 transition-colors flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-500/10 hover:bg-emerald-500/20 border border-emerald-500/30">
              <span>+ Add</span>
            </button>
          </div>
        </div>

        <!-- Dynamic Accounts Chip Grid -->
        <div class="grid grid-cols-2 gap-2" id="accountGroup">
          <!-- Rendered dynamically by renderAccountChips() -->
        </div>

        <!-- Live Selected Card CIBIL Info Badge -->
        <div id="selectedCardInfoBadge" class="hidden p-3 rounded-2xl bg-gradient-to-r from-blue-950/70 to-indigo-950/50 border border-blue-500/30 text-left space-y-1.5 transition-all">
          <div class="flex items-center justify-between">
            <span class="text-[11px] font-black text-blue-300 flex items-center gap-1.5 truncate">
              <span>💳</span><span id="cardBadgeName" class="truncate">-</span>
            </span>
            <span id="cardBadgeLimit" class="text-[10px] font-bold text-white px-2 py-0.5 rounded-md bg-blue-500/20 border border-blue-400/30 shrink-0">Limit: ₹50,000</span>
          </div>
          <div class="grid grid-cols-2 gap-2 text-[10px]">
            <div class="bg-[#0b1220] p-1.5 rounded-lg border border-slate-800">
              <span class="text-slate-400 block text-[9px] uppercase font-bold">Safe Cap (30%)</span>
              <span id="cardBadgeSafeCap" class="text-amber-400 font-bold">₹15,000</span>
            </div>
            <div class="bg-[#0b1220] p-1.5 rounded-lg border border-slate-800">
              <span class="text-slate-400 block text-[9px] uppercase font-bold">Optimal Target (15%)</span>
              <span id="cardBadgeOptCap" class="text-emerald-400 font-bold">₹7,500</span>
            </div>
          </div>
          <div class="text-[9.5px] text-slate-300 pt-0.5 flex items-center justify-between">
            <span>📅 Bill: <b id="cardBadgeStmtDay" class="text-white">15th</b> • Due: <b id="cardBadgeDueDay" class="text-white">5th</b></span>
            <span id="cardBadgeOption1Span" class="text-emerald-400 font-bold">⚡ Option 1: Pay by <span id="cardBadgeMidCycle">12th</span></span>
          </div>
          <div id="cardBadgeOption2Box" class="text-[9px] text-indigo-300 bg-indigo-950/40 p-1.5 rounded-lg border border-indigo-500/20">
            <span>💡 <b>Option 2 (Single Pay)</b>: If balance > 15%, pay 3d before statement; otherwise pay on due date to maximize interest-free liquidity.</span>
          </div>
        </div>
      </div>

      <!-- Cash Confirmation Card (Visible when mode is Cash) -->
      <div id="cashConfirmedBadge" class="hidden p-3.5 rounded-xl bg-emerald-500/10 border border-emerald-500/30 text-emerald-300 text-xs font-bold flex items-center justify-center gap-2 text-center">
        <span class="text-base">💵</span>
        <span>Physical Cash Payment • No Bank Debited</span>
      </div>

      <input type="hidden" id="selectedPaymentMode" value="">
      <input type="hidden" id="selectedAccount" value="">
    </div>

    <!-- 4. CATEGORIES SECTION -->
    <div id="categoryCard" class="glass-card rounded-2xl p-4 shadow-lg space-y-2 transition-all">
      <div class="flex items-center justify-between px-1">
        <label class="text-[11px] font-bold uppercase tracking-wider text-slate-400 block">Spending Category</label>
        <span id="categoryCardBadge" class="text-[10px] font-bold text-rose-400/90 tracking-wide transition-all">*Required</span>
      </div>
      <div class="grid grid-cols-2 gap-2 max-h-52 overflow-y-auto pr-1" id="categoryGroup">
        <button type="button" onclick="selectCategory(this, '🏠 Housing And Rent')" class="chip-btn py-2 px-2.5 rounded-xl text-xs font-medium text-center truncate text-slate-300">🏠 Housing And Rent</button>
        <button type="button" onclick="selectCategory(this, '👨‍👩‍👧 Family and Home')" class="chip-btn py-2 px-2.5 rounded-xl text-xs font-medium text-center truncate text-slate-300">👨‍👩‍👧 Family and Home</button>
        <button type="button" onclick="selectCategory(this, '💡 Bills And Utilities')" class="chip-btn py-2 px-2.5 rounded-xl text-xs font-medium text-center truncate text-slate-300">💡 Bills And Utilities</button>
        <button type="button" onclick="selectCategory(this, '✈️ Flight And Commute')" class="chip-btn py-2 px-2.5 rounded-xl text-xs font-medium text-center truncate text-slate-300">✈️ Flight And Commute</button>
        <button type="button" onclick="selectCategory(this, '🍱 Food In Office')" class="chip-btn py-2 px-2.5 rounded-xl text-xs font-medium text-center truncate text-slate-300">🍱 Food In Office</button>
        <button type="button" onclick="selectCategory(this, '🏡 Spends While In Home')" class="chip-btn py-2 px-2.5 rounded-xl text-xs font-medium text-center truncate text-slate-300">🏡 Spends In Home</button>
        <button type="button" onclick="selectCategory(this, '🍕 Food In BLR ( Outside )')" class="chip-btn py-2 px-2.5 rounded-xl text-xs font-medium text-center truncate text-slate-300">🍕 Food In BLR</button>
        <button type="button" onclick="selectCategory(this, '🛍️ Shopping And Apparel In BLR')" class="chip-btn py-2 px-2.5 rounded-xl text-xs font-medium text-center truncate text-slate-300">🛍️ Shopping In BLR</button>
        <button type="button" onclick="selectCategory(this, '📈 SIP And Investments')" class="chip-btn py-2 px-2.5 rounded-xl text-xs font-medium text-center truncate text-slate-300">📈 SIP & Invest</button>
        <button type="button" onclick="selectCategory(this, '📦 Others')" class="chip-btn py-2 px-2.5 rounded-xl text-xs font-medium text-center truncate text-slate-300">📦 Others</button>
      </div>
      <input type="hidden" id="selectedCategory" value="">

      <!-- Credit Card Bill Settlement Sub-Panel (shown when Credit Card Bill Settlement is selected) -->
      <div id="ccSettlementPanel" class="hidden mt-3 pt-3 border-t border-emerald-500/30 space-y-2.5 bg-emerald-950/20 rounded-xl p-3">
        <div class="flex items-center justify-between">
          <span class="text-[11px] font-bold uppercase tracking-wider text-emerald-400">💳 Select Credit Card to Settle</span>
          <span class="text-[10px] text-slate-400">Paid from selected Bank</span>
        </div>
        <div id="ccSettlementChips" class="grid grid-cols-1 gap-1.5"></div>
        <input type="hidden" id="selectedSettlementCard" value="">

        <label class="flex items-center gap-2.5 pt-1 cursor-pointer select-none">
          <input type="checkbox" id="payFullBillCheckbox" onchange="toggleFullBillAmount()" class="w-4 h-4 rounded accent-emerald-500 cursor-pointer">
          <span class="text-xs font-semibold text-slate-200">Pay Full Outstanding Balance</span>
          <span id="fullBillPreview" class="text-[11px] font-bold text-emerald-400 ml-auto"></span>
        </label>
      </div>
    </div>

    <!-- 5. DESCRIPTION INPUT -->
    <div>
      <label class="text-[11px] font-bold uppercase tracking-wider text-slate-400 mb-1 block px-1">Description (Optional)</label>
      <input type="text" id="description" placeholder="e.g. Swiggy, Metro, Groceries"
             class="w-full bg-[#131c2e] border border-slate-700/60 rounded-xl px-3 py-2.5 text-xs text-white placeholder-slate-500 focus:outline-none focus:border-emerald-500 transition-all">
    </div>

    <!-- Real-Time Alert & Status Toast -->
    <div id="statusToast" class="hidden text-center p-3.5 rounded-2xl text-xs font-bold transition-all shadow-lg flex items-center justify-center gap-2"></div>

    <!-- 6. SUBMIT BUTTON -->
    <button type="submit" id="submitBtn"
            class="w-full py-3.5 mt-1 rounded-2xl bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 font-extrabold text-sm text-white tracking-wide shadow-lg shadow-emerald-600/30 active:scale-[0.98] transition-all flex items-center justify-center gap-2">
      <span>⚡ Log Expense</span>
    </button>

  </form>

  <script>
    let activeDate = new Date();
    let viewMonth = activeDate.getMonth();
    let viewYear = activeDate.getFullYear();
    const today = new Date();

    function formatIso(d) {
      const year = d.getFullYear();
      const month = String(d.getMonth() + 1).padStart(2, '0');
      const day = String(d.getDate()).padStart(2, '0');
      return year + '-' + month + '-' + day;
    }

    function formatFriendly(d) {
      const dayName = d.toLocaleDateString('en-US', { weekday: 'short' });
      const dayNum = String(d.getDate()).padStart(2, '0');
      const monthName = d.toLocaleDateString('en-US', { month: 'short' });
      const year = d.getFullYear();
      return dayName + ', ' + dayNum + ' ' + monthName + ' ' + year;
    }

    function isSameDay(d1, d2) {
      return d1.getFullYear() === d2.getFullYear() &&
             d1.getMonth() === d2.getMonth() &&
             d1.getDate() === d2.getDate();
    }

    function renderCalendar() {
      const titleDate = new Date(viewYear, viewMonth, 1);
      document.getElementById('monthYearTitle').innerText = titleDate.toLocaleDateString('en-US', { month: 'long', year: 'numeric' });

      const firstDayIndex = new Date(viewYear, viewMonth, 1).getDay();
      const daysInMonth = new Date(viewYear, viewMonth + 1, 0).getDate();

      const container = document.getElementById('calendarDays');
      container.innerHTML = '';

      for (let i = 0; i < firstDayIndex; i++) {
        const empty = document.createElement('div');
        empty.className = 'cal-cell cal-cell-empty';
        container.appendChild(empty);
      }

      for (let day = 1; day <= daysInMonth; day++) {
        const cell = document.createElement('div');
        const cellDate = new Date(viewYear, viewMonth, day);
        const isCurrentToday = isSameDay(cellDate, today);
        const isCurrentSelected = isSameDay(cellDate, activeDate);

        let cls = 'cal-cell bg-slate-800/80 border border-slate-700/60 text-slate-200';
        if (isCurrentToday) cls += ' cal-cell-today';
        if (isCurrentSelected) cls += ' cal-cell-selected';

        cell.className = cls;
        cell.innerText = day;
        cell.onclick = () => selectDay(cellDate);
        container.appendChild(cell);
      }

      document.getElementById('activeDateDisplay').innerText = formatFriendly(activeDate);
      document.getElementById('txDate').value = formatIso(activeDate);
    }

    function selectDay(d) {
      activeDate = new Date(d);
      viewMonth = activeDate.getMonth();
      viewYear = activeDate.getFullYear();
      if (navigator.vibrate) navigator.vibrate(10);
      renderCalendar();
    }

    function selectToday() {
      selectDay(new Date());
      if (navigator.vibrate) navigator.vibrate(15);
    }

    function changeMonth(delta) {
      viewMonth += delta;
      if (viewMonth < 0) { viewMonth = 11; viewYear--; }
      else if (viewMonth > 11) { viewMonth = 0; viewYear++; }
      if (navigator.vibrate) navigator.vibrate(10);
      renderCalendar();
    }

    renderCalendar();

    // =========================================================================
    // DYNAMIC PAYMENT ACCOUNTS & CARDS ENGINE (PERSISTED LOCALLY)
    // =========================================================================
    var DEFAULT_PAYMENT_ACCOUNTS = [
      '🏦 HDFC Bank',
      '🏦 Federal Bank',
      '🏦 State Bank Of India',
      '🏦 Slice Small Finance Bank',
      '💳 Google Pay Flex SBI Card',
      '💳 Amazon Pay Later'
    ];

    var CARD_SUGGESTIONS = [
      'Google Pay Flex SBI Card',
      'Amazon Pay Later',
      'ICICI Coral',
      'HDFC Millennia',
      'SBI Cashback',
      'Axis Flipkart',
      'Amazon Pay ICICI',
      'OneCard'
    ];

    var BANK_SUGGESTIONS = [
      'ICICI Bank',
      'Kotak Mahindra',
      'Axis Bank',
      'Bank of Baroda',
      'Punjab National Bank'
    ];

    var paymentAccounts = [];
    var isManageAccountsMode = false;
    var newAccountType = 'card';
    var accountPendingDeletion = null;
    var cardsMetadata = {};

    function loadCardsMetadata() {
      try {
        var saved = localStorage.getItem('expenso_cards_metadata');
        if (saved) {
          cardsMetadata = JSON.parse(saved);
          if (!cardsMetadata['💳 Google Pay Flex SBI Card']) {
            cardsMetadata['💳 Google Pay Flex SBI Card'] = {
              name: '💳 Google Pay Flex SBI Card',
              credit_limit: 40000,
              statement_day: 15,
              due_day: 5
            };
          }
          if (!cardsMetadata['💳 Amazon Pay Later']) {
            cardsMetadata['💳 Amazon Pay Later'] = {
              name: '💳 Amazon Pay Later',
              credit_limit: 14000,
              statement_day: 1,
              due_day: 5
            };
          }
          saveCardsMetadata();
          return;
        }
      } catch (e) {}
      cardsMetadata = {
        '💳 Google Pay Flex SBI Card': {
          name: '💳 Google Pay Flex SBI Card',
          credit_limit: 40000,
          statement_day: 15,
          due_day: 5
        },
        '💳 Amazon Pay Later': {
          name: '💳 Amazon Pay Later',
          credit_limit: 14000,
          statement_day: 1,
          due_day: 5
        }
      };
      saveCardsMetadata();
    }

    function saveCardsMetadata() {
      try {
        localStorage.setItem('expenso_cards_metadata', JSON.stringify(cardsMetadata));
      } catch (e) {}
    }

    function getCardMetadata(cardName) {
      if (!cardsMetadata[cardName]) {
        cardsMetadata[cardName] = {
          name: cardName,
          credit_limit: 50000,
          statement_day: 15,
          due_day: 5
        };
        saveCardsMetadata();
      }
      return cardsMetadata[cardName];
    }

    function updateCardMetadata(cardName, limit, stmtDay, dueDay) {
      cardsMetadata[cardName] = {
        name: cardName,
        credit_limit: Number(limit) || 50000,
        statement_day: Number(stmtDay) || 15,
        due_day: Number(dueDay) || 5
      };
      saveCardsMetadata();
    }

    function loadPaymentAccounts() {
      try {
        const saved = localStorage.getItem('expenso_payment_methods');
        if (saved) {
          let parsed = JSON.parse(saved);
          if (Array.isArray(parsed) && parsed.length > 0) {
            paymentAccounts = parsed.map(function(item) {
              if (item && item.includes('Slice') && !item.includes('🏦')) return '🏦 Slice Small Finance Bank';
              return item;
            });
            savePaymentAccounts();
            return;
          }
        }
      } catch (e) {
        console.error('Error loading payment methods:', e);
      }
      paymentAccounts = DEFAULT_PAYMENT_ACCOUNTS.slice();
      savePaymentAccounts();
    }

    function savePaymentAccounts() {
      try {
        localStorage.setItem('expenso_payment_methods', JSON.stringify(paymentAccounts));
      } catch (e) {
        console.error('Error saving payment methods:', e);
      }
    }

    function escapeHtml(str) {
      if (!str) return '';
      return String(str).replace(/&/g, '&amp;')
                        .replace(/</g, '&lt;')
                        .replace(/>/g, '&gt;')
                        .replace(/"/g, '&quot;')
                        .replace(/'/g, '&#039;');
    }

    function renderAccountChips() {
      const container = document.getElementById('accountGroup');
      if (!container) return;
      const mode = document.getElementById('selectedPaymentMode') ? document.getElementById('selectedPaymentMode').value : 'bank';
      const visibleAccounts = (mode === 'cc_settle')
        ? paymentAccounts.filter(acc => !acc.startsWith('💳') && !acc.startsWith('💵') && !acc.startsWith('📱'))
        : paymentAccounts;

      const countBadge = document.getElementById('accountCountBadge');
      if (countBadge) countBadge.innerText = visibleAccounts.length;

      const currentSelected = document.getElementById('selectedAccount').value;
      container.innerHTML = '';

      const isOddTotal = (visibleAccounts.length % 2 !== 0);

      visibleAccounts.forEach((acc, index) => {
        const isSelected = (acc === currentSelected);
        const isLastOdd = isOddTotal && (index === paymentAccounts.length - 1);
        const chipWrapper = document.createElement('div');
        chipWrapper.className = 'relative flex items-center w-full' + (isLastOdd ? ' col-span-2' : '');

        const btn = document.createElement('button');
        btn.type = 'button';
        const isCard = acc.startsWith('💳');
        const displayIcon = isCard ? '💳' : (acc.startsWith('🏦') ? '🏦' : '💳');
        const cleanLabel = acc.replace(/^[🏦💳💵📱]\s*/u, '');

        let btnClass = 'chip-btn py-2.5 px-3 rounded-xl text-xs font-semibold flex items-center gap-2 w-full transition-all ';
        if (isSelected) {
          btnClass += 'account-selected text-white ';
        } else {
          btnClass += 'text-slate-300 hover:text-white ';
        }
        if (isManageAccountsMode) {
          btnClass += isCard ? 'pr-16 ' : 'pr-9 ';
        }
        if (isLastOdd) {
          btnClass += 'justify-center text-center shadow-sm ';
        } else {
          btnClass += 'text-left ';
        }
        btn.className = btnClass;

        if (isLastOdd) {
          btn.innerHTML = '<span class="shrink-0 text-sm">' + displayIcon + '</span>' +
                          '<span class="truncate font-bold">' + escapeHtml(cleanLabel) + '</span>';
        } else {
          btn.innerHTML = '<span class="shrink-0 text-sm">' + displayIcon + '</span>' +
                          '<span class="truncate flex-1">' + escapeHtml(cleanLabel) + '</span>';
        }

        if (!isManageAccountsMode) {
          btn.onclick = function() {
            selectAccount(btn, acc);
          };
        } else {
          btn.onclick = function() {
            if (isCard) {
              openEditCardModal(acc);
            } else {
              confirmDeleteAccount(acc);
            }
          };
        }

        chipWrapper.appendChild(btn);

        if (isManageAccountsMode) {
          if (isCard) {
            const editBtn = document.createElement('button');
            editBtn.type = 'button';
            editBtn.title = 'Edit Limit & Dates for ' + acc;
            editBtn.className = 'absolute right-9 top-1/2 -translate-y-1/2 w-6 h-6 rounded-lg bg-blue-500/20 hover:bg-blue-500/40 text-blue-300 border border-blue-500/50 flex items-center justify-center text-xs font-bold transition-all active:scale-90';
            editBtn.innerHTML = '✏️';
            editBtn.onclick = function(e) {
              e.stopPropagation();
              openEditCardModal(acc);
            };
            chipWrapper.appendChild(editBtn);
          }

          const delBtn = document.createElement('button');
          delBtn.type = 'button';
          delBtn.title = 'Remove ' + acc;
          delBtn.className = 'absolute right-2 top-1/2 -translate-y-1/2 w-6 h-6 rounded-lg bg-rose-500/20 hover:bg-rose-500/40 text-rose-300 border border-rose-500/50 flex items-center justify-center text-xs font-bold transition-all active:scale-90';
          delBtn.innerHTML = '✕';
          delBtn.onclick = function(e) {
            e.stopPropagation();
            confirmDeleteAccount(acc);
          };
          chipWrapper.appendChild(delBtn);
        }

        container.appendChild(chipWrapper);
      });
    }

    function openAddAccountModal() {
      clearCardError('accountCard');
      var modal = document.getElementById('addAccountModal');
      if (!modal) return;
      var card = modal.querySelector('div');
      modal.classList.remove('hidden', 'pointer-events-none');
      void modal.offsetWidth;
      modal.classList.remove('opacity-0');
      modal.classList.add('opacity-100');
      if (card) {
        card.classList.remove('scale-95');
        card.classList.add('scale-100');
      }
      document.getElementById('newAccountNameInput').value = '';
      setNewAccountType('card');
      setTimeout(function() {
        var inp = document.getElementById('newAccountNameInput');
        if (inp) inp.focus();
      }, 100);
    }

    function closeAddAccountModal() {
      var modal = document.getElementById('addAccountModal');
      if (!modal) return;
      var card = modal.querySelector('div');
      modal.classList.remove('opacity-100');
      modal.classList.add('opacity-0');
      if (card) {
        card.classList.remove('scale-100');
        card.classList.add('scale-95');
      }
      setTimeout(function() {
        modal.classList.add('hidden', 'pointer-events-none');
      }, 250);
    }

    function setNewAccountType(type) {
      newAccountType = type;
      var cardBtn = document.getElementById('newAccTypeCardBtn');
      var bankBtn = document.getElementById('newAccTypeBankBtn');
      var inp = document.getElementById('newAccountNameInput');
      var cardSec = document.getElementById('newCardDetailsSection');

      if (type === 'card') {
        if (cardSec) cardSec.classList.remove('hidden');
        cardBtn.className = 'py-2 px-3 rounded-lg text-xs font-black flex items-center justify-center gap-1.5 transition-all bg-blue-600 text-white shadow-md border border-blue-500';
        bankBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-1.5 transition-all text-slate-400 hover:text-white border border-transparent';
        if (inp) inp.placeholder = 'e.g. ICICI Coral, HDFC Millennia';
      } else {
        if (cardSec) cardSec.classList.add('hidden');
        bankBtn.className = 'py-2 px-3 rounded-lg text-xs font-black flex items-center justify-center gap-1.5 transition-all bg-blue-600 text-white shadow-md border border-blue-500';
        cardBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-1.5 transition-all text-slate-400 hover:text-white border border-transparent';
        if (inp) inp.placeholder = 'e.g. ICICI Bank, Kotak Mahindra';
      }
      renderSuggestions();
      if (navigator.vibrate) navigator.vibrate(10);
    }

    function renderSuggestions() {
      var container = document.getElementById('newAccountSuggestions');
      if (!container) return;
      container.innerHTML = '';
      var list = (newAccountType === 'card') ? CARD_SUGGESTIONS : BANK_SUGGESTIONS;
      list.forEach(function(item) {
        var pill = document.createElement('button');
        pill.type = 'button';
        pill.className = 'text-[10px] font-semibold px-2 py-1 rounded-md bg-slate-800 hover:bg-slate-700 text-slate-300 hover:text-white border border-slate-700/60 transition-all active:scale-95';
        pill.innerText = item;
        pill.onclick = function() {
          pickSuggestion(item);
        };
        container.appendChild(pill);
      });
    }

    function pickSuggestion(name) {
      var inp = document.getElementById('newAccountNameInput');
      if (inp) {
        inp.value = name;
        inp.focus();
      }
      if (navigator.vibrate) navigator.vibrate(10);
    }

    function handleAddAccountSubmit() {
      var inp = document.getElementById('newAccountNameInput');
      var val = inp ? inp.value.trim() : '';
      if (!val) {
        if (inp) inp.focus();
        showAlertHud({
          type: 'error',
          badge: 'INPUT REQUIRED',
          title: 'Name Required',
          message: 'Please enter the name of your card or bank account.',
          duration: 3500
        });
        return;
      }

      var prefix = (newAccountType === 'card') ? '💳 ' : '🏦 ';
      var formattedName = val;
      if (!formattedName.startsWith('💳 ') && !formattedName.startsWith('🏦 ')) {
        formattedName = prefix + formattedName;
      }

      var cleanNew = formattedName.toLowerCase().replace(/^[🏦💳]\s*/, '').trim();
      var exists = paymentAccounts.some(function(item) {
        return item.toLowerCase().replace(/^[🏦💳]\s*/, '').trim() === cleanNew;
      });

      if (exists) {
        showAlertHud({
          type: 'error',
          badge: 'DUPLICATE',
          title: 'Already Exists',
          message: '"' + val + '" is already configured in payment methods.',
          duration: 3500
        });
        return;
      }

      if (newAccountType === 'card' || formattedName.startsWith('💳')) {
        var cardLimit = parseInt(document.getElementById('newCardLimitInput')?.value, 10) || 50000;
        var cardStmtDay = parseInt(document.getElementById('newCardStmtDayInput')?.value, 10) || 15;
        var cardDueDay = parseInt(document.getElementById('newCardDueDayInput')?.value, 10) || 5;
        updateCardMetadata(formattedName, cardLimit, cardStmtDay, cardDueDay);
      }

      paymentAccounts.push(formattedName);
      savePaymentAccounts();
      closeAddAccountModal();

      var currentMode = document.getElementById('selectedPaymentMode') ? document.getElementById('selectedPaymentMode').value : 'bank';
      if (currentMode === 'cc_settle') {
        lastCCSettleBank = acc;
      } else {
        lastBankModeAccount = acc;
        if (currentMode !== 'bank') setPaymentMode('bank');
      }
      document.getElementById('selectedAccount').value = formattedName;
      renderAccountChips();
      updateSelectedCardBadge(formattedName);

      showAlertHud({
        type: 'success',
        badge: 'OPTION ADDED',
        title: 'Payment Method Added',
        message: 'Added "' + formattedName + '" to your payment accounts.',
        duration: 3500
      });

      if (navigator.vibrate) navigator.vibrate([40, 80]);
    }

    function toggleManageAccountsMode() {
      isManageAccountsMode = !isManageAccountsMode;
      var btn = document.getElementById('manageAccountsBtn');
      var label = document.getElementById('manageAccountsLabel');
      var icon = document.getElementById('manageAccountsIcon');

      if (isManageAccountsMode) {
        btn.className = 'text-[10px] font-bold text-amber-300 transition-colors flex items-center gap-1 px-2 py-0.5 rounded-md bg-amber-500/20 border border-amber-500/50 shadow-sm';
        label.innerText = 'Done';
        icon.innerText = '✓';
      } else {
        btn.className = 'text-[10px] font-bold text-slate-400 hover:text-blue-400 transition-colors flex items-center gap-1 px-2 py-0.5 rounded-md hover:bg-slate-800/60 border border-slate-700/60';
        label.innerText = 'Manage';
        icon.innerText = '⚙️';
      }
      renderAccountChips();
      if (navigator.vibrate) navigator.vibrate(10);
    }

    function confirmDeleteAccount(acc) {
      accountPendingDeletion = acc;
      document.getElementById('deleteAccountTargetName').innerText = acc;
      var modal = document.getElementById('confirmDeleteAccountModal');
      var card = modal.querySelector('div');
      modal.classList.remove('hidden', 'pointer-events-none');
      void modal.offsetWidth;
      modal.classList.remove('opacity-0');
      modal.classList.add('opacity-100');
      if (card) {
        card.classList.remove('scale-95');
        card.classList.add('scale-100');
      }
      if (navigator.vibrate) navigator.vibrate(15);
    }

    function closeDeleteAccountModal() {
      accountPendingDeletion = null;
      var modal = document.getElementById('confirmDeleteAccountModal');
      var card = modal.querySelector('div');
      modal.classList.remove('opacity-100');
      modal.classList.add('opacity-0');
      if (card) {
        card.classList.remove('scale-100');
        card.classList.add('scale-95');
      }
      setTimeout(function() {
        modal.classList.add('hidden', 'pointer-events-none');
      }, 250);
    }

    function executeAccountRemoval() {
      if (!accountPendingDeletion) return;
      var removed = accountPendingDeletion;
      paymentAccounts = paymentAccounts.filter(function(item) {
        return item !== removed;
      });
      savePaymentAccounts();

      var currentSelected = document.getElementById('selectedAccount').value;
      if (currentSelected === removed) {
        document.getElementById('selectedAccount').value = '';
      }

      renderAccountChips();
      closeDeleteAccountModal();

      showAlertHud({
        type: 'success',
        badge: 'REMOVED',
        title: 'Payment Method Removed',
        message: 'Removed "' + removed + '". Past sheet entries remain untouched.',
        duration: 3500
      });

      if (navigator.vibrate) navigator.vibrate([25, 45]);
    }

    loadPaymentAccounts();
    loadCardsMetadata();
    renderAccountChips();

    function openEditCardModal(cardName) {
      var modal = document.getElementById('editCardModal');
      if (!modal) return;
      var meta = getCardMetadata(cardName);
      document.getElementById('editCardTargetName').value = cardName;
      document.getElementById('editCardNameSubtitle').innerText = cardName;
      document.getElementById('editCardLimitInput').value = meta.credit_limit || 50000;
      document.getElementById('editCardStmtDayInput').value = meta.statement_day || 15;
      document.getElementById('editCardDueDayInput').value = meta.due_day || 5;

      var card = modal.querySelector('div');
      modal.classList.remove('hidden', 'pointer-events-none');
      void modal.offsetWidth;
      modal.classList.remove('opacity-0');
      modal.classList.add('opacity-100');
      if (card) {
        card.classList.remove('scale-95');
        card.classList.add('scale-100');
      }
      if (navigator.vibrate) navigator.vibrate(10);
    }

    function closeEditCardModal() {
      var modal = document.getElementById('editCardModal');
      if (!modal) return;
      var card = modal.querySelector('div');
      modal.classList.remove('opacity-100');
      modal.classList.add('opacity-0');
      if (card) {
        card.classList.remove('scale-100');
        card.classList.add('scale-95');
      }
      setTimeout(function() {
        modal.classList.add('hidden', 'pointer-events-none');
      }, 250);
    }

    function saveEditedCardDetails() {
      var cardName = document.getElementById('editCardTargetName').value;
      if (!cardName) return;
      var limit = parseInt(document.getElementById('editCardLimitInput').value, 10);
      var stmtDay = parseInt(document.getElementById('editCardStmtDayInput').value, 10);
      var dueDay = parseInt(document.getElementById('editCardDueDayInput').value, 10);

      if (!limit || isNaN(limit) || limit < 1000) limit = 50000;
      if (!stmtDay || isNaN(stmtDay) || stmtDay < 1 || stmtDay > 31) stmtDay = 15;
      if (!dueDay || isNaN(dueDay) || dueDay < 1 || dueDay > 31) dueDay = 5;

      updateCardMetadata(cardName, limit, stmtDay, dueDay);
      closeEditCardModal();

      var currentSelected = document.getElementById('selectedAccount').value;
      if (currentSelected === cardName) {
        updateSelectedCardBadge(cardName);
      }

      showAlertHud({
        type: 'success',
        badge: 'CARD UPDATED',
        title: 'Card Details Saved',
        message: 'Updated ' + cardName + ' limit to ₹' + limit.toLocaleString('en-IN') + ' (Statement: ' + stmtDay + 'th, Due: ' + dueDay + 'th).',
        duration: 3500
      });

      if (navigator.vibrate) navigator.vibrate([30, 60]);
    }

    function updateSelectedCardBadge(acc) {
      var badge = document.getElementById('selectedCardInfoBadge');
      if (!badge) return;
      if (!acc || (!acc.startsWith('💳') && acc.toLowerCase().indexOf('card') === -1)) {
        badge.classList.add('hidden');
        return;
      }

      var meta = getCardMetadata(acc);
      var limit = meta.credit_limit || 50000;
      var safeCap = Math.round(limit * 0.30);
      var optCap = Math.round(limit * 0.15);
      var stmtDay = meta.statement_day || 15;
      var dueDay = meta.due_day || 5;
      var midCycleDay = Math.max(1, stmtDay - 3);

      var cleanName = acc.replace(/^[💳]\s*/u, '');
      var nameEl = document.getElementById('cardBadgeName');
      if (nameEl) nameEl.innerText = cleanName;
      var limEl = document.getElementById('cardBadgeLimit');
      if (limEl) limEl.innerText = 'Limit: ₹' + limit.toLocaleString('en-IN');
      var safeEl = document.getElementById('cardBadgeSafeCap');
      if (safeEl) safeEl.innerText = '₹' + safeCap.toLocaleString('en-IN');
      var optEl = document.getElementById('cardBadgeOptCap');
      if (optEl) optEl.innerText = '₹' + optCap.toLocaleString('en-IN');
      var stmtEl = document.getElementById('cardBadgeStmtDay');
      if (stmtEl) stmtEl.innerText = stmtDay + 'th';
      var dueEl = document.getElementById('cardBadgeDueDay');
      if (dueEl) dueEl.innerText = dueDay + 'th';
      var midEl = document.getElementById('cardBadgeMidCycle');
      if (midEl) midEl.innerText = midCycleDay + 'th';

      var opt1El = document.getElementById('cardBadgeOption1Span');
      var opt2El = document.getElementById('cardBadgeOption2Box');
      var isOpt2 = meta.payment_strategy && String(meta.payment_strategy).toLowerCase().indexOf('option2') !== -1;
      if (opt1El) opt1El.style.display = isOpt2 ? 'none' : '';
      if (opt2El) opt2El.style.display = isOpt2 ? '' : 'none';

      badge.classList.remove('hidden');
    }

    function hideSelectedCardBadge() {
      var badge = document.getElementById('selectedCardInfoBadge');
      if (badge) badge.classList.add('hidden');
    }

    function addAmount(val) {
      var el = document.getElementById('amount');
      var curr = parseFloat(el.value) || 0;
      el.value = curr + val;
      if (navigator.vibrate) navigator.vibrate(10);
    }

    function clearAmount() {
      document.getElementById('amount').value = '';
      document.getElementById('amount').focus();
    }

    let hudTimer = null;
    let activeErrorCardId = null;

    function showAlertHud(opts) {
      clearTimeout(hudTimer);
      activeErrorCardId = opts.targetCardId || null;

      var hud = document.getElementById('alertHud');
      var glow = document.getElementById('alertHudGlow');
      var iconWrap = document.getElementById('alertHudIconWrap');
      var icon = document.getElementById('alertHudIcon');
      var badge = document.getElementById('alertHudBadge');
      var hint = document.getElementById('alertHudHint');
      var title = document.getElementById('alertHudTitle');
      var msg = document.getElementById('alertHudMsg');
      var progress = document.getElementById('alertHudProgress');

      title.innerText = opts.title || (opts.type === 'error' ? 'Action Required' : 'Success');
      msg.innerText = opts.message || '';
      badge.innerText = opts.badge || (opts.type === 'error' ? 'ACTION REQUIRED' : 'SAVED');

      if (opts.type === 'error') {
        glow.className = 'absolute -top-10 -left-10 w-28 h-28 rounded-full bg-rose-500/25 blur-2xl pointer-events-none transition-all duration-500';
        iconWrap.className = 'w-9 h-9 rounded-xl flex items-center justify-center shrink-0 text-base shadow-inner bg-rose-500/20 border border-rose-500/40 text-rose-300 mt-0.5 animate-pulse';
        icon.innerText = '⚠️';
        badge.className = 'text-[9px] font-black uppercase tracking-widest px-2 py-0.5 rounded-md bg-rose-500/20 text-rose-300 border border-rose-500/40';
        progress.className = 'h-full bg-rose-500 w-full';
        hint.innerText = opts.targetCardId ? 'Tap to jump' : '';
        hint.style.display = opts.targetCardId ? 'inline' : 'none';
        if (navigator.vibrate) navigator.vibrate([35, 45, 35]);
      } else if (opts.type === 'success') {
        glow.className = 'absolute -top-10 -left-10 w-28 h-28 rounded-full bg-emerald-500/25 blur-2xl pointer-events-none transition-all duration-500';
        iconWrap.className = 'w-9 h-9 rounded-xl flex items-center justify-center shrink-0 text-base shadow-inner bg-emerald-500/20 border border-emerald-500/40 text-emerald-300 mt-0.5';
        icon.innerText = '⚡';
        badge.className = 'text-[9px] font-black uppercase tracking-widest px-2 py-0.5 rounded-md bg-emerald-500/20 text-emerald-300 border border-emerald-500/40';
        progress.className = 'h-full bg-emerald-500 w-full';
        hint.style.display = 'none';
        if (navigator.vibrate) navigator.vibrate([45, 80]);
      }

      hud.classList.remove('hud-hidden');
      hud.classList.add('hud-visible');

      var duration = opts.duration || 4200;
      progress.style.transition = 'none';
      progress.style.width = '100%';
      requestAnimationFrame(function() {
        requestAnimationFrame(function() {
          progress.style.transition = 'width ' + duration + 'ms linear';
          progress.style.width = '0%';
        });
      });

      hudTimer = setTimeout(hideAlertHud, duration);
    }

    function hideAlertHud() {
      clearTimeout(hudTimer);
      var hud = document.getElementById('alertHud');
      if (hud) {
        hud.classList.remove('hud-visible');
        hud.classList.add('hud-hidden');
      }
    }

    function handleHudClick() {
      if (activeErrorCardId) {
        var el = document.getElementById(activeErrorCardId);
        if (el) {
          el.scrollIntoView({ behavior: 'smooth', block: 'center' });
          if (activeErrorCardId === 'amountCard') {
            document.getElementById('amount').focus();
          }
        }
      }
    }

    function clearCardError(cardId) {
      var card = document.getElementById(cardId);
      if (card) {
        card.classList.remove('field-error', 'shake');
      }
      if (cardId === 'amountCard') {
        var b = document.getElementById('amountCardBadge');
        if (b) b.classList.add('hidden');
        var w = document.getElementById('amountWrap');
        if (w) w.classList.remove('ring-2', 'ring-rose-500/50', 'bg-rose-500/10');
      } else if (cardId === 'dateCard') {
        var b = document.getElementById('dateCardBadge');
        if (b) b.classList.add('hidden');
      } else if (cardId === 'accountCard') {
        var b = document.getElementById('accountCardBadge');
        if (b) {
          b.className = 'text-[10px] font-bold text-rose-400/90 tracking-wide transition-all';
          b.innerText = '*Required';
        }
      } else if (cardId === 'categoryCard') {
        var b = document.getElementById('categoryCardBadge');
        if (b) {
          b.className = 'text-[10px] font-bold text-rose-400/90 tracking-wide transition-all';
          b.innerText = '*Required';
        }
      }

      if (activeErrorCardId === cardId) {
        hideAlertHud();
        activeErrorCardId = null;
      }
    }

    function clearErrors() {
      ['amountCard', 'dateCard', 'accountCard', 'categoryCard'].forEach(clearCardError);
      hideAlertHud();
    }

    function highlightError(cardId, title, message, badgeText) {
      clearErrors();
      activeErrorCardId = cardId;
      var card = document.getElementById(cardId);
      if (card) {
        card.classList.add('field-error', 'shake');
        setTimeout(function() {
          card.classList.remove('shake');
        }, 450);
        card.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }

      if (cardId === 'amountCard') {
        var b = document.getElementById('amountCardBadge');
        if (b) {
          b.className = 'text-[9px] font-black uppercase tracking-wider text-rose-300 px-2 py-0.5 rounded-md bg-rose-500/25 border border-rose-500/40 animate-pulse';
          b.innerText = '⚠️ Enter Amount';
          b.classList.remove('hidden');
        }
        var w = document.getElementById('amountWrap');
        if (w) w.classList.add('ring-2', 'ring-rose-500/50', 'bg-rose-500/10');
        var inp = document.getElementById('amount');
        if (inp) inp.focus();
      } else if (cardId === 'dateCard') {
        var b = document.getElementById('dateCardBadge');
        if (b) b.classList.remove('hidden');
      } else if (cardId === 'accountCard') {
        var b = document.getElementById('accountCardBadge');
        if (b) {
          b.className = 'text-[9px] font-black uppercase tracking-wider text-rose-300 px-2 py-0.5 rounded-md bg-rose-500/25 border border-rose-500/40 animate-pulse';
          b.innerText = '⚠️ Choose Bank';
        }
      } else if (cardId === 'categoryCard') {
        var b = document.getElementById('categoryCardBadge');
        if (b) {
          b.className = 'text-[9px] font-black uppercase tracking-wider text-rose-300 px-2 py-0.5 rounded-md bg-rose-500/25 border border-rose-500/40 animate-pulse';
          b.innerText = '⚠️ Choose Category';
        }
      }

      showAlertHud({
        type: 'error',
        badge: badgeText || 'ACTION REQUIRED',
        title: title,
        message: message,
        targetCardId: cardId,
        duration: 4500
      });
    }

    var lastBankModeAccount = '';
    var lastCCSettleCard = '';
    var lastCCSettleBank = '';

    function setPaymentMode(mode) {
      clearCardError('accountCard');
      var bankBtn = document.getElementById('modeBankBtn');
      var cashBtn = document.getElementById('modeCashBtn');
      var ccSettleBtn = document.getElementById('modeCCSettleBtn');
      var bankContainer = document.getElementById('bankAccountsContainer');
      var cashBadge = document.getElementById('cashConfirmedBadge');
      var ccSettleContainer = document.getElementById('ccSettleContainer');
      var modeInput = document.getElementById('selectedPaymentMode');
      var accountInput = document.getElementById('selectedAccount');
      var amountInput = document.getElementById('amount');

      modeInput.value = mode;

      if (mode === 'cash') {
        cashBtn.className = 'py-2 px-3 rounded-lg text-xs font-black flex items-center justify-center gap-2 transition-all bg-emerald-600 text-white shadow-md shadow-emerald-600/40 border border-emerald-500';
        bankBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent';
        if (ccSettleBtn) ccSettleBtn.className = 'w-full py-2 px-3 rounded-xl text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 bg-[#101726] hover:text-white border border-slate-700/60';

        bankContainer.classList.add('hidden');
        if (ccSettleContainer) ccSettleContainer.classList.add('hidden');
        cashBadge.classList.remove('hidden');
        accountInput.value = '💵 Cash';
        amountInput.readOnly = false;
        amountInput.classList.remove('opacity-75', 'cursor-not-allowed');
        var descElCash = document.getElementById('description');
        if (descElCash && descElCash.value.indexOf('Credit card bill payment for') === 0) {
          descElCash.value = '';
          amountInput.value = '';
        }
        hideSelectedCardBadge();
        renderAccountChips();

        if (navigator.vibrate) navigator.vibrate(12);
      } else if (mode === 'cc_settle') {
        if (ccSettleBtn) ccSettleBtn.className = 'w-full py-2 px-3 rounded-xl text-xs font-black flex items-center justify-center gap-2 transition-all bg-emerald-600 text-white shadow-md shadow-emerald-600/40 border border-emerald-400';
        bankBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent';
        cashBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent';

        if (ccSettleContainer) ccSettleContainer.classList.remove('hidden');
        bankContainer.classList.remove('hidden');
        cashBadge.classList.add('hidden');
        amountInput.readOnly = true;
        amountInput.classList.add('opacity-75', 'cursor-not-allowed');

        // Auto-select Credit Card Bill Settlement category
        document.getElementById('selectedCategory').value = '💳 Credit Card Bill Settlement';
        clearCardError('categoryCard');

        var manageBtn = document.getElementById('manageAccountsBtn');
        if (manageBtn && manageBtn.parentElement) manageBtn.parentElement.classList.add('hidden');

        // Restore previous cc_settle selections for this session
        document.getElementById('selectedSettleCC').value = lastCCSettleCard || '';
        accountInput.value = lastCCSettleBank || '';
        hideSelectedCardBadge();
        if (lastCCSettleCard) {
          selectSettleCC(lastCCSettleCard);
        } else {
          amountInput.value = '';
        }
        renderCCSettleChips();
        renderAccountChips();
        if (typeof google !== 'undefined' && google.script && google.script.run) {
          google.script.run.withSuccessHandler(function(balances) {
            if (balances && typeof cardsMetadata !== 'undefined') {
              Object.keys(balances).forEach(function(k) {
                if (!cardsMetadata[k]) cardsMetadata[k] = {};
                cardsMetadata[k].current_spend = balances[k];
              });
              renderCCSettleChips();
              var curCC = document.getElementById('selectedSettleCC').value;
              if (curCC) selectSettleCC(curCC);
            }
          }).getCreditCardBalancesFromSheet();
        }

        if (navigator.vibrate) navigator.vibrate(12);
      } else if (mode === 'bank') {
        bankBtn.className = 'py-2 px-3 rounded-lg text-xs font-black flex items-center justify-center gap-2 transition-all bg-blue-600 text-white shadow-md shadow-blue-600/40 border border-blue-500';
        cashBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent';
        if (ccSettleBtn) ccSettleBtn.className = 'w-full py-2 px-3 rounded-xl text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 bg-[#101726] hover:text-white border border-slate-700/60';

        bankContainer.classList.remove('hidden');
        if (ccSettleContainer) ccSettleContainer.classList.add('hidden');
        cashBadge.classList.add('hidden');
        amountInput.readOnly = false;
        amountInput.classList.remove('opacity-75', 'cursor-not-allowed');
        var descElCash = document.getElementById('description');
        if (descElCash && descElCash.value.indexOf('Credit card bill payment for') === 0) {
          descElCash.value = '';
          amountInput.value = '';
        }

        var manageBtn = document.getElementById('manageAccountsBtn');
        if (manageBtn && manageBtn.parentElement) manageBtn.parentElement.classList.remove('hidden');

        if (document.getElementById('selectedCategory').value === '💳 Credit Card Bill Settlement') {
          document.getElementById('selectedCategory').value = '';
        }

        // Restore previous bank/card selection for this session
        var descElBank = document.getElementById('description');
        if (descElBank && descElBank.value.indexOf('Credit card bill payment for') === 0) {
          descElBank.value = '';
          amountInput.value = '';
        }
        accountInput.value = lastBankModeAccount || '';
        if (accountInput.value) {
          updateSelectedCardBadge(accountInput.value);
        } else {
          hideSelectedCardBadge();
        }
        renderAccountChips();

        if (navigator.vibrate) navigator.vibrate(10);
      }
    }

    function renderCCSettleChips() {
      var container = document.getElementById('ccSettleChips');
      if (!container) return;
      var cards = (typeof paymentAccounts !== 'undefined' && Array.isArray(paymentAccounts))
        ? paymentAccounts.filter(function(acc) { return acc.indexOf('💳') !== -1 || (typeof cardsMetadata !== 'undefined' && cardsMetadata[acc]); })
        : [];
      if (cards.length === 0) {
        container.innerHTML = '<div class="text-xs text-slate-400 italic py-1">No credit cards configured.</div>';
        return;
      }
      var selected = document.getElementById('selectedSettleCC').value;
      container.innerHTML = cards.map(function(cardName) {
        var isSel = cardName === selected;
        var cls = isSel
          ? 'chip-selected py-2 px-3 rounded-xl text-xs font-bold text-left flex items-center justify-between'
          : 'chip-btn py-2 px-3 rounded-xl text-xs font-medium text-left text-slate-300 flex items-center justify-between';
        var meta = (typeof cardsMetadata !== 'undefined' && cardsMetadata[cardName]) ? cardsMetadata[cardName] : null;
        var bal = meta && meta.current_spend ? Number(meta.current_spend) : 0;
        var balText = bal > 0 ? '<span class="text-[11px] font-bold text-emerald-300">₹' + bal.toLocaleString('en-IN') + '</span>' : '';
        var safeAttr = cardName.replace(/"/g, '&quot;');
        return '<button type="button" data-card="' + safeAttr + '" onclick="selectSettleCC(this.dataset.card)" class="' + cls + '"><span>' + cardName + '</span>' + balText + '</button>';
      }).join('');
    }

    function selectSettleCC(cardName) {
      lastCCSettleCard = cardName;
      document.getElementById('selectedSettleCC').value = cardName;
      var meta = (typeof cardsMetadata !== 'undefined' && cardsMetadata[cardName]) ? cardsMetadata[cardName] : null;
      var bal = meta && meta.current_spend ? Number(meta.current_spend) : 0;
      var amountInput = document.getElementById('amount');
      amountInput.value = bal > 0 ? bal : '';
      amountInput.readOnly = true;
      clearCardError('amountCard');

      var descInput = document.getElementById('description');
      var cleanCardName = cardName.replace(/^[💳🏦💵📱]\s*/u, '').trim();
      descInput.value = 'Credit card bill payment for ' + cleanCardName;

      renderCCSettleChips();
      if (navigator.vibrate) navigator.vibrate(10);
    }

    function deselectAll() {
      // 1. Clear Amount
      document.getElementById('amount').value = '';

      // 2. Clear Description
      document.getElementById('description').value = '';

      // 3. Deselect Payment Mode & Bank Account
      document.getElementById('selectedPaymentMode').value = '';
      document.getElementById('selectedAccount').value = '';

      var bankBtn = document.getElementById('modeBankBtn');
      var cashBtn = document.getElementById('modeCashBtn');
      if (bankBtn) bankBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent';
      if (cashBtn) cashBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent';

      var bankContainer = document.getElementById('bankAccountsContainer');
      if (bankContainer) bankContainer.classList.remove('hidden');

      var cashBadge = document.getElementById('cashConfirmedBadge');
      if (cashBadge) cashBadge.classList.add('hidden');

      hideSelectedCardBadge();
      renderAccountChips();

      // 4. Deselect Category
      document.getElementById('selectedCategory').value = '';
      var catButtons = document.getElementById('categoryGroup').getElementsByTagName('button');
      for (var j = 0; j < catButtons.length; j++) {
        catButtons[j].classList.remove('chip-selected');
        catButtons[j].classList.add('text-slate-300');
      }

      // 5. Reset Calendar to Today
      selectToday();

      // 6. Clear errors
      clearErrors();
    }

    function selectAccount(btn, acc) {
      clearCardError('accountCard');
      var currentMode = document.getElementById('selectedPaymentMode') ? document.getElementById('selectedPaymentMode').value : 'bank';
      if (currentMode === 'cc_settle') {
        lastCCSettleBank = acc;
      } else {
        lastBankModeAccount = acc;
        if (currentMode !== 'bank') setPaymentMode('bank');
      }

      document.getElementById('selectedAccount').value = acc;
      renderAccountChips();
      updateSelectedCardBadge(acc);
      if (navigator.vibrate) navigator.vibrate(10);
    }

    function selectCategory(btn, cat) {
      clearCardError('categoryCard');
      var group = document.getElementById('categoryGroup');
      var buttons = group.getElementsByTagName('button');
      for (var i = 0; i < buttons.length; i++) {
        buttons[i].classList.remove('chip-selected');
        buttons[i].classList.add('text-slate-300');
      }
      btn.classList.add('chip-selected');
      btn.classList.remove('text-slate-300');
      document.getElementById('selectedCategory').value = cat;

      var ccPanel = document.getElementById('ccSettlementPanel');
      if (cat === '💳 Credit Card Bill Settlement') {
        ccPanel.classList.remove('hidden');
        renderSettlementCards();
      } else {
        ccPanel.classList.add('hidden');
        document.getElementById('selectedSettlementCard').value = '';
        document.getElementById('payFullBillCheckbox').checked = false;
      }
      if (navigator.vibrate) navigator.vibrate(10);
    }

    function renderSettlementCards() {
      var container = document.getElementById('ccSettlementChips');
      var cards = (typeof paymentAccounts !== 'undefined' && Array.isArray(paymentAccounts))
        ? paymentAccounts.filter(function(acc) { return acc.indexOf('💳') !== -1 || (typeof cardsMetadata !== 'undefined' && cardsMetadata[acc]); })
        : [];
      if (cards.length === 0) {
        container.innerHTML = '<div class="text-xs text-slate-400 italic py-1">No credit cards configured.</div>';
        return;
      }
      var selected = document.getElementById('selectedSettlementCard').value || cards[0];
      document.getElementById('selectedSettlementCard').value = selected;
      container.innerHTML = cards.map(function(cardName) {
        var isSel = cardName === selected;
        var cls = isSel
          ? 'chip-selected py-2 px-3 rounded-xl text-xs font-bold text-left flex items-center justify-between'
          : 'chip-btn py-2 px-3 rounded-xl text-xs font-medium text-left text-slate-300 flex items-center justify-between';
        var safeAttr = cardName.replace(/"/g, '&quot;');
        return '<button type="button" data-card="' + safeAttr + '" onclick="selectSettlementCard(this.dataset.card)" class="' + cls + '"><span>' + cardName + '</span></button>';
      }).join('');
      toggleFullBillAmount();
    }

    function selectSettlementCard(cardName) {
      document.getElementById('selectedSettlementCard').value = cardName;
      var descInput = document.getElementById('description');
      if (!descInput.value || descInput.value.indexOf('Credit card bill payment for') === 0) {
        descInput.value = 'Credit card bill payment for ' + cardName;
      }
      renderSettlementCards();
    }

    function toggleFullBillAmount() {
      var cb = document.getElementById('payFullBillCheckbox');
      var cardName = document.getElementById('selectedSettlementCard').value;
      var preview = document.getElementById('fullBillPreview');
      var meta = (typeof cardsMetadata !== 'undefined' && cardsMetadata[cardName]) ? cardsMetadata[cardName] : null;
      var bal = meta && meta.current_spend ? Number(meta.current_spend) : 0;
      if (bal > 0) {
        preview.textContent = '₹' + bal.toLocaleString('en-IN');
      } else {
        preview.textContent = '';
      }
      if (cb.checked && bal > 0) {
        document.getElementById('amount').value = bal;
        clearCardError('amountCard');
      }
    }

    function handleFormSubmit(e) {
      e.preventDefault();

      // 1. Validate Amount
      var amount = document.getElementById('amount').value;
      if (!amount || isNaN(amount) || parseFloat(amount) <= 0) {
        highlightError('amountCard', 'Enter Valid Amount', 'Please input an expense amount greater than ₹0.', 'AMOUNT REQUIRED');
        return;
      }

      // 2. Validate Payment Option & Account
      var account = document.getElementById('selectedAccount').value;
      var mode = document.getElementById('selectedPaymentMode').value;
      if (!account || account.trim() === '') {
        if (mode === 'bank') {
          highlightError('accountCard', 'Select Debited Bank', 'Please select which bank account (HDFC, Federal, SBI, or Slice) was used.', 'BANK REQUIRED');
        } else {
          highlightError('accountCard', 'Choose Payment Option', 'Select Cash or choose a debited bank account.', 'PAYMENT OPTION REQUIRED');
        }
        return;
      }

      // 3. Validate Category
      var category = document.getElementById('selectedCategory').value;
      if (!category || category.trim() === '') {
        highlightError('categoryCard', 'Select Spending Category', 'Tap one of the 10 categories (Food, Bills, Shopping, etc.).', 'CATEGORY REQUIRED');
        return;
      }

      // 4. Validate Date
      var date = document.getElementById('txDate').value;
      if (!date || date.trim() === '') {
        highlightError('dateCard', 'Select Transaction Date', 'Choose the date this expense was incurred.', 'DATE REQUIRED');
        return;
      }

      var payload = {
        amount: amount,
        type: document.getElementById('selectedType').value,
        account: account,
        category: category,
        description: document.getElementById('description').value,
        date: date,
        dateFriendly: document.getElementById('activeDateDisplay').innerText
      };

      var submitBtn = document.getElementById('submitBtn');
      if (submitBtn) {
        submitBtn.disabled = true;
        submitBtn.innerHTML = '<span>⏳ Logging...</span>';
      }

      if (typeof google !== 'undefined' && google.script && google.script.run) {
        google.script.run
          .withSuccessHandler(function(res) {
            if (submitBtn) {
              submitBtn.disabled = false;
              submitBtn.innerHTML = '<span>⚡ Log Expense</span>';
            }
            showSuccessModal(payload);
          })
          .withFailureHandler(function(err) {
            if (submitBtn) {
              submitBtn.disabled = false;
              submitBtn.innerHTML = '<span>⚡ Log Expense</span>';
            }
            alert('Error saving expense: ' + err);
          })
          .logExpenseFromWebApp(payload);
      } else {
        if (submitBtn) {
          submitBtn.disabled = false;
          submitBtn.innerHTML = '<span>⚡ Log Expense</span>';
        }
        showSuccessModal(payload);
      }
    }

    let modalTimer = null;
    let modalCountdownTimer = null;

    function showSuccessModal(data) {
      // 1. Populate modal fields
      var numAmt = parseFloat(data.amount) || 0;
      var formattedAmt = numAmt.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      document.getElementById('modalAmount').innerText = formattedAmt;
      document.getElementById('modalDate').innerText = data.dateFriendly || data.date;
      document.getElementById('modalCategory').innerText = data.category;
      document.getElementById('modalAccount').innerText = data.account;

      var descRow = document.getElementById('modalDescRow');
      var descEl = document.getElementById('modalDescription');
      if (data.description && data.description.trim() !== '') {
        descEl.innerText = data.description.trim();
        descRow.classList.remove('hidden');
      } else {
        descRow.classList.add('hidden');
      }

      // 2. Open modal with smooth spring entrance
      var modal = document.getElementById('successModal');
      var card = document.getElementById('successCard');
      modal.classList.remove('hidden', 'pointer-events-none');
      void modal.offsetWidth; // Force reflow
      modal.classList.remove('opacity-0');
      modal.classList.add('opacity-100');
      card.classList.remove('scale-95');
      card.classList.add('scale-100');

      if (navigator.vibrate) navigator.vibrate([40, 70, 40]);

      // 3. Countdown timer for auto-dismiss (6 seconds)
      var secondsLeft = 6;
      var countdownEl = document.getElementById('modalCountdown');
      if (countdownEl) countdownEl.innerText = secondsLeft + 's';

      clearInterval(modalCountdownTimer);
      modalCountdownTimer = setInterval(function() {
        secondsLeft--;
        if (countdownEl) countdownEl.innerText = secondsLeft + 's';
        if (secondsLeft <= 0) {
          clearInterval(modalCountdownTimer);
        }
      }, 1000);

      clearTimeout(modalTimer);
      modalTimer = setTimeout(closeSuccessModal, 6000);
    }

    function closeSuccessModal() {
      clearTimeout(modalTimer);
      clearInterval(modalCountdownTimer);

      var modal = document.getElementById('successModal');
      var card = document.getElementById('successCard');
      if (!modal) return;

      modal.classList.remove('opacity-100');
      modal.classList.add('opacity-0');
      if (card) {
        card.classList.remove('scale-100');
        card.classList.add('scale-95');
      }

      setTimeout(function() {
        modal.classList.add('hidden', 'pointer-events-none');
        // Clean reset form for immediate next entry
        deselectAll();
        // Focus on amount for the next entry
        var amtInput = document.getElementById('amount');
        if (amtInput) amtInput.focus();
      }, 250);
    }
  </script>
</body>
</html>
`;
}

/**
 * Explains how to deploy and open the Bespoke Web App
 */
function showWebAppDeploymentInstructions() {
  const ui = SpreadsheetApp.getUi();
  const htmlContent = `
    <!DOCTYPE html>
    <html>
      <body style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; padding: 18px; color: #0f172a; line-height: 1.5;">
        <h2 style="color: #059669; margin-top: 0;">🚀 Deploy Your Bespoke FinTech Mobile Web App</h2>
        <p>This bypasses Google Forms completely and gives you a <strong>dark-mode FinTech app</strong> on your phone!</p>
        
        <h4 style="margin: 12px 0 6px 0; color: #1e293b;">How to get your Web App link (takes 20 seconds):</h4>
        <ol style="padding-left: 20px; font-size: 13px;">
          <li>In your Google Sheet menu, click <strong>Extensions > Apps Script</strong>.</li>
          <li>In the top right corner of Apps Script, click the blue <strong>"Deploy"</strong> button $\rightarrow$ <strong>"New deployment"</strong>.</li>
          <li>Click the gear icon ⚙️ next to "Select type" $\rightarrow$ choose <strong>"Web app"</strong>.</li>
          <li>Set <strong>Execute as:</strong> "Me" and <strong>Who has access:</strong> "Anyone" (or Anyone with Google Account).</li>
          <li>Click <strong>Deploy</strong>.</li>
          <li>Copy the <strong>Web App URL</strong> and open it on your phone!</li>
          <li>Tap <strong>"Add to Home Screen"</strong> on Safari/Chrome.</li>
        </ol>
      </body>
    </html>
  `;
  ui.showModalDialog(
    HtmlService.createHtmlOutput(htmlContent).setWidth(500).setHeight(360),
    "Expenso Mobile App Deployment",
  );
}


/**
 * Helper: retrieves non-empty unique values from a column range
 */
function getColumnValues(sheet, colLetter, startRow) {
  const lastRow = sheet.getLastRow();
  if (lastRow < startRow) return [];
  const range = sheet.getRange(colLetter + startRow + ':' + colLetter + lastRow);
  const values = range.getValues();
  return [...new Set(values.map(r => String(r[0]).trim()).filter(v => v.length > 0))];
}
