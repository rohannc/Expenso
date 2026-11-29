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
    folderName: "Expenso Vault",
    fileName: "expenso_master_transactions.jsonl"
  },
  calendar: {
    calendarId: "primary",
    reminderTime: "09:00"
  }
};

const PAYMENT_STRATEGIES = {
  two_part: "Two-Part Payment",
  single_payment: "Single Due-Date Payment"
};

const EXPENSE_ROW_ALIGNMENTS = [
  "center", "center", "right", "left", "left", "left", "left", "center", "left", "left", "left"
];
const CARD_ROW_ALIGNMENTS = [
  "left", "right", "right", "right", "center", "center", "right", "right",
  "center", "center", "center", "center", "center"
];

function paymentStrategy_(value) {
  const normalized = String(value || "").trim().toLowerCase();
  return ["single_payment", "option2", PAYMENT_STRATEGIES.single_payment.toLowerCase()].includes(normalized)
    ? "single_payment" : "two_part";
}

// Custom Menu added when Google Sheet opens
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('💳 Expenso')
    .addItem('1. 📱 Open Mobile Web App', 'showWebAppDeploymentInstructions_')
    .addItem('2. 🔄 Sync Transactions to Drive Vault Now', 'syncTrackerNow_')
    .addItem('3. ⚡ Setup All Automated Triggers & Reminders', 'setupAllAutomatedTriggers_')
    .addItem('4. 🔄 Rebuild Sheet from Drive Vault', 'rebuildSheetFromVault_')
    .addToUi();
}

/**
 * ==============================================================================
 * WEB APP HANDLER (Serves the high-end mobile FinTech interface)
 * ==============================================================================
 */
function doGet() {
  const configured = String(PropertiesService.getScriptProperties().getProperty("EXPENSO_ICON_URL") || "").trim();
  const iconUrl = /^https:\/\/[^\s"'<>]+\.png(?:[?#][^\s"'<>]*)?$/i.test(configured) ? configured : "";
  const output = HtmlService.createHtmlOutput(getFintechAppHtml_(iconUrl))
    .setTitle("Expenso — The Expense Tracker")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");

  if (iconUrl) output.setFaviconUrl(iconUrl);
  return output;
}

/**
 * Backend API: Called asynchronously by the Web App to log transactions
 */
function logExpenseFromWebApp(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = getTracker_();
    const raw = ss.getSheetByName("Raw_Expenses");
    const amount = Number(data.amount);
    const date = String(data.date || "");
    const account = String(data.account || "").trim();
    const category = String(data.category || "").trim();
    const id = String(data.id || "");
    const settings = expenseSettings_(ss);
    const paymentAccount = settings.accounts.find(item => item.name === account);
    if (!Number.isFinite(amount) || amount <= 0 || !/^\d{4}-\d{2}-\d{2}$/.test(date) ||
        !Number.isFinite(Date.parse(date)) || new Date(date).toISOString().slice(0, 10) !== date ||
        !/^[a-zA-Z0-9-]{16,80}$/.test(id) ||
        !paymentAccount ||
        category === BILL_PAYMENT_CATEGORY || !settings.categories.includes(category)) {
      return { success: false, error: "Check the amount, date, category and accounts before saving." };
    }
    const headers = ["Transaction ID", "Transaction Type", "Destination Card"];
    if (raw.getLastColumn() < 11) {
      ensureColumns_(raw, 11);
      raw.getRange(1, 9, 1, 3).setValues([headers]);
    }
    const last = raw.getLastRow();
    if (last > 1 && raw.getRange(2, 9, last - 1).createTextFinder(id).matchEntireCell(true).findNext()) {
      return { success: true };
    }
    const timestamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "yyyy-MM-dd HH:mm:ss");
    const row = [timestamp, date, amount, category, account, String(data.description || ""),
      String(data.tags || ""), date.slice(0, 7), id, "Expense", ""];
    const index = last + 1;
    if (index > raw.getMaxRows()) raw.insertRowsAfter(raw.getMaxRows(), 100);
    styleTrackerRows_(raw, index, 1, 1, EXPENSE_ROW_ALIGNMENTS, 27).setNumberFormats([
      ["@", "@", settings.currencyFormat, "@", "@", "@", "@", "@", "@", "@", "@"]
    ]).setValues([row.map(sheetLiteral_)]);
    SpreadsheetApp.flush();
    queueTrackerSync_();
    if (paymentAccount.type === "Credit") {
      try {
        refreshCardTransactions_(ss, ledgerRows_(raw), billRows_(ss), settings.currencyFormat);
        SpreadsheetApp.flush();
      } catch (error) {
        Logger.log("Credit card transaction report refresh is queued: " + error);
        return { success: true, cardReportPending: true };
      }
    }
    return { success: true };
  } catch (err) {
    return { success: false, error: String(err) };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function sheetLiteral_(value) {
  return typeof value === "string" && /^[=+@'-]/.test(value) ? "'" + value : value;
}

function getTracker_() {
  const id = PropertiesService.getScriptProperties().getProperty("EXPENSO_SHEET_ID");
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (id && active && active.getId() !== id) {
    throw new Error("This copy still has another spreadsheet's settings. Reset the copied bindings before setup.");
  }
  const sheet = active || (id ? SpreadsheetApp.openById(id) : null);
  if (!sheet) throw new Error("Open the tracker and run Setup All Automated Triggers & Reminders.");
  return sheet;
}

function saveAccountSetting(change) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = getTracker_();
    const sheet = ss.getSheetByName("Settings_and_Categories");
    const name = String(change.name || "").trim();
    if (!name || name.length > 80 || name === "💵 Cash") throw new Error("Invalid account name.");
    const records = sheet.getRange(2, 4, Math.max(1, sheet.getLastRow() - 1), 2).getValues();
    const index = records.findIndex(row => String(row[0]).toLowerCase() === name.toLowerCase());
    const isCardChange = Boolean(change.card) || (change.action === "archive" && index >= 0 &&
      /^(Archived )?Credit$/.test(String(records[index][1])));
    if (change.action === "archive") {
      if (index < 0) throw new Error("Account is missing.");
      sheet.getRange(index + 2, 5).setValue("Archived " + records[index][1].replace(/^Archived /, ""));
    } else if (change.action === "add" || change.action === "edit") {
      const type = change.card ? "Credit" : "Bank Account";
      if (change.action === "add" && index >= 0 && !records[index][1].startsWith("Archived ")) {
        throw new Error("An account with this name already exists.");
      }
      if (change.action === "edit" && index < 0) throw new Error("Account is missing.");
      if (change.card) {
        const { credit_limit: limit, statement_day: statement, due_day: due } = change.card;
        if (!Number.isFinite(limit) || limit <= 0 || ![statement, due].every(day =>
          Number.isInteger(day) && day >= 1 && day <= 31)) throw new Error("Check the card limit and billing days.");
        billRegister_(ss);
        const cards = ss.getSheetByName("Credit_Cards");
        ensureColumns_(cards, CARD_ROW_ALIGNMENTS.length);
        const names = cards.getRange(6, 1, Math.max(1, cards.getLastRow() - 5)).getValues().flat();
        let row = names.indexOf(name) + 6;
        if (row === 5) {
          const total = names.indexOf("TOTAL PORTFOLIO");
          const placeholder = names[0]?.startsWith("No credit cards");
          row = placeholder ? 6 : total >= 0 ? total + 6 : 6;
          if (!placeholder && total >= 0) cards.insertRowsBefore(row, 1);
          else cards.getRange(row, 1, 1, CARD_ROW_ALIGNMENTS.length).breakApart().clearContent();
          if (total >= 0) {
            const totalRow = row + 1;
            for (const col of ["B", "C", "D", "G", "H"]) {
              cards.getRange(col + totalRow).setFormula("=SUM(" + col + "6:" + col + row + ")");
            }
            cards.getRange("E" + totalRow).setFormula("=IFERROR(C" + totalRow + "/B" + totalRow + ",0)");
            cards.getRange("F" + totalRow).setFormula(cardCibilStatusFormula_(totalRow));
          }
          cards.getRange(row, 1).setValue(sheetLiteral_(name));
          cards.getRange(row, 3, 1, 6).setFormulas([[
            cardBalanceFormula_(row),
            "=B"+row+"-C"+row, "=IFERROR(C"+row+"/B"+row+",0)",
            cardCibilStatusFormula_(row), "=B"+row+"*0.30", "=B"+row+"*0.15"
          ]]);
        } else {
          cards.getRange(row, 6).setFormula(cardCibilStatusFormula_(row));
        }
        const { currencyFormat } = expenseSettings_(ss);
        const wholeCurrency = currencyFormat.replace(/\.00\b/g, "");
        const dayFormat = '0" of month"';
        styleTrackerRows_(cards, row, 1, 1, CARD_ROW_ALIGNMENTS, 29, { firstDataRow: 6 })
          .setNumberFormats([[
            "@", wholeCurrency, currencyFormat, currencyFormat, "0.0%", "General", wholeCurrency, wholeCurrency,
            dayFormat, dayFormat, "dd mmm yyyy", "@", "General"
          ]])
          .setFontWeights([[
            "bold", "normal", "bold", "normal", "bold", "bold", "normal", "normal",
            "normal", "normal", "bold", "normal", "normal"
          ]]);
        cards.getRange(row, 2).setValue(limit);
        const strategy = paymentStrategy_(change.card.preferred_strategy || cards.getRange(row, 12).getValue());
        const label = PAYMENT_STRATEGIES[strategy];
        cards.getRange(row, 9, 1, 2).setValues([[statement, due]]);
        setCardReminderCells_(cards, row);
        cards.getRange(row, 12).setValue(label).setHorizontalAlignment("center")
          .setDataValidation(SpreadsheetApp.newDataValidation()
            .requireValueInList(Object.values(PAYMENT_STRATEGIES), true).setAllowInvalid(false).build());
      }
      if (change.action === "add") {
        const free = records.findIndex(row => !row[0]);
        const row = index >= 0 ? index + 2 : free >= 0 ? free + 2 : sheet.getLastRow() + 1;
        if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 1);
        styleTrackerRows_(sheet, row, 4, 1, ["left", "center"], 24)
          .setFontWeights([["normal", "bold"]]).setValues([[sheetLiteral_(name), type]]);
      }
    } else throw new Error("Unknown account action.");
    SpreadsheetApp.flush();
    const settings = getAppSettings();
    if (isCardChange) {
      try {
        reconcileCreditCardReminders_(ss.getId(), settings, false);
      } catch (error) {
        Logger.log("Could not refresh Calendar after saving the card: " + error);
        settings.calendarPending = true;
      }
    }
    return settings;
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function expenseSettings_(ss) {
  const sheet = ss.getSheetByName("Settings_and_Categories");
  const values = sheet.getRange(2, 1, Math.max(1, sheet.getLastRow() - 1), 8).getValues();
  const profile = Object.fromEntries(values.filter(row => row[6]).map(row => [row[6], row[7]]));
  return {
    categories: values.map(row => row[0]).filter(item => item && item !== "TOTAL MONTHLY BUDGET"),
    accounts: values.filter(row => row[3] && !String(row[4]).startsWith("Archived "))
      .map(row => ({ name: row[3], type: row[4] })),
    currencySymbol: profile["Currency Symbol"] || "₹",
    locale: profile["Locale"] || "en-IN",
    currencyFormat: profile["Currency Format"] || EXPENSO_CONFIG.currency.format
  };
}

function trackerCards_(ss) {
  const cards = ss.getSheetByName("Credit_Cards");
  const width = Math.min(cards.getMaxColumns(), 12);
  const rows = cards.getRange(6, 1, Math.max(1, cards.getLastRow() - 5), width).getValues();
  const stop = rows.findIndex(row => !row[0] || typeof row[1] !== "number" || row[0] === "TOTAL PORTFOLIO");
  return rows.slice(0, stop < 0 ? rows.length : stop).map(row => ({
    name: row[0], credit_limit: row[1], current_spend: row[2], statement_day: parseInt(row[8], 10),
    due_day: parseInt(row[9], 10), preferred_strategy: paymentStrategy_(row[11])
  }));
}

function getAppSettings() {
  const ss = getTracker_();
  const settings = expenseSettings_(ss);
  const active = new Set(settings.accounts.map(account => account.name));
  return { ...settings, cards: trackerCards_(ss).filter(card => active.has(card.name)) };
}

function queueTrackerSync_(refreshReminders = false) {
  try {
    const properties = PropertiesService.getScriptProperties();
    properties.setProperty("EXPENSO_SYNC_PENDING", "true");
    if (refreshReminders) properties.setProperty("EXPENSO_REMINDERS_PENDING", "true");
  } catch (error) {
    // Daily Drive backup and monthly reminder scheduling still read the saved row.
    Logger.log("Could not flag background sync: " + error);
  }
}

/**
 * Backend API: Returns list of configured categories from Settings_and_Categories Column A
 */
function getCategoriesFromSheet() {
  try {
    const ss = getTracker_();
    const settingsSheet = ss.getSheetByName("Settings_and_Categories");
    if (!settingsSheet) return [];
    const cats = getColumnValues_(settingsSheet, "A", 2);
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
    const ss = getTracker_();
    const settingsSheet = ss.getSheetByName("Settings_and_Categories");
    if (!settingsSheet) return {};
    const pairs = settingsSheet.getRange(2, 7, settingsSheet.getLastRow() - 1, 2).getValues();
    return Object.fromEntries(pairs.filter(row => row[0]));
  } catch (e) {
    return {};
  }
}

/**
 * Backend API: Returns list of configured payment accounts/cards from Settings_and_Categories
 */
function getPaymentAccountsFromSheet() {
  try {
    const ss = getTracker_();
    const settingsSheet = ss.getSheetByName("Settings_and_Categories");
    if (!settingsSheet) return [];
    const accounts = getColumnValues_(settingsSheet, "D", 2);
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
  return Object.fromEntries(getAppSettings().cards.map(card => [card.name, Number(card.current_spend) || 0]));
}

function getCategorizedPaymentAccountsFromSheet() {
  try {
    const ss = getTracker_();
    const settingsSheet = ss.getSheetByName("Settings_and_Categories");
    if (!settingsSheet) return { bank_accounts: [], credit: [], wallet: [] };
    const accounts = getColumnValues_(settingsSheet, "D", 2);
    const categories = getColumnValues_(settingsSheet, "E", 2);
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

const BILL_PAYMENT_SHEET = "Card_Bill_Payments";
const BILL_PAYMENT_CATEGORY = "💳 Credit Card Bill Settlement";
const BILL_PAYMENT_TYPE = "Card Bill Payment";
const BILL_PAYMENT_HEADERS = ["Due Cycle", "Credit Card", "Paid On", "Payment Amount", "Paid From",
  "Notes", "Status", "Recorded At", "Payment ID", "Covered Due Cycles"];

function cardBalanceFormula_(row) {
  return '=SUMIFS(Raw_Expenses!C:C,Raw_Expenses!E:E,A' + row + ',Raw_Expenses!J:J,"<>Settlement")' +
    '-SUMIFS(Raw_Expenses!C:C,Raw_Expenses!K:K,A' + row + ',Raw_Expenses!J:J,"Settlement")' +
    '-SUMIF(Card_Bill_Payments!B:B,A' + row + ',Card_Bill_Payments!D:D)';
}

function cardCibilStatusFormula_(row) {
  return '=IF(C' + row + '<=0,"⚪ No Spends",IF(E' + row + '<=0.15,"🟢 Optimal (<15%)",' +
    'IF(E' + row + '<=0.30,"🟡 Caution (15-30%)","🔴 High Risk (>30%)")))';
}

function setCardReminderCells_(cards, row) {
  ensureColumns_(cards, 13);
  const dateFor = (column, offset) => 'DATE(YEAR(TODAY()),MONTH(TODAY())+' + offset +
    ',MIN(' + column + row + ',DAY(EOMONTH(TODAY(),' + offset + '))))-3';
  const paid = month => '(COUNTIFS(Card_Bill_Payments!J:J,"*|"&TEXT(' + month +
    ',"yyyy-mm")&"|*",Card_Bill_Payments!B:B,A' + row + ')+COUNTIFS(Card_Bill_Payments!A:A,TEXT(' + month +
    ',"yyyy-mm"),Card_Bill_Payments!B:B,A' + row + ',Card_Bill_Payments!G:G,"Paid",Card_Bill_Payments!J:J,""))';
  const eligibleDates = [0, 1, 2].map(offset => {
    const due = dateFor("J", offset);
    const month = 'EDATE(TODAY(),' + offset + ')';
    return 'IF(AND(TODAY()<=' + due + ',' + paid(month) + '=0),' + due + ',DATE(9999,1,1))';
  });
  for (const offset of [0, 1]) {
    const statement = dateFor("I", offset);
    eligibleDates.push('IF(AND(L' + row + '<>"' + PAYMENT_STRATEGIES.single_payment +
      '",TODAY()<=' + statement + '),' + statement + ',DATE(9999,1,1))');
  }
  const earliest = 'MIN(' + eligibleDates.join(",") + ')';
  cards.getRange(row, 11).setFormula('=IF(' + earliest + '=DATE(9999,1,1),"",' + earliest + ')')
    .setNumberFormat("dd mmm yyyy");
  cards.getRange(5, 13).setValue("Bill Payment Record").setHorizontalAlignment("center");
  if (cards.getColumnWidth(13) < 250) cards.setColumnWidth(13, 250);
  const partial = 'COUNTIFS(Card_Bill_Payments!A:A,TEXT(TODAY(),"yyyy-mm"),Card_Bill_Payments!B:B,A' +
    row + ',Card_Bill_Payments!G:G,"Partial")';
  cards.getRange(row, 13).setFormula('=TEXT(TODAY(),"mmm yyyy") & " · " & IF(' + paid('TODAY()') +
    '>0,"Paid",IF(' + partial + '>0,"Partial payment logged","No payment logged"))')
    .setHorizontalAlignment("center");
}

function ensureColumns_(sheet, count) {
  const current = sheet.getMaxColumns();
  if (current < count) sheet.insertColumnsAfter(current, count - current);
}

function styleTrackerRows_(sheet, row, column, count, alignments, height, { firstDataRow = 2, wrap = false } = {}) {
  const backgrounds = Array.from({ length: count }, (_, index) =>
    alignments.map(() => (row + index - firstDataRow) % 2 === 0 ? "#FAF8FD" : "#F1EDF8"));
  sheet.setRowHeights(row, count, height);
  return sheet.getRange(row, column, count, alignments.length)
    .setFontFamily("Aptos").setFontSize(9).setFontColor("#221638").setFontWeight("normal")
    .setVerticalAlignment("middle").setHorizontalAlignments(backgrounds.map(() => alignments))
    .setBackgrounds(backgrounds).setWrap(wrap)
    .setBorder(true, true, true, true, true, true, "#E2E8F0", SpreadsheetApp.BorderStyle.SOLID);
}

function billRegister_(ss) {
  let sheet = ss.getSheetByName(BILL_PAYMENT_SHEET);
  if (sheet) return sheet;
  sheet = ss.insertSheet(BILL_PAYMENT_SHEET);
  sheet.getRange(1, 1, 1, BILL_PAYMENT_HEADERS.length).setValues([BILL_PAYMENT_HEADERS])
    .setBackground("#342447").setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
  sheet.hideColumns(8, 3);
  [115, 235, 115, 165, 225, 290, 90, 165, 265, 165].forEach((width, i) => sheet.setColumnWidth(i + 1, width));
  const cards = ss.getSheetByName("Credit_Cards");
  if (cards && cards.getLastRow() >= 6) {
    const entries = cards.getRange(6, 1, cards.getLastRow() - 5, 2).getValues();
    for (let i = 0; i < entries.length && typeof entries[i][1] === "number" && entries[i][0] !== "TOTAL PORTFOLIO"; i++) {
      const row = 6 + i;
      cards.getRange(row, 3).setFormula(cardBalanceFormula_(row));
      const days = cards.getRange(row, 9, 1, 2).getValues()[0].map(value => parseInt(value, 10));
      if (days.every(day => day >= 1 && day <= 31)) {
        cards.getRange(row, 9, 1, 2).setValues([days]).setNumberFormat('0" of month"');
        cards.getRange(row, 12).setValue(PAYMENT_STRATEGIES[paymentStrategy_(cards.getRange(row, 12).getValue())]);
        setCardReminderCells_(cards, row);
      }
    }
  }
  return sheet;
}

function billRows_(ss) {
  const sheet = ss.getSheetByName(BILL_PAYMENT_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const zone = ss.getSpreadsheetTimeZone();
  const width = Math.min(sheet.getMaxColumns(), BILL_PAYMENT_HEADERS.length);
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, width)
    .getValues().filter(row => row.some(value => value !== "")).map(row => {
      for (const [index, pattern] of [[0, "yyyy-MM"], [2, "yyyy-MM-dd"], [7, "yyyy-MM-dd HH:mm:ss"]]) {
        if (row[index] instanceof Date) row[index] = Utilities.formatDate(row[index], zone, pattern);
      }
      return row;
    });
}

function validBillCycle_(cycle) {
  return /^\d{4}-(0[1-9]|1[0-2])$/.test(cycle);
}

function validPaymentDate_(date) {
  return /^\d{4}-\d{2}-\d{2}$/.test(date) && Number.isFinite(Date.parse(date)) &&
    new Date(date).toISOString().slice(0, 10) === date;
}

function validPaymentId_(id) {
  return /^[a-zA-Z0-9-]{16,80}$/.test(id);
}

function billRecord_(row) {
  const values = [row[7], row[2], row[3], BILL_PAYMENT_CATEGORY, row[4], row[5], "",
    row[2].slice(0, 7), row[8], BILL_PAYMENT_TYPE, row[1]];
  return { ...Object.fromEntries(ledgerKeys_().map((key, i) => [key, values[i]])), "Billing Cycle": row[0],
    "Payment Status": row[6], "Covered Due Cycles": row[9] || "" };
}

function appendBillRows_(ss, rows, currencyFormat) {
  if (!rows.length) return;
  const sheet = billRegister_(ss);
  ensureColumns_(sheet, BILL_PAYMENT_HEADERS.length);
  if (sheet.getLastColumn() < BILL_PAYMENT_HEADERS.length) {
    sheet.getRange(1, 1, 1, BILL_PAYMENT_HEADERS.length).setValues([BILL_PAYMENT_HEADERS]);
  }
  const start = sheet.getLastRow() + 1;
  const end = start + rows.length - 1;
  if (end > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), end - sheet.getMaxRows());
  const formats = ["@", "@", "@", currencyFormat, "@", "@", "@", "@", "@", "@"];
  styleTrackerRows_(sheet, start, 1, rows.length,
    ["center", "left", "center", "right", "left", "left", "center", "center", "left", "left"], 40, { wrap: true })
    .setNumberFormats(rows.map(() => formats)).setValues(rows.map(row => row.map(sheetLiteral_)));
}

function paymentCents_(value) {
  const cents = Math.round((Number(value) + Number.EPSILON) * 100);
  return Number.isSafeInteger(cents) && cents > 0 ? cents : 0;
}

// Derived view. A payment is applied to the earliest purchase on the same card.
function cardActivity_(raw, bills, cardName, throughDate = "9999-12-31") {
  const movements = [];
  raw.forEach((row, index) => {
    const settlement = row[9] === "Settlement" || /bill settlement/i.test(String(row[3]));
    if (settlement && row[10] === cardName) {
      movements.push({ date: row[1], cents: paymentCents_(row[2]), bank: row[4], index, payment: true });
    } else if (!settlement && row[4] === cardName) {
      movements.push({ date: row[1], cents: paymentCents_(row[2]), category: row[3],
        description: row[5], index, payment: false });
    }
  });
  bills.forEach((row, index) => {
    if (row[1] === cardName && (row[6] === "Paid" || row[6] === "Partial")) {
      movements.push({ date: row[2], cents: paymentCents_(row[3]), bank: row[4], index, payment: true });
    }
  });
  const purchases = [];
  const credits = [];
  let firstOpen = 0;
  let firstCredit = 0;
  const ordered = movements.filter(item => item.cents > 0 && item.date && item.date <= throughDate);
  ordered.sort((a, b) => String(a.date).localeCompare(String(b.date)) ||
    Number(a.payment) - Number(b.payment) || a.index - b.index);
  for (const item of ordered) {
    if (item.payment) {
      let left = item.cents;
      while (left && firstOpen < purchases.length) {
        const charge = purchases[firstOpen];
        const applied = Math.min(left, charge.remaining);
        const bank = item.bank || "Bank not recorded";
        charge.banks.set(bank, (charge.banks.get(bank) || 0) + applied);
        charge.remaining -= applied;
        left -= applied;
        if (!charge.remaining) firstOpen++;
      }
      if (left) credits.push({ bank: item.bank || "Bank not recorded", remaining: left });
    } else {
      const charge = { ...item, remaining: item.cents, banks: new Map() };
      while (charge.remaining && firstCredit < credits.length) {
        const credit = credits[firstCredit];
        const applied = Math.min(charge.remaining, credit.remaining);
        charge.banks.set(credit.bank, (charge.banks.get(credit.bank) || 0) + applied);
        charge.remaining -= applied;
        credit.remaining -= applied;
        if (!credit.remaining) firstCredit++;
      }
      purchases.push(charge);
      if (!charge.remaining) firstOpen++;
    }
  }
  return { purchases, remaining: purchases.reduce((total, charge) => total + charge.remaining, 0) };
}

function purchaseDueCycle_(date, card) {
  const [year, month, day] = date.split("-").map(Number);
  const endOfMonth = offset => new Date(Date.UTC(year, month + offset, 0)).getUTCDate();
  const statementDay = Number(card.statement_day) || 1;
  const dueDay = Number(card.due_day) || 1;
  const statementOffset = day > Math.min(statementDay, endOfMonth(0)) ? 1 : 0;
  const closeDay = Math.min(statementDay, endOfMonth(statementOffset));
  const dueOffset = statementOffset + (Math.min(dueDay, endOfMonth(statementOffset)) <= closeDay ? 1 : 0);
  return new Date(Date.UTC(year, month - 1 + dueOffset, 1)).toISOString().slice(0, 7);
}

function getCardSettlementQuote(data) {
  const ss = getTracker_();
  const card = getAppSettings().cards.find(item => item.name === data.card);
  const date = String(data.date || "");
  if (!card || !validPaymentDate_(date)) return { success: false, error: "Select a card and a payment date." };
  const activity = cardActivity_(ledgerRows_(ss.getSheetByName("Raw_Expenses")), billRows_(ss), card.name, date);
  return { success: true, amount: activity.remaining / 100 };
}

function paidCardCycles_(bills) {
  return bills.flatMap(row => {
    const cycles = row[9] ? String(row[9]).split("|").filter(validBillCycle_) : row[6] === "Paid" ? [row[0]] : [];
    return cycles.map(cycle => ({ cycle, card: row[1], paidOn: row[2] }));
  });
}

function getPaidCardCycles() {
  return paidCardCycles_(billRows_(getTracker_()));
}

function logCreditCardBillPayment(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = getTracker_();
    const id = String(data.id || "");
    const name = String(data.card || "").trim();
    const account = String(data.account || "").trim();
    const date = String(data.date || "");
    const amount = paymentCents_(data.amount);
    const zone = ss.getSpreadsheetTimeZone();
    const now = new Date();
    if (!validPaymentId_(id) || !validPaymentDate_(date) || date > Utilities.formatDate(now, zone, "yyyy-MM-dd") || !amount) {
      return { success: false, error: "Enter a positive payment amount and valid payment date." };
    }
    const existing = billRows_(ss);
    const replay = existing.find(row => row[8] === id);
    if (replay) {
      if (replay[1] !== name || replay[2] !== date || paymentCents_(replay[3]) !== amount || replay[4] !== account) {
        return { success: false, error: "This request ID already belongs to another payment." };
      }
      return { success: true, paidOn: replay[2], status: replay[6] };
    }
    const settings = getAppSettings();
    const card = settings.cards.find(item => item.name === name);
    if (!card || !settings.accounts.some(item => item.name === account && item.type === "Bank Account")) {
      return { success: false, error: "Choose a configured card and the bank account used to pay it." };
    }
    const raw = ledgerRows_(ss.getSheetByName("Raw_Expenses"));
    const activity = cardActivity_(raw, existing, name, date);
    if (data.confirmedFull === true && amount !== activity.remaining) {
      return { success: false, refreshQuote: true, error: "The remaining balance changed. Review the updated amount and try again." };
    }
    if (amount > activity.remaining) {
      return { success: false, refreshQuote: true, error: "The payment is greater than the tracked balance on this date." };
    }
    const open = activity.purchases.filter(charge => charge.remaining);
    const cycles = new Set(open.map(charge => purchaseDueCycle_(charge.date, card)));
    const cycle = cycles.values().next().value;
    const status = amount === activity.remaining ? "Paid" : "Partial";
    const row = [cycle, name, date, amount / 100, account, String(data.description || "").trim(),
      status, Utilities.formatDate(now, zone, "yyyy-MM-dd HH:mm:ss"), id, ""];
    // Derive coverage from the post-payment ledger, including other payments already recorded.
    const stillOpen = new Set(cardActivity_(raw, [...existing, row], name, date).purchases
      .filter(charge => charge.remaining).map(charge => purchaseDueCycle_(charge.date, card)));
    const covered = [...cycles].filter(value => !stillOpen.has(value));
    row[9] = "|" + covered.join("|") + "|";
    appendBillRows_(ss, [row], settings.currencyFormat);
    SpreadsheetApp.flush();
    queueTrackerSync_(true);
    return { success: true, paidOn: date, status };
  } catch (error) {
    return { success: false, error: String(error) };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function dueReminderTitle_(card, cycle) {
  return "[Expenso Remind] Due date: " + card + " (" + cycle + ")";
}

/**
 * ==============================================================================
 * GOOGLE DRIVE IMMUTABLE JSONL VAULT ENGINE
 * ==============================================================================
 * Automatically mirrors every transaction as an immutable JSON line in Drive:
 * Path: Google Drive -> Expenso Vault -> expenso_master_transactions.jsonl
 * This completely decouples raw transaction data from spreadsheet formatting.
 */
const VAULT_OWNER_PREFIX = "Expenso spreadsheet ID: ";

function bindVaultFolder_(folder, sheetId) {
  const description = folder.getDescription() || "";
  const owner = description.split("\n").find(line => line.startsWith(VAULT_OWNER_PREFIX));
  if (owner && owner !== VAULT_OWNER_PREFIX + sheetId) {
    throw new Error("The selected Drive vault already belongs to a different tracker.");
  }
  if (!owner) folder.setDescription([description, VAULT_OWNER_PREFIX + sheetId].filter(Boolean).join("\n"));
}

function getOrCreateVaultFolder_() {
  const properties = PropertiesService.getScriptProperties();
  const sheetId = getTracker_().getId();
  const boundSheet = properties.getProperty("EXPENSO_VAULT_SHEET_ID");
  if (boundSheet && boundSheet !== sheetId) {
    throw new Error("The Drive vault is bound to another spreadsheet. Reset copied bindings before setup.");
  }
  const id = properties.getProperty("EXPENSO_VAULT_FOLDER_ID");
  let folder;
  if (id) {
    folder = DriveApp.getFolderById(id);
  } else {
    if (properties.getProperty("EXPENSO_LEDGER_FILE_ID")) {
      throw new Error("Set EXPENSO_VAULT_FOLDER_ID to the folder containing the configured ledger.");
    }
    const candidates = [];
    const named = DriveApp.getFoldersByName(EXPENSO_CONFIG.driveVault.folderName);
    while (named.hasNext()) {
      const candidate = named.next();
      if ((candidate.getDescription() || "").split("\n").includes(VAULT_OWNER_PREFIX + sheetId)) {
        candidates.push(candidate);
      }
    }
    const legacy = DriveApp.getFoldersByName("Expenso_Vault_" + sheetId);
    while (legacy.hasNext()) candidates.push(legacy.next());
    if (candidates.length > 1) {
      throw new Error("Multiple vault folders exist for this tracker. Set EXPENSO_VAULT_FOLDER_ID explicitly.");
    }
    folder = candidates[0] || DriveApp.createFolder(EXPENSO_CONFIG.driveVault.folderName);
  }
  bindVaultFolder_(folder, sheetId);
  if (folder.getName() !== EXPENSO_CONFIG.driveVault.folderName) {
    folder.setName(EXPENSO_CONFIG.driveVault.folderName);
  }
  if (!id) properties.setProperty("EXPENSO_VAULT_FOLDER_ID", folder.getId());
  if (!boundSheet) properties.setProperty("EXPENSO_VAULT_SHEET_ID", sheetId);
  return folder;
}

function getLedgerFile_(folder) {
  const properties = PropertiesService.getScriptProperties();
  const id = properties.getProperty("EXPENSO_LEDGER_FILE_ID");
  if (id) {
    const file = DriveApp.getFileById(id);
    const parents = file.getParents();
    while (parents.hasNext()) {
      if (parents.next().getId() !== folder.getId()) continue;
      if (file.getName() !== EXPENSO_CONFIG.driveVault.fileName) {
        if (folder.getFilesByName(EXPENSO_CONFIG.driveVault.fileName).hasNext()) {
          throw new Error("A different file already has the ledger name in this vault. Check the configured ledger ID.");
        }
        file.setName(EXPENSO_CONFIG.driveVault.fileName);
      }
      return file;
    }
    throw new Error("The configured ledger file is outside this tracker’s vault folder. Check both Drive IDs.");
  }
  const matches = folder.getFilesByName(EXPENSO_CONFIG.driveVault.fileName);
  if (!matches.hasNext()) return null;
  const file = matches.next();
  if (matches.hasNext()) throw new Error("Multiple ledger files exist in this vault. Set EXPENSO_LEDGER_FILE_ID explicitly.");
  properties.setProperty("EXPENSO_LEDGER_FILE_ID", file.getId());
  return file;
}

function createLedgerFile_(folder, content) {
  const file = folder.createFile(EXPENSO_CONFIG.driveVault.fileName, content, MimeType.PLAIN_TEXT);
  PropertiesService.getScriptProperties().setProperty("EXPENSO_LEDGER_FILE_ID", file.getId());
}

function archiveLegacyVaultFiles_(folder, sheetId) {
  const files = folder.getFiles();
  const outdated = [];
  while (files.hasNext()) {
    const file = files.next();
    const name = file.getName();
    if (name === "expenso_cards_config.json" || /^expenso_snapshot_\d{4}-\d{2}-\d{2}\.jsonl$/.test(name)) {
      outdated.push(file);
    }
  }
  if (!outdated.length) return;
  const parents = folder.getParents();
  const parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const name = "Expenso Vault Archive - " + sheetId;
  const matches = parent.getFoldersByName(name);
  const archive = matches.hasNext() ? matches.next() : parent.createFolder(name);
  if (matches.hasNext()) throw new Error("Multiple archive folders exist for this tracker.");
  bindVaultFolder_(archive, sheetId);
  outdated.forEach(file => file.moveTo(archive));
}

/**
 * Daily Incremental Sync Engine:
 * Reads all transactions in Raw_Expenses, checks against the tracker’s assigned Drive ledger,
 * and appends ONLY transactions that are not already present in the Drive JSONL file.
 * Runs automatically every day at 11:00 PM via time-driven trigger, or manually anytime.
 */
const CARD_TRANSACTIONS_SHEET = "Credit Card Transactions";
const CARD_TRANSACTIONS_HEADERS = ["Purchase Date", "Credit Card", "Category", "Description", "Purchase Amount",
  "Paid Amount", "Remaining", "Paid Via Bank"];

function cardTransactionsSheet_(ss) {
  let sheet = ss.getSheetByName(CARD_TRANSACTIONS_SHEET);
  const legacy = sheet ? null : ss.getSheetByName("Card_Transactions");
  sheet = sheet || legacy;
  if (sheet?.getLastRow()) {
    const first = sheet.getRange(1, 1, 1, CARD_TRANSACTIONS_HEADERS.length).getValues()[0];
    if (CARD_TRANSACTIONS_HEADERS.some((title, index) => first[index] !== title)) {
      throw new Error("The credit card transactions tab has another layout. Rename that tab to preserve it before refreshing.");
    }
  }
  if (legacy) {
    legacy.setName(CARD_TRANSACTIONS_SHEET);
  } else if (!sheet) {
    sheet = ss.insertSheet(CARD_TRANSACTIONS_SHEET);
    sheet.setFrozenRows(1);
    sheet.setFrozenColumns(2);
    [120, 235, 210, 260, 140, 120, 120, 380].forEach((width, i) => sheet.setColumnWidth(i + 1, width));
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, CARD_TRANSACTIONS_HEADERS.length).setValues([CARD_TRANSACTIONS_HEADERS])
      .setFontWeight("bold").setFontColor("#ffffff").setBackground("#342447").setHorizontalAlignment("center");
  }
  return sheet;
}

function refreshCardTransactions_(ss, raw, bills, currencyFormat) {
  const sheet = cardTransactionsSheet_(ss);
  const width = CARD_TRANSACTIONS_HEADERS.length;
  const rows = trackerCards_(ss).flatMap(card => cardActivity_(raw, bills, card.name).purchases.map(charge =>
    [charge.date, card.name, charge.category || "", charge.description || "", charge.cents / 100,
      (charge.cents - charge.remaining) / 100, charge.remaining / 100,
      [...charge.banks].map(([bank, cents]) => bank + " (" + (cents / 100).toFixed(2) + ")").join(" · ")]
  ));
  rows.sort((a, b) => b[0].localeCompare(a[0]) || a[1].localeCompare(b[1]));
  const last = sheet.getLastRow();
  if (rows.length + 1 > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), rows.length + 1 - sheet.getMaxRows());
  }
  if (rows.length) {
    const formats = ["@", "@", "@", "@", currencyFormat, currencyFormat, currencyFormat, "@"];
    styleTrackerRows_(sheet, 2, 1, rows.length,
      ["center", "left", "left", "left", "right", "right", "right", "left"], 40, { wrap: true })
      .setNumberFormats(rows.map(() => formats)).setValues(rows.map(row => row.map(sheetLiteral_)));
  }
  if (last > rows.length + 1) sheet.getRange(rows.length + 2, 1, last - rows.length - 1, width).clearContent();
}

function syncRecentChanges_() {
  return refreshTrackerChanges_(false);
}

function refreshTrackerChanges_(force) {
  const properties = PropertiesService.getScriptProperties();
  if (!force && !properties.getProperty("EXPENSO_SYNC_PENDING") && !properties.getProperty("EXPENSO_REMINDERS_PENDING")) {
    return { success: true, skipped: true };
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const refreshReport = force || properties.getProperty("EXPENSO_SYNC_PENDING");
    const clearReminders = force || properties.getProperty("EXPENSO_REMINDERS_PENDING");
    if (!refreshReport && !clearReminders) return { success: true, skipped: true };

    const ss = getTracker_();
    const raw = ledgerRows_(ss.getSheetByName("Raw_Expenses"));
    const bills = billRows_(ss);
    const settings = getAppSettings();
    const errors = [];
    let removed = 0;
    if (clearReminders) {
      try {
        removed = removePaidDueReminders_(ss, settings.cards, raw, bills);
        properties.deleteProperty("EXPENSO_REMINDERS_PENDING");
      } catch (error) {
        errors.push("Paid reminder cleanup: " + error);
      }
    }
    if (refreshReport) {
      try {
        refreshCardTransactions_(ss, raw, bills, settings.currencyFormat);
        SpreadsheetApp.flush();
        properties.deleteProperty("EXPENSO_SYNC_PENDING");
      } catch (error) {
        errors.push("Card transaction report: " + error);
      }
    }
    if (errors.length) Logger.log(errors.join(" | "));
    return { success: errors.length === 0, removed, errors };
  } catch (error) {
    Logger.log("Tracker refresh remains pending: " + error);
    return { success: false, errors: [String(error)] };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function syncTrackerNow_() {
  const refresh = refreshTrackerChanges_(true);
  const backup = syncDailyTransactionsToDriveVault_();
  return { success: refresh.success && backup.success, refresh, backup };
}

function syncDailyTransactionsToDriveVault_() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = getTracker_();
    const raw = ledgerRows_(ss.getSheetByName("Raw_Expenses"));
    const bills = billRows_(ss);
    const keys = [...ledgerKeys_(), "Billing Cycle", "Payment Status", "Covered Due Cycles"];
    const folder = getOrCreateVaultFolder_();
    const file = getLedgerFile_(folder);
    const content = file ? file.getBlob().getDataAsString("UTF-8") : "";
    const existing = content.split("\n").filter(line => line.trim()).map(line => {
      const record = JSON.parse(line);
      return keys.map(key => record[key] ?? "");
    });
    const payments = bills.filter(row => row[6] === "Paid" || row[6] === "Partial").map(billRecord_);
    const pending = [...raw, ...payments.map(record => keys.map(key => record[key] ?? ""))];
    const missing = missingLedgerRows_(existing, pending);
    if (!file || missing.length) {
      const lines = missing.map(row => JSON.stringify(Object.fromEntries(keys.map((key, i) => [key, row[i]])))).join("\n");
      const prefix = content && !content.endsWith("\n") ? content + "\n" : content;
      const merged = prefix + (lines ? lines + "\n" : "");
      if (file) file.setContent(merged);
      else createLedgerFile_(folder, merged);
    }
    archiveLegacyVaultFiles_(folder, ss.getId());
    const result = { success: true, appended: missing.length, total: existing.length + missing.length };
    Logger.log(JSON.stringify(result));
    return result;
  } catch (err) {
    Logger.log(String(err));
    return { success: false, error: String(err) };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * Backwards-compatible alias for manual full backup
 */
function backupAllDataToDriveVault_() {
  return syncDailyTransactionsToDriveVault_();
}

/**
 * Sets an automated time-driven trigger to run syncDailyTransactionsToDriveVault_()
 * every day at 11:00 PM (23:00)
 */
function setupDailyVaultSyncTrigger_() {
  let ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {}

  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'syncDailyTransactionsToDriveVault_') {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }

    ScriptApp.newTrigger('syncDailyTransactionsToDriveVault_')
      .timeBased()
      .everyDays(1)
      .atHour(23)
      .create();

    // Immediately run a sync so user doesn't have an empty vault right now
    const syncRes = syncDailyTransactionsToDriveVault_();

    const logMsg = `Daily Drive Vault trigger scheduled for 11:00 PM every night. Initial sync: ${syncRes.appended} transaction(s) appended. Total in vault: ${syncRes.total}.`;
    Logger.log(logMsg);

    if (ui) {
      ui.alert(
        '✅ Daily Vault Sync Configured',
        `Automated trigger set to sync transactions to Google Drive Vault every night at 11:00 PM.\n\nInitial sync: ${syncRes.appended} new transaction(s) saved to this tracker’s Drive vault. Total in vault: ${syncRes.total}.`,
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
function setupAllAutomatedTriggers_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) throw new Error("Run setup from the tracker spreadsheet.");
  const properties = PropertiesService.getScriptProperties();
  const previous = properties.getProperty("EXPENSO_SHEET_ID");
  if (previous && previous !== active.getId()) {
    throw new Error("Reset copied spreadsheet and vault bindings before running setup on this copy.");
  }
  const vault = getOrCreateVaultFolder_();
  getLedgerFile_(vault);
  properties.setProperty("EXPENSO_SHEET_ID", active.getId());
  const register = billRegister_(active);
  ensureColumns_(register, BILL_PAYMENT_HEADERS.length);
  register.getRange(1, 1, 1, BILL_PAYMENT_HEADERS.length).setValues([BILL_PAYMENT_HEADERS]);
  register.hideColumns(8, 3);
  const rawSheet = active.getSheetByName("Raw_Expenses");
  ensureColumns_(rawSheet, ledgerKeys_().length);
  rawSheet.hideColumns(7, 5);
  const cardsSheet = active.getSheetByName("Credit_Cards");
  trackerCards_(active).forEach((card, index) => {
    const row = index + 6;
    cardsSheet.getRange(row, 3).setFormula(cardBalanceFormula_(row));
    cardsSheet.getRange(row, 6).setFormula(cardCibilStatusFormula_(row));
    if (card.statement_day && card.due_day) setCardReminderCells_(cardsSheet, row);
  });
  const dashboard = active.getSheetByName("Dashboard");
  if (dashboard) {
    const label = dashboard.getRange("M:M").createTextFinder("Credit Card Bills Settled via Bank").findNext();
    if (label) {
      dashboard.getRange(label.getRow(), 16).setFormula(
        '=SUMIFS(Raw_Expenses!C:C,Raw_Expenses!D:D,"*Bill Settlement*",Raw_Expenses!H:H,TEXT(TODAY(),"yyyy-mm"))' +
        '+SUMIFS(Card_Bill_Payments!D:D,Card_Bill_Payments!C:C,TEXT(TODAY(),"yyyy-mm")&"-*",Card_Bill_Payments!G:G,"<>")'
      );
    }
  }
  queueTrackerSync_(true);
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}

  const triggers = ScriptApp.getProjectTriggers();
  const hasDailySync = triggers.some(t => t.getHandlerFunction() === 'syncDailyTransactionsToDriveVault_');
  const hasMonthlyTrigger = triggers.some(t => t.getHandlerFunction() === 'scheduleCreditCardReminders_');

  const summary = ["Drive vault: " + vault.getName()];
  try {
    cardTransactionsSheet_(active);
  } catch (error) {
    summary.push("Credit Card Transactions setup: " + error);
  }
  if (!triggers.some(trigger => trigger.getHandlerFunction() === "syncRecentChanges_")) {
    ScriptApp.newTrigger("syncRecentChanges_").timeBased().everyMinutes(15).create();
  }
  summary.push("Every 15 minutes: refresh card transactions and clear paid due-date reminders.");

  // 1. Daily Drive Vault Sync (11:00 PM)
  if (hasDailySync) {
    summary.push('• Daily Drive Sync (11:00 PM): ⏭️ Already active (skipped)');
  } else {
    ScriptApp.newTrigger('syncDailyTransactionsToDriveVault_')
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
    ScriptApp.newTrigger('scheduleCreditCardReminders_')
      .timeBased()
      .onMonthDay(1)
      .atHour(8)
      .create();
    summary.push('• Monthly Reminder Trigger (1st @ 8 AM): ✅ Created');
  }

  try {
    const result = scheduleCreditCardReminders_();
    summary.push("Calendar: " + result.scheduled + " added, " + result.updated +
      " updated, " + result.cleaned + " removed.");
  } catch (error) {
    summary.push("Calendar refresh failed: " + String(error));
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

function rebuildSheetFromVault_() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert("Restore missing transactions", "Validate the Drive ledger and add missing rows?", ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const lock = LockService.getScriptLock();
  let message;
  try {
    lock.waitLock(20000);
    const file = getLedgerFile_(getOrCreateVaultFolder_());
    if (!file) throw new Error("Drive ledger is missing.");
    const records = file.getBlob().getDataAsString("UTF-8").split("\n").filter(line => line.trim()).map(JSON.parse);
    const keys = ledgerKeys_();
    const bills = [];
    const rows = [];
    records.forEach((record, index) => {
      const row = keys.map(key => record[key] ?? "");
      if (!validPaymentDate_(String(row[1])) || !Number.isFinite(Number(row[2])) ||
          Number(row[2]) <= 0 || !row[3] || !row[4]) throw new Error("Invalid ledger record " + (index + 1));
      row[2] = Number(row[2]);
      row[7] = row[1].slice(0, 7);
      if (row[9] === BILL_PAYMENT_TYPE) {
        if (!validBillCycle_(record["Billing Cycle"]) || !validPaymentId_(row[8]) || !row[10]) {
          throw new Error("Invalid card bill record " + (index + 1));
        }
        const status = record["Payment Status"] || "Paid";
        if (!["Paid", "Partial"].includes(status)) throw new Error("Invalid card payment status " + (index + 1));
        bills.push([record["Billing Cycle"], row[10], row[1], row[2], row[4], row[5],
          status, row[0], row[8], record["Covered Due Cycles"] || ""]);
      } else rows.push(row);
    });
    const ss = getTracker_();
    const existingBills = billRows_(ss);
    const cycles = new Set(existingBills.filter(row => row[6] === "Paid" && !row[9]).map(row => JSON.stringify(row.slice(0, 2))));
    const ids = new Set(existingBills.map(row => row[8]).filter(Boolean));
    const missingBills = bills.filter(row => {
      const key = JSON.stringify(row.slice(0, 2));
      if (ids.has(row[8]) || (!row[9] && cycles.has(key))) return false;
      if (!row[9]) cycles.add(key);
      ids.add(row[8]);
      return true;
    });
    const sheet = ss.getSheetByName("Raw_Expenses") || ss.insertSheet("Raw_Expenses");
    const live = ledgerRows_(sheet);
    const missing = missingLedgerRows_(live, rows);
    if (missing.length) {
      ensureColumns_(sheet, keys.length);
      sheet.getRange(1, 1, 1, keys.length).setValues([keys]);
      const start = sheet.getLastRow() + 1;
      if (start + missing.length - 1 > sheet.getMaxRows()) {
        sheet.insertRowsAfter(sheet.getMaxRows(), start + missing.length - 1 - sheet.getMaxRows());
      }
      const currencyFormat = expenseSettings_(ss).currencyFormat;
      const formats = keys.map((_, index) => index === 2 ? currencyFormat : "@");
      styleTrackerRows_(sheet, start, 1, missing.length, EXPENSE_ROW_ALIGNMENTS, 27)
        .setNumberFormats(missing.map(() => formats)).setValues(missing.map(row => row.map(sheetLiteral_)));
      SpreadsheetApp.flush();
    }
    const settings = getAppSettings();
    appendBillRows_(ss, missingBills, settings.currencyFormat);
    if (missing.length || missingBills.length) queueTrackerSync_(missingBills.length > 0);
    SpreadsheetApp.flush();
    message = "Added " + missing.length + " missing transactions and " + missingBills.length + " paid bills. Existing rows retained.";
  } catch (err) {
    message = "Restore failed: " + String(err);
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
  ui.alert(message);
}

function ledgerKeys_() {
  return ["Submission Time Stamp", "Date", "Amount (₹)", "Category", "Payment Mode / Bank",
    "Description", "Tags", "Month_Year", "Transaction ID", "Transaction Type", "Destination Card"];
}

function ledgerRows_(sheet) {
  const count = sheet.getLastRow() - 1;
  if (count < 1) return [];
  const zone = getTracker_().getSpreadsheetTimeZone();
  return sheet.getRange(2, 1, count, Math.min(sheet.getMaxColumns(), ledgerKeys_().length)).getValues().filter(row => row.some(value => value !== "")).map(row => {
    if (row[0] instanceof Date) row[0] = Utilities.formatDate(row[0], zone, "yyyy-MM-dd HH:mm:ss");
    if (row[1] instanceof Date) row[1] = Utilities.formatDate(row[1], zone, "yyyy-MM-dd");
    if (row[7] instanceof Date) row[7] = Utilities.formatDate(row[7], zone, "yyyy-MM");
    return row;
  });
}

function missingLedgerRows_(existing, incoming) {
  const ids = new Set(existing.map(row => row[8]).filter(Boolean));
  const counts = new Map();
  const key = row => JSON.stringify(row.slice(0, 7).map((value, index) =>
    index === 2 ? Number(value) : String(value || "").trim()));
  for (const row of existing) {
    const signature = key(row);
    counts.set(signature, (counts.get(signature) || 0) + 1);
  }
  return incoming.filter(row => {
    if (row[8]) {
      if (ids.has(row[8])) return false;
      ids.add(row[8]);
      return true;
    }
    const signature = key(row);
    const count = counts.get(signature) || 0;
    counts.set(signature, count - 1);
    return count <= 0;
  });
}

/**
 * Aligns Month_Year in Column H of Raw_Expenses to "YYYY-MM" (e.g. "2026-11")
 * based on the Expense Date in Column B. This ensures all SUMIFS formulas across
 * Dashboard and Monthly_Matrix compute with 100% precision.
 */
function fixMonthYearAlignment_() {
  const ss = getTracker_();
  const rawSheet = ss.getSheetByName('Raw_Expenses');
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}

  if (!rawSheet || rawSheet.getLastRow() < 2) {
    Logger.log('fixMonthYearAlignment_: No rows to align.');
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
const REMINDER_OWNER_TAG = "expensoSpreadsheetId";

function scheduleCreditCardReminders_() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    return reconcileCreditCardReminders_(getTracker_().getId(), getAppSettings());
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function paidDueReminderTitles_(ss, cards, raw, bills, now) {
  const paid = new Set(paidCardCycles_(bills).map(item => dueReminderTitle_(item.card, item.cycle)));
  if (paid.size) {
    const date = Utilities.formatDate(now, ss.getSpreadsheetTimeZone(), "yyyy-MM-dd");
    for (const card of cards) {
      for (const charge of cardActivity_(raw, bills, card.name, date).purchases) {
        if (charge.remaining) paid.delete(dueReminderTitle_(card.name, purchaseDueCycle_(charge.date, card)));
      }
    }
  }
  return paid;
}

function removePaidDueReminders_(ss, cards, raw, bills) {
  const now = new Date();
  const paid = paidDueReminderTitles_(ss, cards, raw, bills, now);
  if (!paid.size) return 0;
  const end = new Date(now.getFullYear(), now.getMonth() + 3, 1);
  const calendar = CalendarApp.getDefaultCalendar();
  let removed = 0;
  for (const event of calendar.getEvents(now, end)) {
    if (event.getStartTime() > now && paid.has(event.getTitle()) &&
        event.getTag(REMINDER_OWNER_TAG) === ss.getId()) {
      event.deleteEvent();
      removed++;
    }
  }
  return removed;
}

// Monthly setup can create events. Card edits only reconcile the events already scheduled.
function reconcileCreditCardReminders_(sheetId, settings, createMissing = true) {
  const calendar = CalendarApp.getDefaultCalendar();
  const properties = PropertiesService.getScriptProperties();
  const adoptLegacy = createMissing && properties.getProperty("EXPENSO_ADOPT_LEGACY_REMINDERS") === "true";
  const now = new Date();
  const ss = getTracker_();
  const bills = billRows_(ss);
  const raw = bills.length ? ledgerRows_(ss.getSheetByName("Raw_Expenses")) : [];
  const paid = paidDueReminderTitles_(ss, settings.cards, raw, bills, now);
  const end = new Date(now.getFullYear(), now.getMonth() + 3, 1);
  const desired = new Map();

  for (const card of settings.cards) {
    const events = [["Due date", card.due_day]];
    if (card.preferred_strategy !== "single_payment") events.push(["Statement date", card.statement_day]);
    for (let offset = 0; offset < 3; offset++) {
      const cycleDate = new Date(now.getFullYear(), now.getMonth() + offset, 1, 9);
      const cycle = Utilities.formatDate(cycleDate, Session.getScriptTimeZone(), "yyyy-MM");
      const daysInMonth = new Date(cycleDate.getFullYear(), cycleDate.getMonth() + 1, 0).getDate();
      for (const [kind, day] of events) {
        if (!Number.isInteger(day) || day < 1 || day > 31) continue;
        const due = kind === "Due date";
        const date = new Date(cycleDate);
        date.setDate(Math.min(day, daysInMonth) - 3);
        if (date <= now || date >= end) continue;
        const title = due ? dueReminderTitle_(card.name, cycle) :
          "[Expenso Remind] Statement date: " + card.name + " (" + cycle + ")";
        if (!due || !paid.has(title)) desired.set(title, date);
      }
    }
  }

  const obsolete = [];
  let updated = 0;
  let scheduled = 0;
  for (const event of calendar.getEvents(now, end)) {
    if (event.getStartTime() <= now) continue;
    const owner = event.getTag(REMINDER_OWNER_TAG);
    const title = event.getTitle();
    const legacy = !owner && adoptLegacy &&
      /^\[Expenso Remind\] (?:Due date|Statement date): .+ \(\d{4}-\d{2}\)$/.test(title);
    if (owner !== sheetId && !legacy) continue;
    const date = desired.get(title);
    if (!date) {
      obsolete.push(event);
      continue;
    }
    if (legacy) event.setTag(REMINDER_OWNER_TAG, sheetId);
    const finish = new Date(date.getTime() + 30 * 60000);
    if (event.getStartTime().getTime() !== date.getTime() || event.getEndTime().getTime() !== finish.getTime()) {
      event.setTime(date, finish);
      updated++;
    }
    desired.delete(title);
  }
  if (createMissing) {
    for (const [title, date] of desired) {
      calendar.createEvent(title, date, new Date(date.getTime() + 30 * 60000))
        .setTag(REMINDER_OWNER_TAG, sheetId).addPopupReminder(1440);
      scheduled++;
    }
  }
  for (const event of obsolete) event.deleteEvent();
  if (adoptLegacy) properties.deleteProperty("EXPENSO_ADOPT_LEGACY_REMINDERS");
  return { cleaned: obsolete.length, updated, scheduled };
}

function setupMonthlyCalendarTrigger_() {
  let ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {
    // Running from Apps Script editor directly without attached spreadsheet UI
  }

  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === "scheduleCreditCardReminders_") {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }

    ScriptApp.newTrigger("scheduleCreditCardReminders_")
      .timeBased()
      .onMonthDay(1)
      .atHour(8)
      .create();

    const result = scheduleCreditCardReminders_();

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
function cardStrategyPicker_(id) {
  const choices = Object.entries(PAYMENT_STRATEGIES).map(([value, label]) => `
    <button type="button" class="card-strategy-option" data-strategy="${value}"
      aria-pressed="${value === 'two_part'}" onclick="chooseCardStrategy('${id}', this.dataset.strategy)">
      <span>${label}</span><span aria-hidden="true" class="card-strategy-check">✓</span>
    </button>`).join("");
  return `
    <span id="${id}Label" class="block text-[10px] font-extrabold uppercase tracking-wider text-slate-400">Payment strategy</span>
    <details class="card-strategy-picker">
      <summary class="card-strategy-select" aria-labelledby="${id}Label ${id}Selection">
        <span id="${id}Selection">${PAYMENT_STRATEGIES.two_part}</span>
      </summary>
      <input type="hidden" id="${id}" value="two_part">
      <div class="card-strategy-options" role="group" aria-labelledby="${id}Label">${choices}</div>
    </details>`.trim();
}

function getFintechAppHtml_(iconUrl = "") {
  const icon = iconUrl.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
  return `
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
  <title>Expenso — The Expense Tracker</title>
  ${icon ? `<link rel="icon" type="image/png" href="${icon}">
  <link rel="apple-touch-icon" href="${icon}">` : '<link rel="icon" href="data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2064%2064%22%3E%3Crect%20width%3D%2264%22%20height%3D%2264%22%20rx%3D%2216%22%20fill%3D%22%23372653%22%2F%3E%3Crect%20x%3D%2213%22%20y%3D%2219%22%20width%3D%2238%22%20height%3D%2226%22%20rx%3D%225%22%20fill%3D%22%23bba5ff%22%2F%3E%3Cpath%20d%3D%22M13%2027h38M21%2037h10%22%20stroke%3D%22%23372653%22%20stroke-width%3D%224%22%2F%3E%3C%2Fsvg%3E">'}
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet">
  <style>
    * { font-family: 'DM Sans', -apple-system, sans-serif; -webkit-tap-highlight-color: transparent; }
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
    body { background: radial-gradient(ellipse at top, #352654 0%, #1c142d 55%, #13101c 100%) !important; }
    .glass-card { background: #251b36 !important; border: 1px solid #45365e !important; }
    button:focus-visible, input:focus-visible, textarea:focus-visible { outline: 2px solid #b9a3ff; outline-offset: 3px; }
    .hidden, [hidden] { display: none !important; }
    .card-strategy-picker { position: relative; }
    .card-strategy-picker[open] { z-index: 2; }
    .card-strategy-select {
      display: flex;
      align-items: center;
      list-style: none;
      width: 100%;
      min-height: 44px;
      padding: 8px 36px 8px 12px;
      border: 1px solid #604e7a;
      border-radius: 12px;
      background: #1b1428 url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='16' height='16' viewBox='0 0 16 16'%3E%3Cpath d='m4 6 4 4 4-4' fill='none' stroke='%23b9a3ff' stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E") right 12px center / 16px 16px no-repeat;
      color: #f3edff;
      font-size: 13px;
      font-weight: 600;
      cursor: pointer;
    }
    .card-strategy-select::-webkit-details-marker { display: none; }
    .card-strategy-select:hover, .card-strategy-picker[open] .card-strategy-select { border-color: #a287d5; }
    .card-strategy-select:focus-visible { outline: 2px solid #b9a3ff; outline-offset: 2px; }
    .card-strategy-options {
      position: absolute;
      top: calc(100% + 5px);
      inset-inline: 0;
      display: grid;
      gap: 4px;
      padding: 5px;
      border: 1px solid #604e7a;
      border-radius: 12px;
      background: #211830;
      box-shadow: 0 12px 26px #100b1dc0;
    }
    .card-strategy-picker:not([open]) .card-strategy-options { display: none; }
    .card-strategy-option {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      min-height: 44px;
      padding: 6px 10px;
      border: 1px solid transparent;
      border-radius: 8px;
      color: #f3edff;
      font-size: 13px;
      font-weight: 600;
      text-align: left;
    }
    .card-strategy-option:hover { background: #38294e; }
    .card-strategy-option[aria-pressed="true"] { background: #16483b; border-color: #4dba93; color: #f0fdf8; }
    .card-strategy-check { color: #9ce8c6; visibility: hidden; }
    .card-strategy-option[aria-pressed="true"] .card-strategy-check { visibility: visible; }
    .entry-mode-switch {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 4px;
      padding: 4px;
      border: 1px solid #45365e;
      border-radius: 14px;
      background: #1b1428;
    }
    .entry-mode-button {
      display: flex;
      min-height: 46px;
      align-items: center;
      justify-content: center;
      gap: 8px;
      padding: 6px 8px;
      border: 1px solid transparent;
      border-radius: 10px;
      color: #d1c4e6;
      font-size: 12px;
      font-weight: 700;
      line-height: 1.3;
      text-wrap: balance;
    }
    .entry-mode-button[aria-pressed="false"]:hover { background: #30243f; }
    .entry-mode-button[aria-pressed="true"] {
      color: #f0fdf8;
      background: #16483b;
      border-color: #4dba93;
    }
    .entry-mode-indicator {
      width: 9px;
      height: 9px;
      flex: 0 0 9px;
      border: 1px solid currentColor;
      border-radius: 50%;
    }
    .entry-mode-button[aria-pressed="true"] .entry-mode-indicator {
      background: #9ce8c6;
      border-color: #9ce8c6;
    }
    #categoryGroup button { min-height: 48px; text-wrap: balance; }
    #categoryGroup button:last-child:nth-child(odd) { grid-column: 1 / -1; }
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
  <div id="successModal" role="dialog" aria-modal="true" aria-labelledby="receiptHeading" onkeydown="if(event.key === 'Escape') closeSuccessModal()" onclick="if(event.target === this) closeSuccessModal()" class="hidden fixed inset-0 z-[60] flex items-center justify-center p-4 bg-slate-950/80 backdrop-blur-xl transition-all duration-300 opacity-0 pointer-events-none">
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
        <span id="receiptBadgeLabel">Expense recorded</span>
      </div>
      <h3 id="receiptHeading" class="text-sm font-bold text-slate-300">Expense saved</h3>

      <!-- Hero Recorded Amount Card -->
      <div id="receiptExpenseAmount" class="my-4 py-3 px-4 rounded-2xl bg-gradient-to-b from-slate-900 to-[#10192e] border border-slate-800/90 shadow-inner flex items-center justify-between">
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
      <div id="receiptExpenseDetails" class="rounded-2xl bg-slate-900/70 border border-slate-800/80 p-3.5 space-y-2.5 text-left mb-5">
        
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
            <span id="modalCategoryLabel">Category</span>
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

      <div id="receiptAccountDetails" class="hidden my-4 rounded-2xl bg-slate-900/70 border border-slate-800/80 p-4 space-y-2 text-left">
        <p id="receiptAccountName" class="text-base font-bold text-white break-words"></p>
        <p id="receiptAccountSummary" class="text-xs text-slate-300 leading-relaxed"></p>
      </div>

      <button id="receiptAction" type="button" onclick="closeSuccessModal()" class="w-full py-3.5 rounded-2xl bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 font-extrabold text-sm text-white tracking-wide shadow-lg shadow-emerald-600/30 active:scale-[0.98] transition-all flex items-center justify-center gap-2">
        <svg id="receiptActionIcon" class="w-4 h-4 shrink-0" fill="none" stroke="currentColor" stroke-width="2.5" viewBox="0 0 24 24">
          <path stroke-linecap="round" stroke-linejoin="round" d="M12 4.5v15m7.5-7.5h-15"></path>
        </svg>
        <span id="receiptActionLabel">Log another expense</span>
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
        ${cardStrategyPicker_("newCardStrategy")}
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
          <h3 class="text-sm font-extrabold text-white">Edit credit details</h3>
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
        ${cardStrategyPicker_("editCardStrategy")}
        <div class="p-2.5 rounded-xl bg-blue-500/10 border border-blue-500/20 text-[10px] text-slate-300 space-y-1">
          <p>🎯 <span class="font-bold text-white">Optimal CUR (&lt;15%):</span> Reference utilization threshold.</p>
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
    <div class="entry-mode-switch" role="group" aria-label="What to record">
      <button type="button" id="expenseModeBtn" class="entry-mode-button" aria-pressed="true" onclick="setPaymentMode('bank')">
        <span class="entry-mode-indicator" aria-hidden="true"></span><span>Log expense</span>
      </button>
      <button type="button" id="modeCCSettleBtn" class="entry-mode-button" aria-pressed="false" onclick="setPaymentMode('cc_settle')">
        <span class="entry-mode-indicator" aria-hidden="true"></span><span>Record paid card bill</span>
      </button>
    </div>
    <div id="amountCard" class="glass-card rounded-2xl p-4 text-center shadow-xl transition-all">
      
      <!-- High-End Expense Amount Header -->
      <div class="flex items-center justify-between pb-3 mb-2 border-b border-slate-800">
        <div class="flex items-center gap-2.5 text-left">
          <div class="w-8 h-8 rounded-xl bg-rose-500/20 border border-rose-500/30 flex items-center justify-center text-rose-400 font-bold text-sm shadow-sm shadow-rose-500/20">
            💸
          </div>
          <div>
            <div class="text-[10px] font-extrabold uppercase tracking-widest text-slate-400 flex items-center gap-1.5">
              <span id="amountHeading">EXPENSE AMOUNT</span>
              <span class="w-1.5 h-1.5 rounded-full bg-rose-400 animate-pulse"></span>
            </div>
            <div class="text-xs font-bold text-slate-300 mt-0.5">
              <span id="amountHelp">Enter the purchase amount</span>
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
      <div id="quickAmountPresets" class="flex justify-center items-center gap-1.5 mt-2 flex-wrap">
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
              <span id="dateHeading">TRANSACTION DATE</span>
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
      <div id="purchasePaymentModes" class="grid grid-cols-2 gap-2 p-1 bg-[#101726] rounded-xl border border-slate-700/60">
        <button type="button" id="modeBankBtn" onclick="setPaymentMode('bank')" class="py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent">
          <span>🏦</span><span>Bank & Cards</span>
        </button>
        <button type="button" id="modeCashBtn" onclick="setPaymentMode('cash')" class="py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent">
          <span>💵</span><span>Cash</span>
        </button>
      </div>

      <!-- Credit Card Bill Settlement Card Picker (Visible when mode is cc_settle) -->
      <div id="ccSettleContainer" class="hidden space-y-2 p-3 rounded-xl bg-emerald-950/20 border border-emerald-500/30">
        <p class="text-xs font-bold text-slate-200">Credit card</p>
        <div id="ccSettleChips" class="grid grid-cols-1 gap-1.5"></div>
        <input type="hidden" id="selectedSettleCC" value="">
        <label class="flex items-center justify-between gap-3 rounded-xl border border-emerald-600/50 bg-emerald-950/30 px-3 py-2.5 text-sm font-semibold text-slate-100">
          Pay remaining balance
          <input id="confirmFullBill" type="checkbox" checked onchange="applyBillAmountMode()"
                 class="h-5 w-5 rounded accent-emerald-500">
        </label>
        <p id="billCycleStatus" role="status" class="text-xs text-emerald-200"></p>
      </div>

      <!-- Bank & Card Accounts Selection Grid (Hidden by default until Bank & Cards or Settle CC is selected) -->
      <div id="bankAccountsContainer" class="hidden space-y-2">
        <div class="flex items-center justify-between px-1">
          <div class="text-[10px] font-extrabold uppercase tracking-wider text-slate-400 flex items-center gap-1.5">
            <span id="accountPickerHeading">Debited Account / Card</span>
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
            <span id="cardBadgeStrategy" class="text-emerald-400 font-bold"></span>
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
      <div class="grid grid-cols-2 gap-2" id="categoryGroup">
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
      refreshBillQuote();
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

    function updateCardMetadata(cardName, limit, stmtDay, dueDay, strategy) {
      cardsMetadata[cardName] = {
        name: cardName,
        credit_limit: Number(limit) || 50000,
        statement_day: Number(stmtDay) || 15,
        due_day: Number(dueDay) || 5,
        preferred_strategy: strategy || "two_part"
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
        ? paymentAccounts.filter(acc => accountTypes[acc] === 'Bank Account')
        : paymentAccounts;

      const countBadge = document.getElementById('accountCountBadge');
      if (countBadge) countBadge.innerText = visibleAccounts.length;

      const currentSelected = document.getElementById('selectedAccount').value;
      container.innerHTML = '';

      const isOddTotal = (visibleAccounts.length % 2 !== 0);

      visibleAccounts.forEach((acc, index) => {
        const isSelected = (acc === currentSelected);
        const isLastOdd = isOddTotal && (index === visibleAccounts.length - 1);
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

    function chooseCardStrategy(id, value, restoreFocus = true) {
      const field = document.getElementById(id);
      const picker = field.closest('.card-strategy-picker');
      field.value = value === 'single_payment' ? value : 'two_part';
      for (const option of picker.querySelectorAll('.card-strategy-option')) {
        const selected = option.dataset.strategy === field.value;
        option.setAttribute('aria-pressed', String(selected));
        if (selected) document.getElementById(id + 'Selection').textContent = option.firstElementChild.textContent;
      }
      picker.open = false;
      if (restoreFocus) picker.querySelector('summary').focus();
    }

    document.addEventListener('click', function(event) {
      const picker = document.querySelector('.card-strategy-picker[open]');
      if (picker && !picker.contains(event.target)) picker.open = false;
    });
    document.addEventListener('keydown', function(event) {
      const picker = event.target.closest('.card-strategy-picker[open]');
      if (event.key === 'Escape' && picker) {
        event.preventDefault();
        picker.open = false;
        picker.querySelector('summary').focus();
      }
    });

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
      chooseCardStrategy('newCardStrategy', 'two_part', false);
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
        updateCardMetadata(formattedName, cardLimit, cardStmtDay, cardDueDay, document.getElementById('newCardStrategy').value);
      }

      if (typeof google !== 'undefined' && google.script?.run) {
        const card = newAccountType === 'card' ? cardsMetadata[formattedName] : null;
        persistAccount({ action: 'add', name: formattedName, card }, closeAddAccountModal);
        return;
      }
      paymentAccounts.push(formattedName);
      savePaymentAccounts();
      closeAddAccountModal();

      var currentMode = document.getElementById('selectedPaymentMode') ? document.getElementById('selectedPaymentMode').value : 'bank';
      if (currentMode === 'cc_settle') {
        lastCCSettleBank = formattedName;
      } else {
        lastBankModeAccount = formattedName;
        if (currentMode !== 'bank') setPaymentMode('bank');
      }
      document.getElementById('selectedAccount').value = formattedName;
      renderAccountChips();
      updateSelectedCardBadge(formattedName);

      showAccountConfirmation('add', formattedName, cardsMetadata[formattedName]);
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
      if (typeof google !== 'undefined' && google.script?.run) {
        persistAccount({ action: 'archive', name: removed }, function() {
          if (document.getElementById('selectedAccount').value === removed) {
            document.getElementById('selectedAccount').value = '';
          }
          closeDeleteAccountModal();
        });
        return;
      }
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

      showAccountConfirmation('archive', removed, cardsMetadata[removed]);
    }

    let accountTypes = {};
    let billQuote = null;
    let billQuoteVersion = 0;

    function applyAccounts(settings) {
      accountTypes = Object.fromEntries(settings.accounts.map(item => [item.name, item.type]));
      paymentAccounts = settings.accounts.map(item => item.name).filter(name => name !== '💵 Cash');
      cardsMetadata = Object.fromEntries(settings.cards.map(item => [item.name, item]));
    }

    function persistAccount(change, after) {
      const previousCard = cardsMetadata[change.name];
      google.script.run.withFailureHandler(function(error) {
        alert('Could not update account: ' + error);
      }).withSuccessHandler(function(settings) {
        applyAccounts(settings);
        after();
        renderAccountChips();
        showAccountConfirmation(change.action, change.name, cardsMetadata[change.name] || previousCard, settings.calendarPending);
      }).saveAccountSetting(change);
    }

    function showAccountConfirmation(action, name, card, calendarPending) {
      const type = card ? 'Card' : 'Payment account';
      const heading = action === 'edit' ? 'Card details saved' :
        type + (action === 'archive' ? ' archived' : ' added');
      let summary = action === 'archive' ? 'Past transactions are still available in your tracker.' :
        'Available in your payment accounts.';
      if (card && action !== 'archive') {
        const limit = card.credit_limit.toLocaleString(window.expensoLocale || 'en-IN');
        const strategy = card.preferred_strategy === 'single_payment' ? 'Single Due-Date Payment' : 'Two-Part Payment';
        summary = 'Limit ' + (window.expensoCurrency || '₹') + limit +
          ' · Statement day ' + card.statement_day + ' · Due day ' + card.due_day + ' · ' + strategy;
      }
      if (calendarPending) summary += ' Calendar reminder update is pending.';
      showSuccessModal({ accountUpdate: { heading, name, summary } });
    }

    loadPaymentAccounts();
    loadCardsMetadata();
    renderAccountChips();

    if (typeof google !== 'undefined' && google.script && google.script.run) {
      const button = document.getElementById('submitBtn');
      button.disabled = true;
      google.script.run.withFailureHandler(function(error) {
        alert('Could not load tracker settings: ' + error);
      }).withSuccessHandler(function(settings) {
        applyAccounts(settings);
        document.querySelectorAll('body *').forEach(function(element) {
          for (const node of element.childNodes) {
            if (node.nodeType === 3 && element.tagName !== 'SCRIPT' && element.tagName !== 'STYLE') {
              node.nodeValue = node.nodeValue.replaceAll('₹', settings.currencySymbol);
            }
          }
        });
        window.expensoCurrency = settings.currencySymbol;
        window.expensoLocale = settings.locale;
        const group = document.getElementById('categoryGroup');
        const template = group.querySelector('button');
        group.replaceChildren();
        settings.categories.filter(category => category !== "💳 Credit Card Bill Settlement").forEach(function(category) {
          const chip = template.cloneNode(false);
          chip.textContent = category;
          chip.type = 'button';
          chip.removeAttribute('onclick');
          chip.onclick = function() { selectCategory(chip, category); };
          group.appendChild(chip);
        });
        renderAccountChips();
        button.disabled = false;
      }).getAppSettings();
    }

    function openEditCardModal(cardName) {
      var modal = document.getElementById('editCardModal');
      if (!modal) return;
      var meta = getCardMetadata(cardName);
      document.getElementById('editCardTargetName').value = cardName;
      document.getElementById('editCardNameSubtitle').innerText = cardName;
      document.getElementById('editCardLimitInput').value = meta.credit_limit || 50000;
      document.getElementById('editCardStmtDayInput').value = meta.statement_day || 15;
      document.getElementById('editCardDueDayInput').value = meta.due_day || 5;
      chooseCardStrategy('editCardStrategy', meta.preferred_strategy, false);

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
      var strategy = document.getElementById('editCardStrategy').value;

      if (!limit || isNaN(limit) || limit < 1000) limit = 50000;
      if (!stmtDay || isNaN(stmtDay) || stmtDay < 1 || stmtDay > 31) stmtDay = 15;
      if (!dueDay || isNaN(dueDay) || dueDay < 1 || dueDay > 31) dueDay = 5;

      if (typeof google !== 'undefined' && google.script?.run) {
        persistAccount({ action: 'edit', name: cardName, card: {
          credit_limit: limit, statement_day: stmtDay, due_day: dueDay, preferred_strategy: strategy
        } }, function() {
          closeEditCardModal();
          updateSelectedCardBadge(document.getElementById('selectedAccount').value);
        });
        return;
      }
      updateCardMetadata(cardName, limit, stmtDay, dueDay, strategy);
      closeEditCardModal();

      var currentSelected = document.getElementById('selectedAccount').value;
      if (currentSelected === cardName) {
        updateSelectedCardBadge(cardName);
      }

      showAccountConfirmation('edit', cardName, cardsMetadata[cardName]);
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
      var strategyLabel = document.getElementById('cardBadgeStrategy');
      if (strategyLabel) strategyLabel.textContent = meta.preferred_strategy === 'single_payment'
        ? 'Single Due-Date Payment' : 'Two-Part Payment';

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

    function updateBillMode(isBill) {
      document.getElementById('categoryCard').classList.toggle('hidden', isBill);
      document.getElementById('quickAmountPresets').classList.toggle('hidden', isBill);
      document.getElementById('purchasePaymentModes').classList.toggle('hidden', isBill);
      document.getElementById('dateHeading').textContent = isBill ? 'PAYMENT DATE' : 'TRANSACTION DATE';
      document.getElementById('amountHeading').textContent = isBill ? 'CARD PAYMENT AMOUNT' : 'EXPENSE AMOUNT';
      document.getElementById('amountHelp').textContent = isBill ? 'Choose a card to load its tracked balance' : 'Enter the purchase amount';
      document.getElementById('accountPickerHeading').textContent = isBill ? 'Paid from bank' : 'Debited Account / Card';
      document.getElementById('expenseModeBtn').setAttribute('aria-pressed', String(!isBill));
      document.getElementById('modeCCSettleBtn').setAttribute('aria-pressed', String(isBill));
      document.getElementById('submitBtn').textContent = isBill ? 'Record payment' : 'Log expense';
    }

    function setPaymentMode(mode) {
      clearCardError('accountCard');
      var bankBtn = document.getElementById('modeBankBtn');
      var cashBtn = document.getElementById('modeCashBtn');
      var bankContainer = document.getElementById('bankAccountsContainer');
      var cashBadge = document.getElementById('cashConfirmedBadge');
      var ccSettleContainer = document.getElementById('ccSettleContainer');
      var modeInput = document.getElementById('selectedPaymentMode');
      var wasBill = modeInput.value === 'cc_settle';
      var isBill = mode === 'cc_settle';
      if (wasBill !== isBill) {
        document.getElementById('amount').value = '';
        document.getElementById('confirmFullBill').checked = true;
        billQuote = null;
        billQuoteVersion++;
      }
      updateBillMode(isBill);
      var accountInput = document.getElementById('selectedAccount');
      var amountInput = document.getElementById('amount');

      modeInput.value = mode;

      if (mode === 'cash') {
        cashBtn.className = 'py-2 px-3 rounded-lg text-xs font-black flex items-center justify-center gap-2 transition-all bg-emerald-600 text-white shadow-md shadow-emerald-600/40 border border-emerald-500';
        bankBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent';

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
        bankBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent';
        cashBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent';

        if (ccSettleContainer) ccSettleContainer.classList.remove('hidden');
        bankContainer.classList.remove('hidden');
        cashBadge.classList.add('hidden');
        amountInput.readOnly = false;
        amountInput.classList.remove('opacity-75', 'cursor-not-allowed');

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
        applyBillAmountMode();

        if (navigator.vibrate) navigator.vibrate(12);
      } else if (mode === 'bank') {
        bankBtn.className = 'py-2 px-3 rounded-lg text-xs font-black flex items-center justify-center gap-2 transition-all bg-blue-600 text-white shadow-md shadow-blue-600/40 border border-blue-500';
        cashBtn.className = 'py-2 px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-2 transition-all text-slate-400 hover:text-white border border-transparent';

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
      var cards = Object.keys(cardsMetadata).filter(name => paymentAccounts.includes(name));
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
        var safeAttr = escapeHtml(cardName);
        return '<button type="button" data-card="' + safeAttr + '" onclick="selectSettleCC(this.dataset.card)" class="' + cls + '"><span>' + escapeHtml(cardName) + '</span></button>';
      }).join('');
    }

    function applyBillAmountMode() {
      if (document.getElementById('selectedPaymentMode').value !== 'cc_settle') return;
      const full = document.getElementById('confirmFullBill').checked;
      const amount = document.getElementById('amount');
      amount.readOnly = full;
      amount.classList.toggle('opacity-75', full);
      amount.classList.toggle('cursor-not-allowed', full);
      if (full) amount.value = billQuote && billQuote.amount > 0 ? billQuote.amount.toFixed(2) : '';
      document.getElementById('amountHelp').textContent = full ?
        'Tracked remaining balance for the selected date' : 'Enter the amount you paid';
    }

    function refreshBillQuote() {
      if (document.getElementById('selectedPaymentMode').value !== 'cc_settle') return;
      const card = document.getElementById('selectedSettleCC').value;
      const date = document.getElementById('txDate').value;
      const status = document.getElementById('billCycleStatus');
      const version = ++billQuoteVersion;
      billQuote = null;
      applyBillAmountMode();
      if (!card || !date) {
        status.textContent = '';
        return;
      }
      status.textContent = 'Checking remaining balance…';
      google.script.run.withSuccessHandler(function(result) {
        if (version !== billQuoteVersion) return;
        if (!result?.success) {
          status.textContent = result?.error || 'Could not load the balance.';
          return;
        }
        billQuote = { amount: Number(result.amount), card, date };
        status.textContent = billQuote.amount > 0 ?
          'Remaining: ' + (window.expensoCurrency || '₹') +
            billQuote.amount.toLocaleString(window.expensoLocale || 'en-IN', {minimumFractionDigits: 2, maximumFractionDigits: 2}) :
          'No tracked balance on this date.';
        applyBillAmountMode();
      }).withFailureHandler(function() {
        if (version === billQuoteVersion) status.textContent = 'Could not load the balance. Select the card again.';
      }).getCardSettlementQuote({ card, date });
    }

    function selectSettleCC(cardName) {
      lastCCSettleCard = cardName;
      document.getElementById('selectedSettleCC').value = cardName;
      document.getElementById('confirmFullBill').checked = true;
      document.getElementById('amount').value = '';
      renderCCSettleChips();
      refreshBillQuote();
      if (navigator.vibrate) navigator.vibrate(10);
    }

    function deselectAll() {
      // 1. Clear Amount
      document.getElementById('amount').value = '';

      // 2. Clear Description
      document.getElementById('description').value = '';

      // 3. Reset the mode and the bill controls.
      setPaymentMode('bank');
      document.getElementById('selectedPaymentMode').value = '';
      document.getElementById('selectedSettleCC').value = '';
      document.getElementById('confirmFullBill').checked = true;
      document.getElementById('billCycleStatus').textContent = '';
      document.getElementById('ccSettleContainer').classList.add('hidden');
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

      if (navigator.vibrate) navigator.vibrate(10);
    }

    function handleFormSubmit(e) {
      e.preventDefault();

      // 1. Validate Amount
      var amount = document.getElementById('amount').value;
      if (!amount || isNaN(amount) || parseFloat(amount) <= 0) {
        highlightError('amountCard', 'Enter Valid Amount', 'Enter an amount greater than zero.', 'AMOUNT REQUIRED');
        return;
      }

      // 2. Validate Payment Option & Account
      var account = document.getElementById('selectedAccount').value;
      var mode = document.getElementById('selectedPaymentMode').value;
      if (!account || account.trim() === '') {
        if (mode === 'bank') {
          highlightError('accountCard', 'Select Debited Bank', 'Select the account used for this transaction.', 'BANK REQUIRED');
        } else {
          highlightError('accountCard', 'Choose Payment Option', 'Select Cash or choose a debited bank account.', 'PAYMENT OPTION REQUIRED');
        }
        return;
      }

      const isBill = mode === 'cc_settle';
      // 3. Validate Category
      var category = document.getElementById('selectedCategory').value;
      if (!isBill && (!category || category.trim() === '')) {
        highlightError('categoryCard', 'Select Spending Category', 'Choose a category configured in your tracker.', 'CATEGORY REQUIRED');
        return;
      }

      // 4. Validate Date
      var date = document.getElementById('txDate').value;
      if (!date || date.trim() === '') {
        highlightError('dateCard', 'Select Transaction Date', 'Choose the date this expense was incurred.', 'DATE REQUIRED');
        return;
      }

      const card = isBill ? document.getElementById('selectedSettleCC').value : '';
      const confirmedFull = isBill && document.getElementById('confirmFullBill').checked;
      if (isBill && (!card || !billQuote || billQuote.card !== card || billQuote.date !== date)) {
        highlightError('accountCard', 'Select a card', 'Wait for the balance to load before recording the payment.', 'BALANCE REQUIRED');
        return;
      }
      const fingerprint = JSON.stringify([amount, account, category, date, card, confirmedFull, document.getElementById('description').value]);
      if (window.expensoPending?.fingerprint !== fingerprint) {
        window.expensoPending = { fingerprint, id: globalThis.crypto?.randomUUID?.() ||
          Date.now().toString(36) + '-' + Math.random().toString(36).slice(2) + Math.random().toString(36).slice(2) };
      }
      var payload = {
        id: window.expensoPending.id,
        card: card,
        confirmedFull: confirmedFull,
        amount: amount,
        type: document.getElementById('selectedType').value,
        account: account,
        category: category,
        description: document.getElementById('description').value,
        date: date,
        dateFriendly: document.getElementById('activeDateDisplay').innerText
      };

      const buttonLabel = isBill ? 'Record payment' : 'Log expense';
      var submitBtn = document.getElementById('submitBtn');
      if (submitBtn) {
        submitBtn.disabled = true;
        submitBtn.innerHTML = '<span>⏳ Logging...</span>';
      }

      if (typeof google !== 'undefined' && google.script && google.script.run) {
        const runner = google.script.run
          .withSuccessHandler(function(res) {
            if (submitBtn) {
              submitBtn.disabled = false;
              submitBtn.textContent = buttonLabel;
            }
            if (!res || !res.success) {
              if (res?.refreshQuote) refreshBillQuote();
              alert(res?.error || 'Could not save this transaction.');
              return;
            }
            window.expensoPending = null;
            if (res.cardReportPending) alert('Expense saved. Credit Card Transactions will be refreshed in the background.');
            if (isBill) payload.paymentStatus = res.status || 'Paid';
            showSuccessModal(payload);
          })
          .withFailureHandler(function(err) {
            if (submitBtn) {
              submitBtn.disabled = false;
              submitBtn.textContent = buttonLabel;
            }
            alert('Could not save: ' + err);
          });
        if (isBill) runner.logCreditCardBillPayment(payload);
        else runner.logExpenseFromWebApp(payload);
      } else {
        if (submitBtn) {
          submitBtn.disabled = false;
          submitBtn.textContent = buttonLabel;
        }
        alert('The tracker connection is unavailable. Reopen the web app and try again.');
      }
    }

    let modalTimer = null;
    let modalCountdownTimer = null;
    let modalCloseTimer = null;

    function showSuccessModal(data) {
      const account = data.accountUpdate;
      document.getElementById('receiptAccountDetails').classList.toggle('hidden', !account);
      for (const id of ['receiptExpenseAmount', 'receiptExpenseDetails', 'receiptActionIcon']) {
        document.getElementById(id).classList.toggle('hidden', Boolean(account));
      }
      document.getElementById('receiptActionLabel').textContent = account ? 'Done' : 'Log another expense';
      document.getElementById('receiptBadgeLabel').textContent = account ? 'Accounts updated' :
        data.paymentStatus ? 'Payment recorded' : 'Expense recorded';
      if (account) {
        document.getElementById('receiptHeading').textContent = account.heading;
        document.getElementById('receiptAccountName').textContent = account.name;
        document.getElementById('receiptAccountSummary').textContent = account.summary;
      } else {
        const amount = parseFloat(data.amount) || 0;
        document.getElementById('modalAmount').textContent = amount.toLocaleString(window.expensoLocale || 'en-IN', {
          minimumFractionDigits: 2, maximumFractionDigits: 2
        });
        document.getElementById('modalDate').textContent = data.dateFriendly || data.date;
        document.getElementById('receiptHeading').textContent = data.paymentStatus === 'Paid' ?
          'Full card payment recorded' : data.paymentStatus === 'Partial' ? 'Partial card payment recorded' : 'Expense saved';
        document.getElementById('modalCategoryLabel').textContent = data.paymentStatus ? 'Credit card' : 'Category';
        document.getElementById('modalCategory').textContent = data.paymentStatus ? data.card : data.category;
        document.getElementById('modalAccount').textContent = data.account;
        const description = (data.description || '').trim();
        document.getElementById('modalDescription').textContent = description;
        document.getElementById('modalDescRow').classList.toggle('hidden', !description);
      }

      // 2. Open modal with smooth spring entrance
      clearTimeout(modalCloseTimer);
      var modal = document.getElementById('successModal');
      var card = document.getElementById('successCard');
      modal.classList.remove('hidden', 'pointer-events-none');
      void modal.offsetWidth; // Force reflow
      modal.classList.remove('opacity-0');
      modal.classList.add('opacity-100');
      card.classList.remove('scale-95');
      card.classList.add('scale-100');
      document.getElementById('receiptAction').focus({ preventScroll: true });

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
      if (!modal.classList.contains('opacity-100')) return;
      const accountConfirmation = !document.getElementById('receiptAccountDetails').classList.contains('hidden');

      modal.classList.remove('opacity-100');
      modal.classList.add('opacity-0');
      if (card) {
        card.classList.remove('scale-100');
        card.classList.add('scale-95');
      }

      modalCloseTimer = setTimeout(function() {
        modal.classList.add('hidden', 'pointer-events-none');
        if (accountConfirmation) {
          const manage = document.getElementById('manageAccountsBtn');
          (manage.getClientRects().length ? manage : document.getElementById('expenseModeBtn'))
            .focus({ preventScroll: true });
        } else {
          deselectAll();
          document.getElementById('amount').focus();
        }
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
function showWebAppDeploymentInstructions_() {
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
          <li>Set <strong>Execute as:</strong> "Me" and <strong>Who has access:</strong> "Only myself" for a personal tracker.</li>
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
function getColumnValues_(sheet, colLetter, startRow) {
  const lastRow = sheet.getLastRow();
  if (lastRow < startRow) return [];
  const range = sheet.getRange(colLetter + startRow + ':' + colLetter + lastRow);
  const values = range.getValues();
  return [...new Set(values.map(r => String(r[0]).trim()).filter(v => v.length > 0))];
}
