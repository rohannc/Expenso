// Annual workbook contract. Keep these tab names and field labels in the generator.
// Positions, row counts, the year and the category lists are discovered in the copy.
const TABLES = {
  expenses: {
    name: "All Expenses", hidden: 2,
    fields: { date: "Date", amount: "Amount", category: "Category", account: "Payment Account",
      type: "Payment Account Type", description: "Description", spendingFor: "Spending For",
      recordedAt: "Recorded At", id: "Transaction ID", billId: "Bill Payment ID" }
  },
  credit: {
    name: "Credit Card Transactions", hidden: 2,
    fields: { date: "Purchase Date", card: "Credit Card", category: "Category", description: "Description",
      amount: "Purchase Amount", spendingFor: "Spending For", bank: "Paid Via Bank", id: "Transaction ID", billId: "Bill Payment ID" }
  },
  bills: {
    name: "Credit Bill Payments", hidden: 1,
    fields: { cycle: "Due Cycle", card: "Credit Card", paidOn: "Payment Date", amount: "Amount Paid",
      bank: "Paid From", recordedAt: "Recorded At", id: "Bill Payment ID" }
  },
  summary: {
    name: "Credit Summary", hidden: 0,
    fields: { name: "Credit Card", limit: "Credit Limit", outstanding: "Outstanding", available: "Available Limit",
      usage: "Utilization", status: "Usage Status", threshold: "30% Threshold", target: "15% Target",
      next: "Next Payment Date", strategy: "Payment Strategy", personal: "Personal Balance", others: "Others’ Balance", bar: "Usage" }
  }
};
const SETTINGS = {
  name: "Settings", width: 11, imports: "Imported Monthly Totals", months: "Monthly Categories & Budgets",
  products: [
    { title: "Credit Cards", type: "Credit Card", range: "ActiveCards",
      fields: { name: "Credit Card", limit: "Credit Limit", statement: "Statement Day", due: "Due Day", strategy: "Payment Strategy" } },
    { title: "Bank Accounts", type: "Bank Account", range: "BankSources",
      fields: { name: "Account Name", type: "Account Type" } },
    { title: "Cash & Digital Wallet", type: "Cash", fields: { name: "Account Name", type: "Account Type" } }
  ]
};
const REPORT_WIDTHS = { Dashboard: 12, Trends: 15, [SETTINGS.name]: SETTINGS.width };
const MONTH_NAMES = ["January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December"];
const PAYMENT_STRATEGIES = {
  two_part: "Two-Part Payment",
  single_payment: "Single Due-Date Payment"
};
const TABLE_BODY_FILLS = ["#ffffff", "#f4f1fa"];
const PENDING_PAYMENT = "EXPENSO_PENDING_PAYMENT_V2";
const PERSONAL = "Personal";
const SOMEONE_ELSE = "For Someone Else";
// Reserved for purchases outside the personal monthly budgets, on any account.
const OTHER_CATEGORY = "👥 " + SOMEONE_ELSE;
const SHEET_FORMATS = {
  date: "dd mmm yyyy",
  timestamp: "dd mmm yyyy hh:mm:ss",
  amount: '"₹"#,##0.00',
  percent: "0.0%",
  text: "@"
};
const ACCOUNT_ARCHIVE_NOTE = "Expenso: archived payment account";
const PENDING_REPORT = "EXPENSO_SYNC_PENDING";
const SETTINGS_CACHE_REVISION = "EXPENSO_SETTINGS_REVISION";
const SETTINGS_CACHE_TTL_SECONDS = 30;
const DEFAULT_EXPENSO_ICON_URL = "https://raw.githubusercontent.com/rohannc/Expenso/main/assets/expenso_app_icon.png";

function onOpen(event) {
  SpreadsheetApp.getUi().createMenu("💳 Expenso")
    .addItem("Open Mobile Web App", "showWebAppDeploymentInstructions_")
    .addItem("Refresh Card Activity", "syncTrackerNow_")
    .addToUi();

  const tracker = event?.source || SpreadsheetApp.getActiveSpreadsheet();
  const widths = { ...REPORT_WIDTHS };
  try {
    let bills;
    for (const spec of Object.values(TABLES)) {
      const table = findTable_(tracker, spec);
      if (spec === TABLES.bills) bills = table;
      widths[spec.name] = table.start + table.width - spec.hidden - 1;
    }
    const config = readSettings_(tracker);
    alignTrackerClock_(tracker, config.settings);
    setBillValidation_(bills, config);
  } catch (error) {
    tracker.toast(error.message, "Expenso");
    return;
  }
  for (const [name, lastVisible] of Object.entries(widths)) {
    const sheet = tracker.getSheetByName(name);
    if (!sheet) continue;
    const max = sheet.getMaxColumns();
    const extra = max - lastVisible;
    if (extra > 0) sheet.hideColumns(lastVisible + 1, extra);
  }
}

function doGet() {
  const properties = PropertiesService.getScriptProperties();
  const configured = (properties.getProperty("EXPENSO_ICON_URL") || "").trim();
  const iconUrl = /^https:\/\/[^\s"'<>]+\.png(?:[?#][^\s"'<>]*)?$/i.test(configured) ? configured : DEFAULT_EXPENSO_ICON_URL;
  let startup;
  try {
    startup = { settings: startupSettings_(getTracker_(properties), properties) };
  } catch (error) {
    startup = { error: String(error.message || error) };
    Logger.log("Payment options could not load: " + startup.error);
  }
  return HtmlService.createHtmlOutput(getFintechAppHtml_(iconUrl, startup))
    .setTitle(startup.settings ? "Expenso · " + startup.settings.year : "Expenso")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setFaviconUrl(iconUrl);
}

function getTracker_(properties = PropertiesService.getScriptProperties()) {
  const id = properties.getProperty("EXPENSO_SHEET_ID");
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (id && active && active.getId() !== id) {
    throw new Error("This copy has another spreadsheet's binding. Set EXPENSO_SHEET_ID to this copy's spreadsheet ID.");
  }
  if (active || id) return active || SpreadsheetApp.openById(id);
  throw new Error("Open the tracker spreadsheet or set EXPENSO_SHEET_ID to the Google Sheets spreadsheet ID.");
}

function trackerSheet_(ss, name) {
  const sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error('The tracker is missing the "' + name + '" tab. Use a copy of the final seven-tab workbook.');
  return sheet;
}


function columnLetter_(index) {
  let name = "";
  for (let n = index; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + (n - 1) % 26) + name;
  return name;
}

function label_(value) {
  return String(value ?? "").trim().replace(/[’‘]/g, "'").replace(/\s+/g, " ").toLowerCase();
}

// Resolve contiguous tables by heading. A missing or duplicated field must stop the write.
function tableAt_(sheet, spec, values, header, left) {
  const labels = Object.entries(spec.fields);
  const headers = values[header].slice(left, left + labels.length).map(label_);
  const keys = [];
  const col = {};
  for (const [key, title] of labels) {
    const offset = headers.indexOf(label_(title));
    if (offset < 0 || keys[offset]) {
      throw new Error('Check the "' + title + '" heading in ' + sheet.getName() + ' row ' + (header + 1) + '.');
    }
    keys[offset] = key;
    col[key] = left + offset + 1;
  }
  return {
    ...spec, sheet, col, keys, first: header + 2, start: left + 1, width: keys.length,
    ref(key, row = "") { return columnLetter_(col[key]) + row; },
    values(record) { return keys.map(key => record[key]); }
  };
}

function findTable_(ss, spec) {
  const sheet = trackerSheet_(ss, spec.name);
  const fields = Object.values(spec.fields).map(label_);
  const matches = row => {
    const labels = row.map(label_);
    return fields.every(field => labels.includes(field));
  };
  // A small first read covers the standard layout. For a moved table, find a
  // distinctive heading without reading the full transaction history.
  const rows = sheet.getRange(1, 1, Math.min(20, sheet.getMaxRows()), Math.min(26, sheet.getMaxColumns())).getValues();
  let header = rows.findIndex(matches);
  const inFirstRead = header >= 0;
  if (!inFirstRead) {
    const field = spec.fields.id || spec.fields.status;
    const candidates = sheet.createTextFinder(field).matchEntireCell(true).findAll();
    for (const cell of candidates) {
      const index = cell.getRow() - 1;
      const row = sheet.getRange(index + 1, 1, 1, sheet.getLastColumn()).getValues()[0];
      if (!matches(row)) continue;
      rows[index] = row;
      header = index;
      break;
    }
  }
  if (header < 0) throw new Error('Check the column headings in "' + spec.name + '". Use the annual tracker workbook.');
  const left = rows[header].findIndex(value => fields.includes(label_(value)));
  const table = tableAt_(sheet, spec, rows, header, left);
  if (table.keys.some((key, i) => (i >= table.width - spec.hidden) !== ["id", "billId"].includes(key))) {
    throw new Error("Keep the ID columns at the end of " + spec.name + ".");
  }
  if (spec === TABLES.summary && header > 0) {
    const above = inFirstRead ? rows.slice(0, header).map(row => row[left]) :
      sheet.getRange(1, left + 1, header, 1).getValues().flat();
    const banner = above.findIndex(value => /^outstanding\b/i.test(String(value).trim()));
    if (banner >= 0) table.banner = banner + 1;
  }
  return table;
}

function ledgerLayout_(ss) {
  return { ss, expenses: findTable_(ss, TABLES.expenses), credit: findTable_(ss, TABLES.credit),
    bills: findTable_(ss, TABLES.bills) };
}

function records_(table) {
  const count = table.sheet.getLastRow() - table.first + 1;
  if (count <= 0) return [];
  const rows = table.sheet.getRange(table.first, table.start, count, table.width).getValues();
  return rows.map((values, index) => {
    const entry = { row: table.first + index };
    table.keys.forEach((key, i) => { entry[key] = values[i]; });
    return entry;
  });
}

function findLabel_(rows, text, before = rows.length) {
  const wanted = label_(text);
  for (let r = 0; r < before; r++) {
    const c = rows[r].findIndex(value => label_(value) === wanted);
    if (c >= 0) return { row: r + 1, column: c + 1 };
  }
  throw new Error('Missing "' + text + '" in Settings. Check the annual workbook layout.');
}

// Read only the visible settings columns, never the thousands of hidden report rows.
// Each month ends at its own Total, so different category counts and gaps are fine.
function settingsGrid_(sheet) {
  const max = sheet.getMaxRows();
  const values = [];
  const found = new Set();
  let finalTotals = 0;
  while (values.length < max) {
    const count = Math.min(256, max - values.length);
    const block = sheet.getRange(values.length + 1, 1, count, SETTINGS.width).getValues();
    for (const row of block) {
      values.push(row);
      row.forEach(value => {
        if (typeof value !== "string" || !value) return;
        const index = monthIndex_(value);
        if (index >= 0) found.add(index);
        if (found.size && label_(value) === "total") finalTotals++;
      });
      if (found.size === MONTH_NAMES.length && finalTotals >= MONTH_NAMES.length) return values;
    }
    // getLastRow() includes the hidden calculation columns. Stop on an empty
    // block instead of downloading the entire ledger capacity on an old copy.
    if (block.every(row => row.every(value => value === ""))) break;
  }
  return values;
}

function monthIndex_(value) {
  const match = /^([a-z]+)(?:\s+\d{4})?\s*[·•–-]?\s*category\s*(?:&|and)\s*budget$/i.exec(label_(value));
  return match ? MONTH_NAMES.findIndex(month => label_(month) === match[1]) : -1;
}

function monthlyCategories_(rows, first) {
  const result = {};
  for (let i = first; i < rows.length; i++) {
    rows[i].forEach((title, start) => {
      const month = monthIndex_(title);
      if (month < 0) return;
      const headers = (rows[i + 1] || []).slice(start, start + 5).map(label_);
      const offset = headers.indexOf("category");
      if (offset < 0 || !headers.includes("monthly budget") || result[month + 1]) {
        throw new Error("Check the " + MONTH_NAMES[month] + " category table in Settings.");
      }
      const column = start + offset;
      const categories = [];
      let j = i + 2;
      for (; j < rows.length && label_(rows[j][column]) !== "total"; j++) {
        const value = rows[j][column];
        if (monthIndex_(value) >= 0) break;
        if (typeof value !== "string" || !value.trim() || value === OTHER_CATEGORY) continue;
        if (categories.some(name => label_(name) === label_(value))) {
          throw new Error("Duplicate category in " + MONTH_NAMES[month] + " at row " + (j + 1) + ".");
        }
        categories.push(value);
      }
      if (label_(rows[j]?.[column]) !== "total") throw new Error("Missing Total for " + MONTH_NAMES[month] + " in Settings.");
      result[month + 1] = categories;
    });
  }
  if (Object.keys(result).length !== MONTH_NAMES.length) throw new Error("Settings needs a Category & Budget table for every month.");
  return result;
}

function purchasePaymentMode_(account) {
  return account.type === "Credit Card" ? "credit" : account.type === "Cash" ? "cash" : "bank";
}

function cardDetails_(name, limit, statement, due, strategy) {
  const preferred = Object.keys(PAYMENT_STRATEGIES).find(key => strategy === key || strategy === PAYMENT_STRATEGIES[key]);
  if (!paymentCents_(limit) || ![statement, due].every(day => Number.isInteger(day) && day >= 1 && day <= 31) || !preferred) {
    throw new Error("Check the credit limit, statement day, due day and payment strategy for " + name + ".");
  }
  return { name, credit_limit: Number(limit), statement_day: statement, due_day: due, preferred_strategy: preferred };
}

function readSettings_(ss) {
  const sheet = trackerSheet_(ss, SETTINGS.name);
  const rows = settingsGrid_(sheet);
  const months = findLabel_(rows, SETTINGS.months).row;
  // A generated workbook can omit the imported history section altogether.
  const imports = rows.slice(0, months - 1).findIndex(row => row.some(value => label_(value) === label_(SETTINGS.imports)));
  const boundary = imports < 0 ? months : imports + 1;
  const products = SETTINGS.products.map(spec => {
    const title = findLabel_(rows, spec.title, boundary - 1);
    return tableAt_(sheet, spec, rows, title.row, title.column - 1);
  });
  const first = Math.min(...products.map(group => group.first));
  const last = boundary - 2;
  if (products.some(group => group.first > last)) {
    throw new Error("Check the account tables and blank separator row in Settings.");
  }
  const preference = key => {
    const { row, column } = findLabel_(rows, key, first - 2);
    // Each preference value is immediately to the right of its label.
    return { value: rows[row - 1][column], column: columnLetter_(column + 1), row };
  };
  const yearCell = preference("Workbook Year");
  const year = Number(yearCell.value);
  if (!Number.isInteger(year) || year < 1900 || year > 9998) throw new Error("Enter a four-digit Workbook Year in Settings.");
  const yearRef = yearCell.column + yearCell.row;
  const cutoff = preference("Reporting Cutoff");
  const cutoffRef = "$" + cutoff.column + "$" + cutoff.row;
  const notes = sheet.getRange(first, 1, last - first + 1, SETTINGS.width).getNotes();
  const roster = [];
  for (const group of products) {
    for (let r = group.first; r <= last; r++) {
      const item = key => rows[r - 1][group.col[key] - 1];
      const name = item("name");
      if (!name) continue;
      if (typeof name !== "string" || !name.trim() || (group.col.type && item("type") !== group.type)) {
        throw new Error("Check " + group.title + " in Settings row " + r + ".");
      }
      const note = notes[r - first][group.col.name - 1] || "";
      const archived = note.split("\n").includes(ACCOUNT_ARCHIVE_NOTE);
      const account = { name, row: r, group, type: group.type, note, archived };
      if (group.type === "Credit Card") {
        account.card = cardDetails_(name, item("limit"), item("statement"), item("due"), item("strategy"));
      }
      if (roster.some(entry => label_(entry.name) === label_(name))) throw new Error("Duplicate payment account in Settings: " + name);
      roster.push(account);
    }
  }
  const categoriesByMonth = monthlyCategories_(rows, months);
  const timeZone = String(preference("Tracker Time Zone").value || ss.getSpreadsheetTimeZone());
  const locale = String(preference("Locale").value || "en-IN");
  const currencySymbol = String(preference("Currency Symbol").value || "₹");
  const active = roster.filter(item => !item.archived);
  const settings = {
    year, timeZone, locale, currencySymbol, categoriesByMonth,
    accounts: active.map(item => ({ name: item.name, type: item.type, paymentMode: purchasePaymentMode_(item) })),
    cards: active.filter(item => item.card).map(item => item.card)
  };
  return { sheet, rows, first, last, roster, products, yearRef, cutoffRef, settings };
}

function getAppSettings() {
  return readSettings_(getTracker_()).settings;
}

function startupSettings_(ss, properties) {
  // A reader already in progress can only repopulate its previous revision after an edit.
  const revision = properties.getProperty(SETTINGS_CACHE_REVISION) || "0";
  const key = "expenso-annual-v1:" + ss.getId() + ":" + revision;
  let cache;
  try {
    cache = CacheService.getScriptCache();
    const cached = cache.get(key);
    if (cached) return JSON.parse(cached);
  } catch (error) {
    Logger.log("Startup settings cache read skipped: " + error);
  }
  const settings = readSettings_(ss).settings;
  try {
    if (cache) cache.put(key, JSON.stringify(settings), SETTINGS_CACHE_TTL_SECONDS);
  } catch (error) {
    Logger.log("Startup settings cache write skipped: " + error);
  }
  return settings;
}

function invalidateStartupSettings_() {
  try {
    PropertiesService.getScriptProperties().setProperty(SETTINGS_CACHE_REVISION, Utilities.getUuid());
  } catch (error) {
    Logger.log("Startup settings cache invalidation skipped: " + error);
  }
}

function validDate_(date) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return false;
  const parsed = new Date(date);
  return Number.isFinite(parsed.getTime()) && parsed.toISOString().slice(0, 10) === date;
}

function validId_(id) {
  return /^[a-zA-Z0-9-]{16,80}$/.test(id);
}

function isoDate_(value, zone) {
  return value instanceof Date ? Utilities.formatDate(value, zone, "yyyy-MM-dd") : String(value || "").trim();
}

function asSheetDate_(date, zone) {
  return Utilities.parseDate(date, zone, "yyyy-MM-dd");
}

// A converted workbook can default to a different day than the app. TODAY(),
// payment dates and Recorded At must all use the tracker's configured clock.
function alignTrackerClock_(ss, settings) {
  if (ss.getSpreadsheetTimeZone() !== settings.timeZone) {
    ss.setSpreadsheetTimeZone(settings.timeZone);
    SpreadsheetApp.flush();
  }
  return settings.timeZone;
}

function paymentCents_(value) {
  const amount = Number(value);
  const cents = Math.round((amount + Number.EPSILON) * 100);
  return cents > 0 && Number.isSafeInteger(cents) && Math.abs(amount - cents / 100) < 1e-6 ? cents : 0;
}

function sheetLiteral_(value) {
  return typeof value === "string" && /^[=+@'-]/.test(value) ? "'" + value : value;
}

function ensureRows_(sheet, last) {
  const max = sheet.getMaxRows();
  if (last > max) sheet.insertRowsAfter(max, Math.max(last - max, 25));
}

function styleTableRows_(table, first, count) {
  const { sheet, first: templateRow, start: startColumn, width } = table;
  const last = first + count - 1;
  ensureRows_(sheet, last);
  const template = sheet.getRange(templateRow, startColumn, 1, width);
  const endColumn = startColumn + width - 1;
  if (first < templateRow) template.copyFormatToRange(sheet, startColumn, endColumn, first, Math.min(last, templateRow - 1));
  if (last > templateRow) template.copyFormatToRange(sheet, startColumn, endColumn, Math.max(first, templateRow + 1), last);
  sheet.setRowHeightsForced(first, count, sheet.getRowHeight(templateRow));
  return shadeTableRows_(sheet.getRange(first, startColumn, count, width), templateRow);
}

function shadeTableRows_(range, tableStart) {
  const offset = range.getRow() - tableStart;
  const fills = TABLE_BODY_FILLS.map(color => Array(range.getNumColumns()).fill(color));
  const backgrounds = Array.from({ length: range.getNumRows() }, (_, row) => fills[(row + offset) % fills.length]);
  return range.setBackgrounds(backgrounds);
}

function setRecordNumberFormats_(table, body, formats) {
  const current = body.getNumberFormats();
  const sheet = body.getSheet();
  const changes = [];
  for (const [column, format] of Object.entries(formats)) {
    const offset = table.col[column] - table.start;
    let first = -1;
    for (let row = 0; row <= current.length; row++) {
      const formatDiffers = row < current.length && (current[row][offset] || "").replace(/\\ /g, " ") !== format;
      if (formatDiffers && first < 0) first = row;
      if (!formatDiffers && first >= 0) {
        changes.push({ offset, first, count: row - first, format });
        first = -1;
      }
    }
  }
  if (!changes.length) return;
  const apply = ({ offset, first, count, format }) =>
    sheet.getRange(body.getRow() + first, body.getColumn() + offset, count).setNumberFormat(format);
  try {
    changes.forEach(apply);
    SpreadsheetApp.flush();
  } catch (error) {
    if (!isTypedColumnError_(error)) throw error;
    // Native table types own their display format. Keep writing actual numbers
    // and dates, and still apply our formats to the other columns in the batch.
    for (const change of changes) {
      try {
        apply(change);
        SpreadsheetApp.flush();
      } catch (columnError) {
        if (!isTypedColumnError_(columnError)) throw columnError;
      }
    }
  }
}

function queueTrackerSync_() {
  PropertiesService.getScriptProperties().setProperty(PENDING_REPORT, "true");
}

function sortExpenses_(table) {
  const { sheet, first, start, width, col } = table;
  const count = sheet.getLastRow() - first + 1;
  if (count > 1) {
    const body = sheet.getRange(first, start, count, width);
    body.sort([{ column: col.date, ascending: false }, { column: col.recordedAt, ascending: false }]);
    shadeTableRows_(body, first);
  }
}

function categoryChoices_(categoriesByMonth, date, spendingFor) {
  if (spendingFor === SOMEONE_ELSE) return [OTHER_CATEGORY];
  return categoriesByMonth[Number(date.slice(5, 7))] || [];
}

// Sheets can leave dropdowns at their old row numbers after a sort. Reuse
// the sorted ledger for the credit view and apply the rules in one batch.
function refreshExpenseRows_(layout, settings, refreshCredit) {
  const table = layout.expenses;
  sortExpenses_(table);
  const expenses = expenseRows_(layout);
  if (expenses.length) {
    const count = expenses[expenses.length - 1].row - table.first + 1;
    const column = table.sheet.getRange(table.first, table.col.category, count);
    const rules = count === expenses.length ? [] : column.getDataValidations();
    const byMonth = new Map();
    const corrections = [];
    for (const entry of expenses) {
      const other = entry.spendingFor === SOMEONE_ELSE;
      const key = other ? SOMEONE_ELSE : entry.date.slice(0, 7);
      if (!byMonth.has(key)) {
        const choices = categoryChoices_(settings.categoriesByMonth, entry.date, entry.spendingFor);
        byMonth.set(key, choices.length ? choiceRule_(choices) : null);
      }
      rules[entry.row - table.first] = [byMonth.get(key)];
      if (other && entry.category !== OTHER_CATEGORY) corrections.push(table.ref("category", entry.row));
    }
    try {
      column.setDataValidations(rules);
    } catch (error) {
      if (!isTypedColumnError_(error)) throw error;
    }
    // Only older non-personal purchases need a value change.
    if (corrections.length) table.sheet.getRangeList(corrections).setValue(OTHER_CATEGORY);
  }
  if (refreshCredit) refreshCardTransactions_(layout, expenses);
}

function trackerDateError_(date, settings, now) {
  if (!validDate_(date)) return "Choose a valid date.";
  if (Number(date.slice(0, 4)) !== settings.year) return "Choose a date in the " + settings.year + " tracker.";
  const today = isoDate_(now, settings.timeZone);
  return date > today ? "Choose a date on or before " + today + " in the tracker." : "";
}

function appendTarget_(table, formats) {
  const row = Math.max(table.first, table.sheet.getLastRow() + 1);
  const target = styleTableRows_(table, row, 1);
  setRecordNumberFormats_(table, target, formats);
  return target;
}

function formatDescription_(value) {
  const words = {
    sip: "SIP", pg: "PG", gst: "GST", lpg: "LPG", sbi: "SBI", hdfc: "HDFC", icici: "ICICI",
    upi: "UPI", emi: "EMI", atm: "ATM", idfc: "IDFC", blr: "BLR", ikea: "IKEA", iphone: "iPhone",
    paytm: "Paytm", wifi: "WiFi", jio: "Jio", zomato: "Zomato", youtube: "YouTube", gpay: "GPay"
  };
  return String(value || "").trim().replace(/\s+/g, " ").replace(/[\p{L}\p{M}\d]+(?:['’][\p{L}\p{M}\d]+)*/gu, token => {
    const lower = token.toLowerCase();
    if (Object.prototype.hasOwnProperty.call(words, lower)) return words[lower];
    return lower.charAt(0).toUpperCase() + lower.slice(1);
  });
}

function logExpenseFromWebApp(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = getTracker_();
    const layout = ledgerLayout_(ss);
    const properties = PropertiesService.getScriptProperties();
    recoverPayment_(layout, properties);
    const table = layout.expenses;
    const now = new Date();
    const settings = readSettings_(ss).settings;
    const zone = alignTrackerClock_(ss, settings);
    const amount = paymentCents_(data.amount);
    const date = String(data.date || "");
    const account = settings.accounts.find(item => item.name === data.account);
    const id = String(data.id || "");
    const spendingFor = data.spendingFor || PERSONAL;
    const dateError = trackerDateError_(date, settings, now);
    if (dateError) return { success: false, error: dateError };
    if (!amount || !account || (data.paymentMode && data.paymentMode !== account.paymentMode) || !validId_(id)) {
      return { success: false, error: "Check the amount and payment account." };
    }
    if (spendingFor !== PERSONAL && spendingFor !== SOMEONE_ELSE) {
      return { success: false, error: "Choose who the purchase was for." };
    }
    // Resolve this before checking the ID so retries also use the canonical category.
    const choices = categoryChoices_(settings.categoriesByMonth, date, spendingFor);
    const category = spendingFor === SOMEONE_ELSE ? OTHER_CATEGORY : data.category;
    if (!choices.includes(category)) {
      return { success: false, error: "Choose a category configured for " + date.slice(0, 7) + " in Settings. Reload the app if the list changed." };
    }
    const description = formatDescription_(data.description);
    const last = table.sheet.getLastRow();
    if (last >= table.first) {
      const match = table.sheet.getRange(table.first, table.col.id, last - table.first + 1)
        .createTextFinder(id).matchEntireCell(true).findNext();
      if (match) {
        const saved = table.sheet.getRange(match.getRow(), table.start, 1, table.width).getValues()[0];
        const field = key => saved[table.col[key] - table.start];
        if (isoDate_(field("date"), zone) !== date || paymentCents_(field("amount")) !== amount ||
            field("account") !== account.name || field("category") !== category ||
            field("spendingFor") !== spendingFor || field("description") !== description) {
          throw new Error("This ID belongs to another expense.");
        }
        return { success: true, description, refreshPending: !!properties.getProperty(PENDING_REPORT) };
      }
    }
    const reportPending = properties.getProperty(PENDING_REPORT);
    const row = table.values({ date: asSheetDate_(date, zone), amount: amount / 100, category,
      account: account.name, type: account.type, description, spendingFor, recordedAt: now, id, billId: "" });
    const target = appendTarget_(table, { date: SHEET_FORMATS.date, amount: SHEET_FORMATS.amount, recordedAt: SHEET_FORMATS.timestamp });
    setChoiceValidation_(target.getCell(1, table.col.spendingFor - table.start + 1), [PERSONAL, SOMEONE_ELSE]);
    // Replace any imported rule before writing, even for a backdated personal purchase.
    setChoiceValidation_(target.getCell(1, table.col.category - table.start + 1), choices, true);
    queueTrackerSync_();
    target.setValues([row.map(sheetLiteral_)]);
    try {
      refreshExpenseRows_(layout, settings, account.type === "Credit Card" || reportPending);
      SpreadsheetApp.flush();
      properties.deleteProperty(PENDING_REPORT);
      return { success: true, description };
    } catch (error) {
      Logger.log("Expense saved. Tracker refresh is pending: " + error);
      return { success: true, description, refreshPending: true };
    }
  } catch (error) {
    return { success: false, error: String(error) };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function expenseRows_(layout) {
  const zone = layout.ss.getSpreadsheetTimeZone();
  const dates = new Map();
  return records_(layout.expenses).filter(entry => entry.date).map(entry => {
    const key = entry.date instanceof Date ? entry.date.getTime() : entry.date;
    if (!dates.has(key)) dates.set(key, isoDate_(entry.date, zone));
    return { ...entry, date: dates.get(key), amount: Number(entry.amount),
      recordedAt: entry.recordedAt instanceof Date ? entry.recordedAt.getTime() : 0 };
  });
}

function billRows_(layout) {
  const zone = layout.ss.getSpreadsheetTimeZone();
  return records_(layout.bills).filter(entry => entry.card).map(entry => ({
    ...entry, paidOn: isoDate_(entry.paidOn, zone), amount: Number(entry.amount)
  }));
}

// Credit Card Transactions owns the amounts, payment status and dates used for
// card calculations. All Expenses supplies the original purchases and stores
// their payment links, so a refresh never loses a settlement.
function cardPurchases_(layout) {
  const zone = layout.ss.getSpreadsheetTimeZone();
  const seen = new Set();
  return records_(layout.credit).filter(row => row.id || row.card || row.date || row.amount).map(row => {
    const date = isoDate_(row.date, zone);
    if (!row.card || !validDate_(date) || !validId_(row.id) || seen.has(row.id) ||
        !paymentCents_(row.amount) || (row.billId && !validId_(row.billId))) {
      throw new Error("Check Credit Card Transactions row " + row.row + ". Refresh Card Activity before paying.");
    }
    seen.add(row.id);
    return { ...row, date, amount: Number(row.amount) };
  });
}

function openPurchases_(purchases, card, through = "9999-12-31") {
  return purchases.filter(row => row.card === card && !row.billId && row.date <= through);
}

// Both tables can be sorted independently. Verify the one-to-one link before
// posting a receipt, and never use a card-view row number in All Expenses.
function verifiedCardPurchases_(layout) {
  const expenses = expenseRows_(layout).filter(row => row.type === "Credit Card");
  const sources = new Map(expenses.map(row => [row.id, row]));
  const purchases = cardPurchases_(layout);
  const mismatch = () => new Error("Card activity is out of sync. Use Expenso → Refresh Card Activity and try again.");
  if (sources.size !== expenses.length || purchases.length !== sources.size) throw mismatch();
  for (const purchase of purchases) {
    const source = sources.get(purchase.id);
    if (!source || source.account !== purchase.card || source.date !== purchase.date ||
        paymentCents_(source.amount) !== paymentCents_(purchase.amount) ||
        (source.billId || "") !== (purchase.billId || "")) throw mismatch();
    purchase.expenseRow = source.row;
  }
  return purchases;
}

function purchaseTotal_(purchases) {
  return purchases.reduce((total, row) => {
    const cents = paymentCents_(row.amount);
    if (!validId_(row.id) || !cents) throw new Error("Check the purchase ID and amount in Credit Card Transactions.");
    return total + cents;
  }, 0);
}

function statementDate_(date, day, offset = 0) {
  const [year, month] = date.split("-").map(Number);
  const last = new Date(Date.UTC(year, month + offset, 0)).getUTCDate();
  return new Date(Date.UTC(year, month + offset - 1, Math.min(day, last))).toISOString().slice(0, 10);
}

// Due Cycle is informational. Payment Date limits the purchases we settle.
function dueCycle_(card, paidOn) {
  const statement = statementDate_(paidOn, card.statement_day);
  const closed = statement <= paidOn ? statement : statementDate_(paidOn, card.statement_day, -1);
  return statementDate_(closed, card.due_day, statementDate_(closed, card.due_day) <= closed ? 1 : 0).slice(0, 7);
}

function purchaseFingerprint_(rows) {
  const keys = rows.map(row => row.id + ":" + paymentCents_(row.amount)).sort();
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, keys.join("|")));
}

function getCardSettlementQuote(data) {
  // Finish any queued manual edits or interrupted save before reading a quote.
  try {
    const properties = PropertiesService.getScriptProperties();
    if (properties.getProperty(PENDING_REPORT) || properties.getProperty(PENDING_PAYMENT)) {
      const result = syncTrackerNow_();
      if (!result.success) throw new Error(result.error);
    }
    const ss = getTracker_();
    const layout = { ss, credit: findTable_(ss, TABLES.credit) };
    const date = String(data.date || "");
    const settings = readSettings_(ss).settings;
    const card = settings.cards.find(item => item.name === data.card);
    if (!card) throw new Error("Choose an active credit card.");
    const dateError = trackerDateError_(date, settings, new Date());
    if (dateError) throw new Error(dateError);
    const rows = openPurchases_(cardPurchases_(layout), card.name, date);
    return { success: true, amount: purchaseTotal_(rows) / 100, cycle: dueCycle_(card, date),
      fingerprint: purchaseFingerprint_(rows) };
  } catch (error) {
    return { success: false, error: String(error.message || error) };
  }
}

// The register and purchase links are separate Sheets writes. Store only a
// temporary receipt ID and digest until both writes are flushed under the lock.
function linkPurchases_(layout, rows, id) {
  if (!rows.length) return;
  const table = layout.expenses;
  const addresses = rows.map(row => table.ref("billId", row.expenseRow));
  table.sheet.getRangeList(addresses).setValue(id);
  SpreadsheetApp.flush();
}

function recoverPayment_(layout, properties) {
  const pending = properties.getProperty(PENDING_PAYMENT);
  if (!pending) return;
  const { sheetId, id, fingerprint } = JSON.parse(pending);
  if (sheetId !== layout.ss.getId()) throw new Error("A pending payment belongs to another tracker. Check the spreadsheet binding.");
  const payment = billRows_(layout).find(row => row.id === id);
  if (payment) {
    const purchases = verifiedCardPurchases_(layout);
    const linked = purchases.filter(row => row.billId === id);
    const unlinked = openPurchases_(purchases, payment.card, payment.paidOn);
    const rows = linked.concat(unlinked);
    if (purchaseFingerprint_(rows) !== fingerprint || purchaseTotal_(rows) !== paymentCents_(payment.amount)) {
      throw new Error("Unfinished payment. Check the linked purchases in All Expenses before retrying.");
    }
    linkPurchases_(layout, unlinked, id);
  }
  properties.deleteProperty(PENDING_PAYMENT);
}

function logCreditCardBillPayment(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = getTracker_();
    const layout = ledgerLayout_(ss);
    const properties = PropertiesService.getScriptProperties();
    recoverPayment_(layout, properties);
    const now = new Date();
    const date = String(data.date || "");
    const id = String(data.id || "");
    const amount = paymentCents_(data.amount);
    if (!validId_(id) || !amount) throw new Error("Invalid payment. Reload the card balance.");
    const replay = billRows_(layout).find(row => row.id === id);
    if (replay) {
      if (replay.card !== data.card || replay.bank !== data.account || replay.paidOn !== date ||
          paymentCents_(replay.amount) !== amount) throw new Error("This ID belongs to another payment.");
      return { success: true, paidOn: date, refreshPending: !!properties.getProperty(PENDING_REPORT) };
    }
    const config = readSettings_(ss);
    const { settings } = config;
    const zone = alignTrackerClock_(ss, settings);
    const dateError = trackerDateError_(date, settings, now);
    if (dateError) throw new Error(dateError);
    const card = settings.cards.find(item => item.name === data.card);
    if (!card || !settings.accounts.some(item => item.name === data.account && item.type === "Bank Account")) {
      throw new Error("Choose an active credit card and the bank used to pay it.");
    }
    const purchases = openPurchases_(verifiedCardPurchases_(layout), card.name, date);
    const fingerprint = purchaseFingerprint_(purchases);
    if (amount !== purchaseTotal_(purchases) || data.fingerprint !== fingerprint) {
      return { success: false, refreshQuote: true, error: "The purchases changed. Check the new full balance before recording." };
    }
    const table = layout.bills;
    const row = table.values({ cycle: dueCycle_(card, date), card: card.name, paidOn: asSheetDate_(date, zone),
      amount: amount / 100, bank: data.account, recordedAt: now, id });
    const target = appendTarget_(table, { cycle: SHEET_FORMATS.text, card: SHEET_FORMATS.text, paidOn: SHEET_FORMATS.date,
      amount: SHEET_FORMATS.amount, recordedAt: SHEET_FORMATS.timestamp });
    setBillValidation_(table, config, target.getRow(), 1);
    const alreadyPending = properties.getProperty(PENDING_REPORT);
    queueTrackerSync_();
    properties.setProperty(PENDING_PAYMENT, JSON.stringify({ sheetId: ss.getId(), id, fingerprint }));
    target.setValues([row.map(sheetLiteral_)]);
    SpreadsheetApp.flush();
    linkPurchases_(layout, purchases, id);
    properties.deleteProperty(PENDING_PAYMENT);
    // The payment ID flows through Credit Card Transactions to Credit Summary.
    if (!alreadyPending) properties.deleteProperty(PENDING_REPORT);
    return { success: true, paidOn: date, refreshPending: !!alreadyPending };
  } catch (error) {
    return { success: false, error: String(error.message || error) };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function sourceColumn_(table, key) {
  const column = "$" + table.ref(key);
  return "'" + table.name.replace(/'/g, "''") + "'!" + column + ":" + column;
}

function creditViewRow_(layout, charge, row) {
  const { expenses, credit, bills } = layout;
  const match = "MATCH($" + credit.ref("id", row) + "," + sourceColumn_(expenses, "id") + ",0)";
  // Use the stable transaction ID even when the ledgers have different orders.
  // Preserve numeric dates and amounts. Blank text fields must never show zero.
  const source = key => '=INDEX(' + sourceColumn_(expenses, key) + ',' + match + ')' +
    (key === "amount" || key === "date" ? "" : '&""');
  const link = "$" + credit.ref("billId", row);
  const bank = '=IF(' + link + '="","Not Paid Yet",IFERROR(INDEX(' + sourceColumn_(bills, "bank") +
    ',MATCH(' + link + ',' + sourceColumn_(bills, "id") + ',0)),"Check Payment ID"))';
  return credit.values({ date: source("date"), card: source("account"),
    category: source("category"), description: source("description"),
    amount: source("amount"), spendingFor: source("spendingFor"), bank, id: charge.id, billId: source("billId") });
}

function refreshCardTransactions_(layout, expenses) {
  const table = layout.credit;
  const seen = new Set();
  const rows = expenses.filter(row => row.type === "Credit Card")
    .sort((a, b) => b.date.localeCompare(a.date) || b.recordedAt - a.recordedAt)
    .map((charge, index) => {
      if (!validId_(charge.id) || seen.has(charge.id)) {
        throw new Error("Check the credit purchase ID in All Expenses row " + charge.row + ".");
      }
      seen.add(charge.id);
      return creditViewRow_(layout, charge, table.first + index);
    });
  const last = table.sheet.getLastRow();
  if (rows.length) {
    const body = styleTableRows_(table, table.first, rows.length);
    setRecordNumberFormats_(table, body, { date: SHEET_FORMATS.date, amount: SHEET_FORMATS.amount });
    table.sheet.getRange(table.first, table.col.bank, rows.length).setHorizontalAlignment("center");
    body.setValues(rows);
  }
  const end = table.first + rows.length;
  if (last >= end) table.sheet.getRange(end, table.start, last - end + 1, table.width).clearContent();
}

function syncRecentChanges_() {
  return refreshTrackerChanges_(false);
}

function syncTrackerNow_() {
  return refreshTrackerChanges_(true);
}

function refreshTrackerChanges_(force) {
  const properties = PropertiesService.getScriptProperties();
  if (!force && !properties.getProperty(PENDING_REPORT)) {
    return { success: true, skipped: true };
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = getTracker_();
    const layout = ledgerLayout_(ss);
    recoverPayment_(layout, properties);
    queueTrackerSync_();
    const config = readSettings_(ss);
    alignTrackerClock_(ss, config.settings);
    const summary = summaryLayout_(ss);
    refreshExpenseRows_(layout, config.settings, true);
    rebuildSummary_(layout, config, summary);
    updateAccountRanges_(ss, config);
    setBillValidation_(layout.bills, config);
    invalidateStartupSettings_();
    SpreadsheetApp.flush();
    properties.deleteProperty(PENDING_REPORT);
    return { success: true };
  } catch (error) {
    Logger.log("Tracker refresh is pending: " + error);
    return { success: false, error: String(error) };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

// An old trigger can still call this name until setup retires it.
function syncDailyTransactionsToDriveVault_() {
  return { skipped: true };
}

function cardBalanceFormula_(credit, name, someoneElse = false) {
  const src = key => sourceColumn_(credit, key);
  const card = '"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(' + name + ',"~","~~"),"*","~*"),"?","~?")';
  const owner = someoneElse ? ',' + src("spendingFor") + ',"' + SOMEONE_ELSE + '"' : "";
  return '=IF(' + name + '="","",ROUND(SUMIFS(' + src("amount") + ',' + src("card") + ',' + card + ',' +
    src("billId") + ',""' + owner + '),2))';
}

function nextBillPaymentFormula_(balance, day, strategy, cutoff) {
  // Five days before the due date, plus an optional second date 15 days earlier.
  const nextDate = lead => {
    const start = cutoff + "+" + lead;
    const dueDate = offset => "EOMONTH(" + start + "," + (offset - 1) + ")+MIN(" + day +
      ",DAY(EOMONTH(" + start + "," + offset + ")))";
    const current = dueDate(0);
    return "IF(" + current + ">=" + start + "," + current + "," + dueDate(1) + ")-" + lead;
  };
  const main = nextDate(5);
  return '=IF(OR(' + balance + '<=0,COUNT(' + day + ')=0,' + day + '<1,' + day + '>31,MOD(N(' + day +
    '),1)<>0),"",IF(' + strategy + '="' + PAYMENT_STRATEGIES.two_part + '",MIN(' + main + ',' + nextDate(20) + '),' + main + '))';
}

function summaryRow_(credit, summary, account, row, cutoffRef) {
  const source = key => SETTINGS.name + "!" + account.group.ref(key, account.row);
  const cell = key => summary.ref(key, row);
  const name = "$" + cell("name");
  const limit = cell("limit");
  const balance = cell("outstanding");
  const usage = cell("usage");
  const whenPresent = expression => '=IF(' + name + '="","",' + expression + ')';
  return summary.values({
    name: '=IF(' + source("name") + '="","",' + source("name") + ')',
    limit: whenPresent(source("limit")),
    outstanding: cardBalanceFormula_(credit, name),
    available: whenPresent(limit + "-" + balance),
    usage: whenPresent('IFERROR(MAX(0,' + balance + ')/' + limit + ',"n.a.")'),
    status: whenPresent('IF(' + limit + '<=0,"Check limit",IF(' + balance + '<=0,"No spends",IF(' +
      usage + '<=0.15,"Optimal (≤15%)",IF(' + usage + '<=0.30,"Caution (15–30%)","High risk (>30%)"))))'),
    threshold: whenPresent(limit + "*0.30"),
    target: whenPresent(limit + "*0.15"),
    next: nextBillPaymentFormula_(balance, source("due"), cell("strategy"), SETTINGS.name + "!" + cutoffRef),
    strategy: whenPresent(source("strategy")),
    personal: whenPresent("ROUND(" + balance + "-" + cell("others") + ",2)"),
    others: cardBalanceFormula_(credit, name, true),
    bar: '=IF(OR(' + name + '="",' + usage + '<=0),"",REPT("█",MAX(1,ROUND(MIN(1,' + usage + ')*12,0))))'
  });
}

function summaryLayout_(ss) {
  const table = findTable_(ss, TABLES.summary);
  const total = records_(table).find(item => label_(item.name) === "portfolio total");
  if (!total) throw new Error('Check the Portfolio Total row in Credit Summary.');
  return { table, totalRow: total.row };
}

// The summary is a view. Product details are only entered on Settings.
// Rebuild on account changes or an explicit refresh, never on each purchase.
function rebuildSummary_(layout, config, summary) {
  const { table, totalRow } = summary;
  const { sheet, first, width, start } = table;
  const cards = config.roster.filter(entry => entry.card && !entry.archived);
  const total = first + cards.length + 1;
  if (total > totalRow) sheet.insertRowsBefore(Math.max(first, totalRow - 1), total - totalRow);
  const formats = { limit: SHEET_FORMATS.amount, outstanding: SHEET_FORMATS.amount, available: SHEET_FORMATS.amount,
    usage: SHEET_FORMATS.percent, threshold: SHEET_FORMATS.amount, target: SHEET_FORMATS.amount,
    personal: SHEET_FORMATS.amount, others: SHEET_FORMATS.amount };
  if (cards.length) {
    const body = styleTableRows_(table, first, cards.length);
    setRecordNumberFormats_(table, body, { ...formats, next: SHEET_FORMATS.date });
    body.setValues(cards.map((entry, i) => summaryRow_(layout.credit, table, entry, first + i, config.cutoffRef)));
  }
  if (total < totalRow) {
    sheet.getRange(totalRow, start, 1, width).copyFormatToRange(sheet, start, start + width - 1, total, total);
    sheet.getRange(total + 1, start, totalRow - total, width).clearContent().setBackground(TABLE_BODY_FILLS[0]);
  }
  const gap = sheet.getRange(total - 1, start, 1, width);
  gap.clearContent().setBackground(TABLE_BODY_FILLS[0]);
  const footer = sheet.getRange(total, start, 1, width);
  const sums = { name: "Portfolio Total", usage: '=IFERROR(' + table.ref("outstanding", total) + '/' +
    table.ref("limit", total) + ',"n.a.")' };
  for (const key of Object.keys(formats)) {
    if (key !== "usage") sums[key] = cards.length ? "=SUM(" + table.ref(key, first) + ":" + table.ref(key, total - 2) + ")" : "=0";
  }
  setRecordNumberFormats_(table, footer, formats);
  footer.setValues([table.keys.map(key => sums[key] || "")]);
  sheet.setRowHeightsForced(total, 1, sheet.getRowHeight(first));
  // A moved total must also feed the summary banner.
  if (table.banner) {
    const text = (key, format = "₹#,##0.00") => 'TEXT(' + table.ref(key, total) + ',"' + format + '")';
    sheet.getRange(table.banner, start).setFormula('="Outstanding    "&' + text("outstanding") +
      '&"      •      Available    "&' + text("available") + '&"      •      Utilization    "&' +
      text("usage", "0.00%") + '&"      •      Others    "&' + text("others"));
  }
}

function isCashAccount_(name) {
  return String(name).replace(/^[^a-z]+/i, "").trim().toLowerCase() === "cash";
}

function accountNameKey_(name) {
  return label_(name.replace(/^[💳🏦📱💵]\s*/u, ""));
}

function accountSlot_(config, group) {
  const { rows, last, sheet } = config;
  for (let row = group.first; row <= last; row++) {
    if (group.keys.every(key => rows[row - 1][group.col[key] - 1] === "")) return row;
  }
  // Only shift the visible settings grid. Inserting an entire sheet row would
  // displace the row-indexed transaction and chart formulas to its right.
  const separator = sheet.getRange(last + 1, 1, 1, SETTINGS.width);
  if (rows[last].some(value => value !== "")) throw new Error("Restore the blank row below the accounts in Settings.");
  // Cell insertion leaves row heights in place. Restore only the transitions
  // (spacers, headings and wrapped notes), and only when a table has to grow.
  const heights = [];
  for (let r = last + 1; r <= rows.length; r++) heights.push(sheet.getRowHeight(r));
  separator.insertCells(SpreadsheetApp.Dimension.ROWS);
  heights.forEach((height, i) => {
    if (height !== heights[i + 1]) sheet.setRowHeightsForced(last + 2 + i, 1, height);
  });
  return last + 1;
}

// Keep historical names valid on receipts, even if archived in the app.
function accountNamesRange_(config, group) {
  const end = config.roster.filter(entry => entry.group === group)
    .reduce((last, entry) => Math.max(last, entry.row), group.first);
  return config.sheet.getRange(group.first, group.col.name, end - group.first + 1, 1);
}

function updateAccountRanges_(ss, config) {
  const named = ss.getNamedRanges();
  for (const group of config.products) {
    if (!group.range) continue;
    const target = accountNamesRange_(config, group);
    const existing = named.find(item => item.getName() === group.range);
    if (existing) existing.setRange(target);
    else ss.setNamedRange(group.range, target);
  }
}

// Match the workbook's payment-date rule. A stored receipt can be one day
// ahead of the sheet clock just after midnight. New submissions still pass
// trackerDateError_ in the configured time zone before a receipt is written.
function billDateValidationFormula_(table, yearRef, row) {
  const date = table.ref("paidOn", row);
  const id = "$" + table.ref("id", row);
  const recorded = "$" + table.ref("recordedAt", row);
  const year = `INDIRECT("${SETTINGS.name}!${yearRef}")`;
  const savedAtMidnight = `AND(${id}<>"",COUNT(${recorded})=1,INT(${recorded})=TODAY(),${date}=TODAY()+1)`;
  return `=OR(${date}="",AND(COUNT(${date})=1,${date}=INT(${date}),YEAR(${date})=${year},OR(${date}<=TODAY(),${savedAtMidnight})))`;
}

// Use native Sheets ranges after conversion. Imported Excel validation can
// treat a named range as a literal option or lose its workbook-year reference.
function setBillValidation_(table, config, first = table.first, count = table.sheet.getMaxRows() - first + 1) {
  if (count < 1) return;
  const validDate = billDateValidationFormula_(table, config.yearRef, first);
  const rules = { paidOn: SpreadsheetApp.newDataValidation().requireFormulaSatisfied(validDate) };
  for (const [key, type] of [["card", "Credit Card"], ["bank", "Bank Account"]]) {
    const group = config.products.find(item => item.type === type);
    rules[key] = SpreadsheetApp.newDataValidation().requireValueInRange(accountNamesRange_(config, group), true);
  }
  for (const [key, rule] of Object.entries(rules)) {
    try {
      table.sheet.getRange(first, table.col[key], count).setDataValidation(rule.setAllowInvalid(false).build());
    } catch (error) {
      if (!isTypedColumnError_(error)) throw error;
    }
  }
}

function writeAccount_(config, group, entry, name, card) {
  const sameTable = entry?.group === group;
  const row = sameTable ? entry.row : accountSlot_(config, group);
  const target = styleTableRows_(group, row, 1);
  const record = { name: sheetLiteral_(name), type: group.type };
  if (card) {
    Object.assign(record, { limit: card.credit_limit, statement: card.statement_day, due: card.due_day,
      strategy: PAYMENT_STRATEGIES[card.preferred_strategy] });
    setRecordNumberFormats_(group, target, { limit: SHEET_FORMATS.amount, statement: "0", due: "0" });
    setChoiceValidation_(target.getCell(1, group.col.strategy - group.start + 1), Object.values(PAYMENT_STRATEGIES));
  }
  target.setValues([group.values(record)]);
  if (entry && (!sameTable || entry.archived)) {
    const note = entry.note.split("\n").filter(line => line !== ACCOUNT_ARCHIVE_NOTE).join("\n");
    config.sheet.getRange(row, group.col.name).setNote(note);
    if (!sameTable) {
      // Moving a wallet between groups keeps the original name in historical transactions.
      const old = config.sheet.getRange(entry.row, entry.group.start, 1, entry.group.width);
      old.clearContent();
      config.sheet.getRange(entry.row, entry.group.col.name).setNote("");
    }
  }
}

function saveAccountSetting(change) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = getTracker_();
    const layout = ledgerLayout_(ss);
    recoverPayment_(layout, PropertiesService.getScriptProperties());
    const config = readSettings_(ss);
    const input = String(change.name || "").trim();
    const key = accountNameKey_(input);
    if (!key || input.length > 80 || isCashAccount_(input) || key === "portfolio total") {
      throw new Error("Enter a valid account name.");
    }
    if (!["add", "edit", "archive"].includes(change.action)) throw new Error("Unknown account action.");
    const entry = config.roster.find(account => label_(account.name) === label_(input));
    if (change.action === "add") {
      if (config.roster.some(item => accountNameKey_(item.name) === key && (!item.archived || item !== entry))) {
        throw new Error("An account with this name already exists.");
      }
    } else if (!entry || entry.archived) throw new Error("Choose an active payment account.");
    const name = entry?.name || input;
    const type = change.action === "archive" ? entry.type : change.card ? "Credit Card" : change.kind;
    const group = config.products.find(item => item.type === type);
    const isCard = type === "Credit Card";
    if (!group || (entry && !!entry.card !== isCard)) throw new Error("Choose a matching payment account type.");
    const summary = isCard ? summaryLayout_(ss) : null;
    if (change.action === "archive") {
      if (isCard && openPurchases_(verifiedCardPurchases_(layout), name).length) {
        throw new Error("Pay the outstanding balance before archiving this card.");
      }
      config.sheet.getRange(entry.row, entry.group.col.name)
        .setNote([entry.note, ACCOUNT_ARCHIVE_NOTE].filter(Boolean).join("\n"));
    } else {
      const details = change.card;
      const card = isCard ? cardDetails_(name, details?.credit_limit, details?.statement_day,
        details?.due_day, details?.preferred_strategy) : null;
      writeAccount_(config, group, entry, name, card);
    }
    SpreadsheetApp.flush();
    invalidateStartupSettings_();
    const updated = readSettings_(ss);
    try {
      updateAccountRanges_(ss, updated);
      setBillValidation_(layout.bills, updated);
      if (summary) rebuildSummary_(layout, updated, summary);
      SpreadsheetApp.flush();
    } catch (error) {
      // Settings already contains the change. Retrying an Add would duplicate it.
      Logger.log("Account saved. Tracker refresh is pending: " + error);
      queueTrackerSync_();
      return { ...updated.settings, refreshPending: true };
    }
    return updated.settings;
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function choiceRule_(choices) {
  return SpreadsheetApp.newDataValidation().requireValueInList(choices, true).setAllowInvalid(false).build();
}

function setChoiceValidation_(cell, choices, replace = false) {
  if (!replace && cell.getDataValidation()) return;
  try {
    cell.setDataValidation(choiceRule_(choices));
    SpreadsheetApp.flush();
  } catch (error) {
    // A native Google Sheets table can own the dropdown at the column level.
    if (!isTypedColumnError_(error)) throw error;
  }
}

function isTypedColumnError_(error) {
  return String(error).includes("This operation is not allowed on cells in typed columns");
}

function onEdit(event) {
  const name = event?.range?.getSheet().getName();
  if (name === SETTINGS.name) invalidateStartupSettings_();
  if (name === TABLES.expenses.name || name === TABLES.bills.name) queueTrackerSync_();
}

function uiIcon_(name, size = "") {
  return `<svg class="ui-icon ${size}" aria-hidden="true" focusable="false"><use href="#expenso-icon-${name}"></use></svg>`;
}

function uiIconSymbols_() {
  const icons = {
    cash: '<rect x="2" y="4.5" width="20" height="12" rx="2.5" fill="currentColor" fill-opacity=".16"/><circle cx="12" cy="10.5" r="2.8"/><path d="M5.5 10.5h.1m12.8 0h.1M5 20h14"/>',
    card: '<rect x="2" y="4" width="20" height="16" rx="3.5" fill="currentColor" fill-opacity=".14"/><path fill="currentColor" stroke="none" d="M2 8h20v3H2z"/><path d="M6 15.5h4"/><g fill="currentColor" stroke="none"><circle cx="15" cy="15.5" r="1.8" opacity=".6"/><circle cx="17.5" cy="15.5" r="1.8"/></g>',
    bank: '<path d="M2 8.5 12 3l10 5.5v1H2z" fill="currentColor" fill-opacity=".24"/><path d="M5 12v5m4.7-5v5m4.6-5v5m4.7-5v5M3 20h18"/><circle cx="12" cy="6.7" r="1" fill="currentColor" stroke="none"/>',
    wallet: '<path d="M3 8V7a2.5 2.5 0 0 1 2-2.5L16 2.8A2 2 0 0 1 18.3 5v2"/><rect x="3" y="7" width="18" height="14" rx="3" fill="currentColor" fill-opacity=".16"/><path d="M21 11.5h-5a2.5 2.5 0 0 0 0 5h5zM16.5 14h.1"/>',
    'rupee-receipt': '<path d="M6.5 3h11A1.5 1.5 0 0 1 19 4.5V21l-3.5-2-3.5 2-3.5-2L5 21V4.5A1.5 1.5 0 0 1 6.5 3Z"/><path d="M9 8h6m-6 3h6m-6-3h2a2.5 2.5 0 0 1 0 5H9l4 3"/>',
    calendar: '<rect x="3" y="5" width="18" height="16" rx="3"/><path d="M8 3v4m8-4v4M3 10h18m-13 5h2m4 0h2"/>',
    receipt: '<path d="M6 3h12v18l-3-2-3 2-3-2-3 2V3Zm3 5h6m-6 4h6m-6 4h3"/>',
    plus: '<path d="M12 5v14M5 12h14"/>',
    close: '<path d="m6 6 12 12M18 6 6 18"/>',
    check: '<path d="m5 12 4 4L19 6"/>',
    warning: '<path d="M10.3 4.7a2 2 0 0 1 3.4 0l7.3 12.4a2 2 0 0 1-1.7 3H4.7a2 2 0 0 1-1.7-3l7.3-12.4ZM12 9v4m0 3.3h.01"/>',
    loader: '<path d="M21 12a9 9 0 1 1-9-9"/>',
    chevron: '<path d="m6 9 6 6 6-6"/>',
    home: '<path d="m3 10 9-7 9 7m-2-1v10a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V9m5 12v-6h4v6"/>',
    users: '<circle cx="9" cy="8" r="3"/><path d="M3 20v-2a4 4 0 0 1 4-4h4a4 4 0 0 1 4 4v2m2-15a3 3 0 0 1 0 6m1 3a4 4 0 0 1 3 4v2"/>',
    bolt: '<path d="m13 2-9 12h7l-1 8 10-12h-7l1-8Z"/>',
    plane: '<path d="M12 3v18m-3 0 3-2 3 2M4 13l8-5 8 5m-16 0v2l8-3 8 3v-2"/>',
    dining: '<path d="M5 3v5a3 3 0 0 0 6 0V3M8 3v18m11 0V3c-2 0-4 4-4 7v3h4"/>',
    shopping: '<path d="M5 8h14l1 12H4L5 8Z"/><path d="M9 9V6a3 3 0 0 1 6 0v3"/>',
    gift: '<rect x="3" y="7" width="18" height="4.5" rx="1.5"/><path d="M5 11.5V19a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-7.5M12 7v13M12 7H9.5a2.25 2.25 0 1 1 0-4.5C11 2.5 12 5 12 7Zm0 0h2.5a2.25 2.25 0 1 0 0-4.5C13 2.5 12 5 12 7Z"/>',
    chart: '<path d="M4 4v16h16M8 15l4-4 3 2 5-6m-4 0h4v4"/>',
    box: '<path d="m12 3 8 4.5v9L12 21l-8-4.5v-9L12 3Zm0 9 8-4.5M4 7.5l8 4.5v9m-4-15.8 8 4.5"/>',
    cart: '<path d="M3 4h2l2.4 10h10.8l2-7H6m2 10h11"/><circle cx="9" cy="20" r="1"/><circle cx="17" cy="20" r="1"/>',
    car: '<path d="m4 11 2-5h12l2 5m-16 0h16a1 1 0 0 1 1 1v5H3v-5a1 1 0 0 1 1-1Zm1 6v2m14-2v2M7 14h.01M17 14h.01"/>',
    tag: '<path d="M3 4h7l10 10a2 2 0 0 1 0 2.8l-3.2 3.2a2 2 0 0 1-2.8 0L3 9V4Z"/><path d="M7 7h.01"/>',
    edit: '<path d="M13 5H5a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-8"/><path d="m16 5 3 3M8 16l1-4 8-8a2 2 0 0 1 3 3l-8 8-4 1Z"/>',
    trash: '<path d="M4 7h16m-14 0 1 14h10l1-14m-9 0V4h6v3m-5 4v6m4-6v6"/>'
  };
  const symbols = Object.entries(icons).map(([name, shape]) =>
    `<symbol id="expenso-icon-${name}" viewBox="0 0 24 24">${shape}</symbol>`).join("");
  return `<svg class="ui-icon-symbols" xmlns="http://www.w3.org/2000/svg" aria-hidden="true" width="0" height="0"><defs>${symbols}</defs></svg>`;
}

function cardStrategyPicker_(id) {
  const choices = Object.entries(PAYMENT_STRATEGIES).map(([value, label]) => `
    <button type="button" class="card-strategy-option" data-strategy="${value}"
      aria-pressed="${value === 'two_part'}" onclick="chooseCardStrategy('${id}', this.dataset.strategy)">
      <span>${label}</span><span class="card-strategy-check">${uiIcon_("check", "ui-icon-sm")}</span>
    </button>`).join("");
  return `
    <span id="${id}Label" class="account-field-label">Payment Strategy</span>
    <details class="card-strategy-picker">
      <summary class="card-strategy-select" aria-labelledby="${id}Label ${id}Selection">
        <span id="${id}Selection">${PAYMENT_STRATEGIES.two_part}</span>
      </summary>
      <input type="hidden" id="${id}" value="two_part">
      <div class="card-strategy-options" role="group" aria-labelledby="${id}Label">${choices}</div>
    </details>`.trim();
}

function accountCardFields_(prefix) {
  const limit = prefix + "CardLimitInput";
  const statement = prefix + "CardStmtDayInput";
  const due = prefix + "CardDueDayInput";
  return `
    <label class="account-field-label" for="${limit}">Credit Limit (₹)
      <input class="account-field" type="number" id="${limit}" min="0.01" step="0.01" placeholder="50000" required>
    </label>
    <div class="account-field-row">
      <label class="account-field-label" for="${statement}">Statement Day
        <input class="account-field" type="number" id="${statement}" min="1" max="31" placeholder="15" required>
      </label>
      <label class="account-field-label" for="${due}">Due Day
        <input class="account-field" type="number" id="${due}" min="1" max="31" placeholder="5" required>
      </label>
    </div>
    ${cardStrategyPicker_(prefix + "CardStrategy")}`;
}

function accountPicker_(id, label, placeholder, onChange) {
  return `
    <div class="account-field-label">
      <span id="${id}Label">${label}</span>
      <details id="${id}Picker" class="card-strategy-picker account-picker" onkeydown="navigateAccountChoices(event)">
        <summary class="card-strategy-select account-picker-trigger" aria-labelledby="${id}Label ${id}Text"
          onclick="if (this.getAttribute('aria-disabled') === 'true') event.preventDefault()">
          <span id="${id}Text" data-placeholder="${placeholder}">${placeholder}</span>
        </summary>
        <input type="hidden" id="${id}" onchange="${onChange}">
        <div class="card-strategy-options account-picker-options" role="group" aria-labelledby="${id}Label"></div>
      </details>
    </div>`;
}

function calendarGridHtml_(id, label) {
  return `<div id="${id}" role="group" aria-label="${label}" class="bg-[#131c2e] border border-slate-700/60 rounded-xl p-3 shadow-inner">
    <div class="flex items-center justify-between mb-2.5 px-1">
      <button type="button" data-month-step="-1" aria-label="Previous month" class="calendar-nav"></button>
      <span data-month-title class="text-xs font-black uppercase tracking-wider text-white"></span>
      <button type="button" data-month-step="1" aria-label="Next month" class="calendar-nav"></button>
    </div>
    <div class="grid grid-cols-7 gap-1 text-center text-[10px] font-black uppercase tracking-wider text-slate-400 mb-1" aria-hidden="true">
      <span class="text-rose-400">Su</span><span>Mo</span><span>Tu</span><span>We</span><span>Th</span><span>Fr</span><span class="text-emerald-400">Sa</span>
    </div>
    <div class="grid grid-cols-7 gap-1 text-center" data-calendar-days></div>
  </div>`;
}

function getFintechAppHtml_(iconUrl = DEFAULT_EXPENSO_ICON_URL, startup = null) {
  const icon = iconUrl.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
  const initialSettings = JSON.stringify(startup).replace(/</g, "\\u003c");
  return `
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
  <title>Expenso — The Expense Tracker</title>
  <link rel="icon" type="image/png" href="${icon}">
  <link rel="apple-touch-icon" href="${icon}">
  <style id="expenso-utility-styles">
    /* BEGIN GENERATED TAILWIND CSS */
*, ::before, ::after {
  --tw-border-spacing-x: 0;
  --tw-border-spacing-y: 0;
  --tw-translate-x: 0;
  --tw-translate-y: 0;
  --tw-rotate: 0;
  --tw-skew-x: 0;
  --tw-skew-y: 0;
  --tw-scale-x: 1;
  --tw-scale-y: 1;
  --tw-pan-x:  ;
  --tw-pan-y:  ;
  --tw-pinch-zoom:  ;
  --tw-scroll-snap-strictness: proximity;
  --tw-gradient-from-position:  ;
  --tw-gradient-via-position:  ;
  --tw-gradient-to-position:  ;
  --tw-ordinal:  ;
  --tw-slashed-zero:  ;
  --tw-numeric-figure:  ;
  --tw-numeric-spacing:  ;
  --tw-numeric-fraction:  ;
  --tw-ring-inset:  ;
  --tw-ring-offset-width: 0px;
  --tw-ring-offset-color: #fff;
  --tw-ring-color: rgb(59 130 246 / 0.5);
  --tw-ring-offset-shadow: 0 0 #0000;
  --tw-ring-shadow: 0 0 #0000;
  --tw-shadow: 0 0 #0000;
  --tw-shadow-colored: 0 0 #0000;
  --tw-blur:  ;
  --tw-brightness:  ;
  --tw-contrast:  ;
  --tw-grayscale:  ;
  --tw-hue-rotate:  ;
  --tw-invert:  ;
  --tw-saturate:  ;
  --tw-sepia:  ;
  --tw-drop-shadow:  ;
  --tw-backdrop-blur:  ;
  --tw-backdrop-brightness:  ;
  --tw-backdrop-contrast:  ;
  --tw-backdrop-grayscale:  ;
  --tw-backdrop-hue-rotate:  ;
  --tw-backdrop-invert:  ;
  --tw-backdrop-opacity:  ;
  --tw-backdrop-saturate:  ;
  --tw-backdrop-sepia:  ;
  --tw-contain-size:  ;
  --tw-contain-layout:  ;
  --tw-contain-paint:  ;
  --tw-contain-style:  ;
}

::backdrop {
  --tw-border-spacing-x: 0;
  --tw-border-spacing-y: 0;
  --tw-translate-x: 0;
  --tw-translate-y: 0;
  --tw-rotate: 0;
  --tw-skew-x: 0;
  --tw-skew-y: 0;
  --tw-scale-x: 1;
  --tw-scale-y: 1;
  --tw-pan-x:  ;
  --tw-pan-y:  ;
  --tw-pinch-zoom:  ;
  --tw-scroll-snap-strictness: proximity;
  --tw-gradient-from-position:  ;
  --tw-gradient-via-position:  ;
  --tw-gradient-to-position:  ;
  --tw-ordinal:  ;
  --tw-slashed-zero:  ;
  --tw-numeric-figure:  ;
  --tw-numeric-spacing:  ;
  --tw-numeric-fraction:  ;
  --tw-ring-inset:  ;
  --tw-ring-offset-width: 0px;
  --tw-ring-offset-color: #fff;
  --tw-ring-color: rgb(59 130 246 / 0.5);
  --tw-ring-offset-shadow: 0 0 #0000;
  --tw-ring-shadow: 0 0 #0000;
  --tw-shadow: 0 0 #0000;
  --tw-shadow-colored: 0 0 #0000;
  --tw-blur:  ;
  --tw-brightness:  ;
  --tw-contrast:  ;
  --tw-grayscale:  ;
  --tw-hue-rotate:  ;
  --tw-invert:  ;
  --tw-saturate:  ;
  --tw-sepia:  ;
  --tw-drop-shadow:  ;
  --tw-backdrop-blur:  ;
  --tw-backdrop-brightness:  ;
  --tw-backdrop-contrast:  ;
  --tw-backdrop-grayscale:  ;
  --tw-backdrop-hue-rotate:  ;
  --tw-backdrop-invert:  ;
  --tw-backdrop-opacity:  ;
  --tw-backdrop-saturate:  ;
  --tw-backdrop-sepia:  ;
  --tw-contain-size:  ;
  --tw-contain-layout:  ;
  --tw-contain-paint:  ;
  --tw-contain-style:  ;
}/*
! tailwindcss v3.4.17 | MIT License | https://tailwindcss.com
*//*
1. Prevent padding and border from affecting element width. (https://github.com/mozdevs/cssremedy/issues/4)
2. Allow adding a border to an element by just adding a border-width. (https://github.com/tailwindcss/tailwindcss/pull/116)
*/

*,
::before,
::after {
  box-sizing: border-box; /* 1 */
  border-width: 0; /* 2 */
  border-style: solid; /* 2 */
  border-color: #e5e7eb; /* 2 */
}

::before,
::after {
  --tw-content: '';
}

/*
1. Use a consistent sensible line-height in all browsers.
2. Prevent adjustments of font size after orientation changes in iOS.
3. Use a more readable tab size.
4. Use the user's configured \`sans\` font-family by default.
5. Use the user's configured \`sans\` font-feature-settings by default.
6. Use the user's configured \`sans\` font-variation-settings by default.
7. Disable tap highlights on iOS
*/

html,
:host {
  line-height: 1.5; /* 1 */
  -webkit-text-size-adjust: 100%; /* 2 */
  -moz-tab-size: 4; /* 3 */
  tab-size: 4; /* 3 */
  font-family: ui-sans-serif, system-ui, sans-serif, "Apple Color Emoji", "Segoe UI Emoji", "Segoe UI Symbol", "Noto Color Emoji"; /* 4 */
  font-feature-settings: normal; /* 5 */
  font-variation-settings: normal; /* 6 */
  -webkit-tap-highlight-color: transparent; /* 7 */
}

/*
1. Remove the margin in all browsers.
2. Inherit line-height from \`html\` so users can set them as a class directly on the \`html\` element.
*/

body {
  margin: 0; /* 1 */
  line-height: inherit; /* 2 */
}

/*
1. Add the correct height in Firefox.
2. Correct the inheritance of border color in Firefox. (https://bugzilla.mozilla.org/show_bug.cgi?id=190655)
3. Ensure horizontal rules are visible by default.
*/

hr {
  height: 0; /* 1 */
  color: inherit; /* 2 */
  border-top-width: 1px; /* 3 */
}

/*
Add the correct text decoration in Chrome, Edge, and Safari.
*/

abbr:where([title]) {
  text-decoration: underline dotted;
}

/*
Remove the default font size and weight for headings.
*/

h1,
h2,
h3,
h4,
h5,
h6 {
  font-size: inherit;
  font-weight: inherit;
}

/*
Reset links to optimize for opt-in styling instead of opt-out.
*/

a {
  color: inherit;
  text-decoration: inherit;
}

/*
Add the correct font weight in Edge and Safari.
*/

b,
strong {
  font-weight: bolder;
}

/*
1. Use the user's configured \`mono\` font-family by default.
2. Use the user's configured \`mono\` font-feature-settings by default.
3. Use the user's configured \`mono\` font-variation-settings by default.
4. Correct the odd \`em\` font sizing in all browsers.
*/

code,
kbd,
samp,
pre {
  font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", "Courier New", monospace; /* 1 */
  font-feature-settings: normal; /* 2 */
  font-variation-settings: normal; /* 3 */
  font-size: 1em; /* 4 */
}

/*
Add the correct font size in all browsers.
*/

small {
  font-size: 80%;
}

/*
Prevent \`sub\` and \`sup\` elements from affecting the line height in all browsers.
*/

sub,
sup {
  font-size: 75%;
  line-height: 0;
  position: relative;
  vertical-align: baseline;
}

sub {
  bottom: -0.25em;
}

sup {
  top: -0.5em;
}

/*
1. Remove text indentation from table contents in Chrome and Safari. (https://bugs.chromium.org/p/chromium/issues/detail?id=999088, https://bugs.webkit.org/show_bug.cgi?id=201297)
2. Correct table border color inheritance in all Chrome and Safari. (https://bugs.chromium.org/p/chromium/issues/detail?id=935729, https://bugs.webkit.org/show_bug.cgi?id=195016)
3. Remove gaps between table borders by default.
*/

table {
  text-indent: 0; /* 1 */
  border-color: inherit; /* 2 */
  border-collapse: collapse; /* 3 */
}

/*
1. Change the font styles in all browsers.
2. Remove the margin in Firefox and Safari.
3. Remove default padding in all browsers.
*/

button,
input,
optgroup,
select,
textarea {
  font-family: inherit; /* 1 */
  font-feature-settings: inherit; /* 1 */
  font-variation-settings: inherit; /* 1 */
  font-size: 100%; /* 1 */
  font-weight: inherit; /* 1 */
  line-height: inherit; /* 1 */
  letter-spacing: inherit; /* 1 */
  color: inherit; /* 1 */
  margin: 0; /* 2 */
  padding: 0; /* 3 */
}

/*
Remove the inheritance of text transform in Edge and Firefox.
*/

button,
select {
  text-transform: none;
}

/*
1. Correct the inability to style clickable types in iOS and Safari.
2. Remove default button styles.
*/

button,
input:where([type='button']),
input:where([type='reset']),
input:where([type='submit']) {
  -webkit-appearance: button; /* 1 */
  background-color: transparent; /* 2 */
  background-image: none; /* 2 */
}

/*
Use the modern Firefox focus style for all focusable elements.
*/

:-moz-focusring {
  outline: auto;
}

/*
Remove the additional \`:invalid\` styles in Firefox. (https://github.com/mozilla/gecko-dev/blob/2f9eacd9d3d995c937b4251a5557d95d494c9be1/layout/style/res/forms.css#L728-L737)
*/

:-moz-ui-invalid {
  box-shadow: none;
}

/*
Add the correct vertical alignment in Chrome and Firefox.
*/

progress {
  vertical-align: baseline;
}

/*
Correct the cursor style of increment and decrement buttons in Safari.
*/

::-webkit-inner-spin-button,
::-webkit-outer-spin-button {
  height: auto;
}

/*
1. Correct the odd appearance in Chrome and Safari.
2. Correct the outline style in Safari.
*/

[type='search'] {
  -webkit-appearance: textfield; /* 1 */
  outline-offset: -2px; /* 2 */
}

/*
Remove the inner padding in Chrome and Safari on macOS.
*/

::-webkit-search-decoration {
  -webkit-appearance: none;
}

/*
1. Correct the inability to style clickable types in iOS and Safari.
2. Change font properties to \`inherit\` in Safari.
*/

::-webkit-file-upload-button {
  -webkit-appearance: button; /* 1 */
  font: inherit; /* 2 */
}

/*
Add the correct display in Chrome and Safari.
*/

summary {
  display: list-item;
}

/*
Removes the default spacing and border for appropriate elements.
*/

blockquote,
dl,
dd,
h1,
h2,
h3,
h4,
h5,
h6,
hr,
figure,
p,
pre {
  margin: 0;
}

fieldset {
  margin: 0;
  padding: 0;
}

legend {
  padding: 0;
}

ol,
ul,
menu {
  list-style: none;
  margin: 0;
  padding: 0;
}

/*
Reset default styling for dialogs.
*/
dialog {
  padding: 0;
}

/*
Prevent resizing textareas horizontally by default.
*/

textarea {
  resize: vertical;
}

/*
1. Reset the default placeholder opacity in Firefox. (https://github.com/tailwindlabs/tailwindcss/issues/3300)
2. Set the default placeholder color to the user's configured gray 400 color.
*/

input::placeholder,
textarea::placeholder {
  opacity: 1; /* 1 */
  color: #9ca3af; /* 2 */
}

/*
Set the default cursor for buttons.
*/

button,
[role="button"] {
  cursor: pointer;
}

/*
Make sure disabled buttons don't get the pointer cursor.
*/
:disabled {
  cursor: default;
}

/*
1. Make replaced elements \`display: block\` by default. (https://github.com/mozdevs/cssremedy/issues/14)
2. Add \`vertical-align: middle\` to align replaced elements more sensibly by default. (https://github.com/jensimmons/cssremedy/issues/14#issuecomment-634934210)
   This can trigger a poorly considered lint error in some tools but is included by design.
*/

img,
svg,
video,
canvas,
audio,
iframe,
embed,
object {
  display: block; /* 1 */
  vertical-align: middle; /* 2 */
}

/*
Constrain images and videos to the parent width and preserve their intrinsic aspect ratio. (https://github.com/mozdevs/cssremedy/issues/14)
*/

img,
video {
  max-width: 100%;
  height: auto;
}

/* Make elements with the HTML hidden attribute stay hidden by default */
[hidden]:where(:not([hidden="until-found"])) {
  display: none;
}
.container {
  width: 100%;
}
@media (min-width: 640px) {

  .container {
    max-width: 640px;
  }
}
@media (min-width: 768px) {

  .container {
    max-width: 768px;
  }
}
@media (min-width: 1024px) {

  .container {
    max-width: 1024px;
  }
}
@media (min-width: 1280px) {

  .container {
    max-width: 1280px;
  }
}
@media (min-width: 1536px) {

  .container {
    max-width: 1536px;
  }
}
.pointer-events-none {
  pointer-events: none;
}
.\\!visible {
  visibility: visible !important;
}
.visible {
  visibility: visible;
}
.static {
  position: static;
}
.fixed {
  position: fixed;
}
.absolute {
  position: absolute;
}
.relative {
  position: relative;
}
.inset-0 {
  inset: 0px;
}
.-bottom-16 {
  bottom: -4rem;
}
.-left-10 {
  left: -2.5rem;
}
.-left-16 {
  left: -4rem;
}
.-right-16 {
  right: -4rem;
}
.-top-10 {
  top: -2.5rem;
}
.-top-16 {
  top: -4rem;
}
.bottom-0 {
  bottom: 0px;
}
.left-0 {
  left: 0px;
}
.left-3 {
  left: 0.75rem;
}
.right-0 {
  right: 0px;
}
.right-2\\.5 {
  right: 0.625rem;
}
.right-3 {
  right: 0.75rem;
}
.right-4 {
  right: 1rem;
}
.top-2\\.5 {
  top: 0.625rem;
}
.top-3 {
  top: 0.75rem;
}
.top-4 {
  top: 1rem;
}
.z-50 {
  z-index: 50;
}
.z-\\[60\\] {
  z-index: 60;
}
.col-span-2 {
  grid-column: span 2 / span 2;
}
.mx-auto {
  margin-left: auto;
  margin-right: auto;
}
.my-3 {
  margin-top: 0.75rem;
  margin-bottom: 0.75rem;
}
.my-4 {
  margin-top: 1rem;
  margin-bottom: 1rem;
}
.mb-1 {
  margin-bottom: 0.25rem;
}
.mb-2\\.5 {
  margin-bottom: 0.625rem;
}
.mb-3 {
  margin-bottom: 0.75rem;
}
.mb-5 {
  margin-bottom: 1.25rem;
}
.mt-0\\.5 {
  margin-top: 0.125rem;
}
.mt-1 {
  margin-top: 0.25rem;
}
.mt-2 {
  margin-top: 0.5rem;
}
.mt-3 {
  margin-top: 0.75rem;
}
.block {
  display: block;
}
.inline {
  display: inline;
}
.flex {
  display: flex;
}
.inline-flex {
  display: inline-flex;
}
.table {
  display: table;
}
.grid {
  display: grid;
}
.hidden {
  display: none;
}
.h-1 {
  height: 0.25rem;
}
.h-1\\.5 {
  height: 0.375rem;
}
.h-16 {
  height: 4rem;
}
.h-28 {
  height: 7rem;
}
.h-3 {
  height: 0.75rem;
}
.h-3\\.5 {
  height: 0.875rem;
}
.h-36 {
  height: 9rem;
}
.h-4 {
  height: 1rem;
}
.h-6 {
  height: 1.5rem;
}
.h-7 {
  height: 1.75rem;
}
.h-8 {
  height: 2rem;
}
.h-9 {
  height: 2.25rem;
}
.h-full {
  height: 100%;
}
.min-h-9 {
  min-height: 2.25rem;
}
.min-h-screen {
  min-height: 100vh;
}
.w-1\\.5 {
  width: 0.375rem;
}
.w-16 {
  width: 4rem;
}
.w-28 {
  width: 7rem;
}
.w-3 {
  width: 0.75rem;
}
.w-3\\.5 {
  width: 0.875rem;
}
.w-36 {
  width: 9rem;
}
.w-4 {
  width: 1rem;
}
.w-52 {
  width: 13rem;
}
.w-6 {
  width: 1.5rem;
}
.w-7 {
  width: 1.75rem;
}
.w-8 {
  width: 2rem;
}
.w-9 {
  width: 2.25rem;
}
.w-full {
  width: 100%;
}
.min-w-0 {
  min-width: 0px;
}
.max-w-\\[170px\\] {
  max-width: 170px;
}
.max-w-md {
  max-width: 28rem;
}
.max-w-sm {
  max-width: 24rem;
}
.flex-1 {
  flex: 1 1 0%;
}
.flex-shrink {
  flex-shrink: 1;
}
.shrink-0 {
  flex-shrink: 0;
}
.scale-100 {
  --tw-scale-x: 1;
  --tw-scale-y: 1;
  transform: translate(var(--tw-translate-x), var(--tw-translate-y)) rotate(var(--tw-rotate)) skewX(var(--tw-skew-x)) skewY(var(--tw-skew-y)) scaleX(var(--tw-scale-x)) scaleY(var(--tw-scale-y));
}
.scale-95 {
  --tw-scale-x: .95;
  --tw-scale-y: .95;
  transform: translate(var(--tw-translate-x), var(--tw-translate-y)) rotate(var(--tw-rotate)) skewX(var(--tw-skew-x)) skewY(var(--tw-skew-y)) scaleX(var(--tw-scale-x)) scaleY(var(--tw-scale-y));
}
.transform {
  transform: translate(var(--tw-translate-x), var(--tw-translate-y)) rotate(var(--tw-rotate)) skewX(var(--tw-skew-x)) skewY(var(--tw-skew-y)) scaleX(var(--tw-scale-x)) scaleY(var(--tw-scale-y));
}
@keyframes pulse {

  50% {
    opacity: .5;
  }
}
.animate-pulse {
  animation: pulse 2s cubic-bezier(0.4, 0, 0.6, 1) infinite;
}
.cursor-not-allowed {
  cursor: not-allowed;
}
.cursor-pointer {
  cursor: pointer;
}
.list-none {
  list-style-type: none;
}
.grid-cols-2 {
  grid-template-columns: repeat(2, minmax(0, 1fr));
}
.grid-cols-3 {
  grid-template-columns: repeat(3, minmax(0, 1fr));
}
.grid-cols-7 {
  grid-template-columns: repeat(7, minmax(0, 1fr));
}
.flex-col {
  flex-direction: column;
}
.flex-wrap {
  flex-wrap: wrap;
}
.items-start {
  align-items: flex-start;
}
.items-center {
  align-items: center;
}
.justify-center {
  justify-content: center;
}
.justify-between {
  justify-content: space-between;
}
.gap-1 {
  gap: 0.25rem;
}
.gap-1\\.5 {
  gap: 0.375rem;
}
.gap-2 {
  gap: 0.5rem;
}
.gap-2\\.5 {
  gap: 0.625rem;
}
.gap-3 {
  gap: 0.75rem;
}
.space-y-1\\.5 > :not([hidden]) ~ :not([hidden]) {
  --tw-space-y-reverse: 0;
  margin-top: calc(0.375rem * calc(1 - var(--tw-space-y-reverse)));
  margin-bottom: calc(0.375rem * var(--tw-space-y-reverse));
}
.space-y-2 > :not([hidden]) ~ :not([hidden]) {
  --tw-space-y-reverse: 0;
  margin-top: calc(0.5rem * calc(1 - var(--tw-space-y-reverse)));
  margin-bottom: calc(0.5rem * var(--tw-space-y-reverse));
}
.space-y-2\\.5 > :not([hidden]) ~ :not([hidden]) {
  --tw-space-y-reverse: 0;
  margin-top: calc(0.625rem * calc(1 - var(--tw-space-y-reverse)));
  margin-bottom: calc(0.625rem * var(--tw-space-y-reverse));
}
.space-y-3 > :not([hidden]) ~ :not([hidden]) {
  --tw-space-y-reverse: 0;
  margin-top: calc(0.75rem * calc(1 - var(--tw-space-y-reverse)));
  margin-bottom: calc(0.75rem * var(--tw-space-y-reverse));
}
.space-y-4 > :not([hidden]) ~ :not([hidden]) {
  --tw-space-y-reverse: 0;
  margin-top: calc(1rem * calc(1 - var(--tw-space-y-reverse)));
  margin-bottom: calc(1rem * var(--tw-space-y-reverse));
}
.overflow-hidden {
  overflow: hidden;
}
.truncate {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.text-wrap {
  text-wrap: wrap;
}
.break-words {
  overflow-wrap: break-word;
}
.rounded-2xl {
  border-radius: 1rem;
}
.rounded-3xl {
  border-radius: 1.5rem;
}
.rounded-full {
  border-radius: 9999px;
}
.rounded-lg {
  border-radius: 0.5rem;
}
.rounded-md {
  border-radius: 0.375rem;
}
.rounded-xl {
  border-radius: 0.75rem;
}
.border {
  border-width: 1px;
}
.border-b {
  border-bottom-width: 1px;
}
.border-t {
  border-top-width: 1px;
}
.border-amber-500\\/30 {
  border-color: rgb(245 158 11 / 0.3);
}
.border-blue-400\\/30 {
  border-color: rgb(96 165 250 / 0.3);
}
.border-blue-500\\/30 {
  border-color: rgb(59 130 246 / 0.3);
}
.border-emerald-500\\/30 {
  border-color: rgb(16 185 129 / 0.3);
}
.border-emerald-500\\/40 {
  border-color: rgb(16 185 129 / 0.4);
}
.border-purple-500\\/30 {
  border-color: rgb(168 85 247 / 0.3);
}
.border-rose-500\\/20 {
  border-color: rgb(244 63 94 / 0.2);
}
.border-rose-500\\/40 {
  border-color: rgb(244 63 94 / 0.4);
}
.border-slate-700\\/50 {
  border-color: rgb(51 65 85 / 0.5);
}
.border-slate-700\\/60 {
  border-color: rgb(51 65 85 / 0.6);
}
.border-slate-700\\/80 {
  border-color: rgb(51 65 85 / 0.8);
}
.border-slate-800 {
  --tw-border-opacity: 1;
  border-color: rgb(30 41 59 / var(--tw-border-opacity, 1));
}
.border-slate-800\\/60 {
  border-color: rgb(30 41 59 / 0.6);
}
.border-slate-800\\/80 {
  border-color: rgb(30 41 59 / 0.8);
}
.border-slate-800\\/90 {
  border-color: rgb(30 41 59 / 0.9);
}
.bg-\\[\\#0b1220\\] {
  --tw-bg-opacity: 1;
  background-color: rgb(11 18 32 / var(--tw-bg-opacity, 1));
}
.bg-\\[\\#0e1626\\] {
  --tw-bg-opacity: 1;
  background-color: rgb(14 22 38 / var(--tw-bg-opacity, 1));
}
.bg-\\[\\#101726\\] {
  --tw-bg-opacity: 1;
  background-color: rgb(16 23 38 / var(--tw-bg-opacity, 1));
}
.bg-\\[\\#131c2e\\] {
  --tw-bg-opacity: 1;
  background-color: rgb(19 28 46 / var(--tw-bg-opacity, 1));
}
.bg-amber-500\\/15 {
  background-color: rgb(245 158 11 / 0.15);
}
.bg-blue-500\\/15 {
  background-color: rgb(59 130 246 / 0.15);
}
.bg-blue-500\\/20 {
  background-color: rgb(59 130 246 / 0.2);
}
.bg-emerald-400 {
  --tw-bg-opacity: 1;
  background-color: rgb(52 211 153 / var(--tw-bg-opacity, 1));
}
.bg-emerald-500 {
  --tw-bg-opacity: 1;
  background-color: rgb(16 185 129 / var(--tw-bg-opacity, 1));
}
.bg-emerald-500\\/10 {
  background-color: rgb(16 185 129 / 0.1);
}
.bg-emerald-500\\/15 {
  background-color: rgb(16 185 129 / 0.15);
}
.bg-emerald-500\\/20 {
  background-color: rgb(16 185 129 / 0.2);
}
.bg-emerald-500\\/25 {
  background-color: rgb(16 185 129 / 0.25);
}
.bg-purple-500\\/15 {
  background-color: rgb(168 85 247 / 0.15);
}
.bg-rose-400 {
  --tw-bg-opacity: 1;
  background-color: rgb(251 113 133 / var(--tw-bg-opacity, 1));
}
.bg-rose-500 {
  --tw-bg-opacity: 1;
  background-color: rgb(244 63 94 / var(--tw-bg-opacity, 1));
}
.bg-rose-500\\/10 {
  background-color: rgb(244 63 94 / 0.1);
}
.bg-rose-500\\/20 {
  background-color: rgb(244 63 94 / 0.2);
}
.bg-rose-500\\/25 {
  background-color: rgb(244 63 94 / 0.25);
}
.bg-slate-800 {
  --tw-bg-opacity: 1;
  background-color: rgb(30 41 59 / var(--tw-bg-opacity, 1));
}
.bg-slate-800\\/70 {
  background-color: rgb(30 41 59 / 0.7);
}
.bg-slate-800\\/80 {
  background-color: rgb(30 41 59 / 0.8);
}
.bg-slate-900\\/70 {
  background-color: rgb(15 23 42 / 0.7);
}
.bg-slate-900\\/95 {
  background-color: rgb(15 23 42 / 0.95);
}
.bg-slate-950\\/80 {
  background-color: rgb(2 6 23 / 0.8);
}
.bg-teal-500\\/20 {
  background-color: rgb(20 184 166 / 0.2);
}
.bg-transparent {
  background-color: transparent;
}
.bg-gradient-to-b {
  background-image: linear-gradient(to bottom, var(--tw-gradient-stops));
}
.bg-gradient-to-r {
  background-image: linear-gradient(to right, var(--tw-gradient-stops));
}
.bg-gradient-to-tr {
  background-image: linear-gradient(to top right, var(--tw-gradient-stops));
}
.from-blue-950\\/70 {
  --tw-gradient-from: rgb(23 37 84 / 0.7) var(--tw-gradient-from-position);
  --tw-gradient-to: rgb(23 37 84 / 0) var(--tw-gradient-to-position);
  --tw-gradient-stops: var(--tw-gradient-from), var(--tw-gradient-to);
}
.from-emerald-600 {
  --tw-gradient-from: #059669 var(--tw-gradient-from-position);
  --tw-gradient-to: rgb(5 150 105 / 0) var(--tw-gradient-to-position);
  --tw-gradient-stops: var(--tw-gradient-from), var(--tw-gradient-to);
}
.from-slate-900 {
  --tw-gradient-from: #0f172a var(--tw-gradient-from-position);
  --tw-gradient-to: rgb(15 23 42 / 0) var(--tw-gradient-to-position);
  --tw-gradient-stops: var(--tw-gradient-from), var(--tw-gradient-to);
}
.to-\\[\\#10192e\\] {
  --tw-gradient-to: #10192e var(--tw-gradient-to-position);
}
.to-indigo-950\\/50 {
  --tw-gradient-to: rgb(30 27 75 / 0.5) var(--tw-gradient-to-position);
}
.to-teal-500 {
  --tw-gradient-to: #14b8a6 var(--tw-gradient-to-position);
}
.to-teal-600 {
  --tw-gradient-to: #0d9488 var(--tw-gradient-to-position);
}
.p-1 {
  padding: 0.25rem;
}
.p-1\\.5 {
  padding: 0.375rem;
}
.p-3 {
  padding: 0.75rem;
}
.p-3\\.5 {
  padding: 0.875rem;
}
.p-4 {
  padding: 1rem;
}
.p-6 {
  padding: 1.5rem;
}
.px-1 {
  padding-left: 0.25rem;
  padding-right: 0.25rem;
}
.px-1\\.5 {
  padding-left: 0.375rem;
  padding-right: 0.375rem;
}
.px-2 {
  padding-left: 0.5rem;
  padding-right: 0.5rem;
}
.px-2\\.5 {
  padding-left: 0.625rem;
  padding-right: 0.625rem;
}
.px-3 {
  padding-left: 0.75rem;
  padding-right: 0.75rem;
}
.px-4 {
  padding-left: 1rem;
  padding-right: 1rem;
}
.py-0\\.5 {
  padding-top: 0.125rem;
  padding-bottom: 0.125rem;
}
.py-1 {
  padding-top: 0.25rem;
  padding-bottom: 0.25rem;
}
.py-1\\.5 {
  padding-top: 0.375rem;
  padding-bottom: 0.375rem;
}
.py-2 {
  padding-top: 0.5rem;
  padding-bottom: 0.5rem;
}
.py-2\\.5 {
  padding-top: 0.625rem;
  padding-bottom: 0.625rem;
}
.py-3 {
  padding-top: 0.75rem;
  padding-bottom: 0.75rem;
}
.py-3\\.5 {
  padding-top: 0.875rem;
  padding-bottom: 0.875rem;
}
.pb-12 {
  padding-bottom: 3rem;
}
.pb-2 {
  padding-bottom: 0.5rem;
}
.pb-3 {
  padding-bottom: 0.75rem;
}
.pr-6 {
  padding-right: 1.5rem;
}
.pt-0\\.5 {
  padding-top: 0.125rem;
}
.pt-3 {
  padding-top: 0.75rem;
}
.text-left {
  text-align: left;
}
.text-center {
  text-align: center;
}
.text-right {
  text-align: right;
}
.text-2xl {
  font-size: 1.5rem;
  line-height: 2rem;
}
.text-4xl {
  font-size: 2.25rem;
  line-height: 2.5rem;
}
.text-\\[10px\\] {
  font-size: 10px;
}
.text-\\[11px\\] {
  font-size: 11px;
}
.text-\\[9\\.5px\\] {
  font-size: 9.5px;
}
.text-\\[9px\\] {
  font-size: 9px;
}
.text-base {
  font-size: 1rem;
  line-height: 1.5rem;
}
.text-lg {
  font-size: 1.125rem;
  line-height: 1.75rem;
}
.text-sm {
  font-size: 0.875rem;
  line-height: 1.25rem;
}
.text-xs {
  font-size: 0.75rem;
  line-height: 1rem;
}
.font-black {
  font-weight: 900;
}
.font-bold {
  font-weight: 700;
}
.font-extrabold {
  font-weight: 800;
}
.font-medium {
  font-weight: 500;
}
.font-semibold {
  font-weight: 600;
}
.uppercase {
  text-transform: uppercase;
}
.leading-relaxed {
  line-height: 1.625;
}
.leading-snug {
  line-height: 1.375;
}
.leading-tight {
  line-height: 1.25;
}
.tracking-tight {
  letter-spacing: -0.025em;
}
.tracking-wide {
  letter-spacing: 0.025em;
}
.tracking-wider {
  letter-spacing: 0.05em;
}
.tracking-widest {
  letter-spacing: 0.1em;
}
.text-amber-400 {
  --tw-text-opacity: 1;
  color: rgb(251 191 36 / var(--tw-text-opacity, 1));
}
.text-blue-300 {
  --tw-text-opacity: 1;
  color: rgb(147 197 253 / var(--tw-text-opacity, 1));
}
.text-blue-400 {
  --tw-text-opacity: 1;
  color: rgb(96 165 250 / var(--tw-text-opacity, 1));
}
.text-emerald-300 {
  --tw-text-opacity: 1;
  color: rgb(110 231 183 / var(--tw-text-opacity, 1));
}
.text-emerald-400 {
  --tw-text-opacity: 1;
  color: rgb(52 211 153 / var(--tw-text-opacity, 1));
}
.text-purple-400 {
  --tw-text-opacity: 1;
  color: rgb(192 132 252 / var(--tw-text-opacity, 1));
}
.text-rose-300 {
  --tw-text-opacity: 1;
  color: rgb(253 164 175 / var(--tw-text-opacity, 1));
}
.text-rose-400 {
  --tw-text-opacity: 1;
  color: rgb(251 113 133 / var(--tw-text-opacity, 1));
}
.text-rose-400\\/90 {
  color: rgb(251 113 133 / 0.9);
}
.text-slate-200 {
  --tw-text-opacity: 1;
  color: rgb(226 232 240 / var(--tw-text-opacity, 1));
}
.text-slate-300 {
  --tw-text-opacity: 1;
  color: rgb(203 213 225 / var(--tw-text-opacity, 1));
}
.text-slate-400 {
  --tw-text-opacity: 1;
  color: rgb(148 163 184 / var(--tw-text-opacity, 1));
}
.text-slate-500 {
  --tw-text-opacity: 1;
  color: rgb(100 116 139 / var(--tw-text-opacity, 1));
}
.text-white {
  --tw-text-opacity: 1;
  color: rgb(255 255 255 / var(--tw-text-opacity, 1));
}
.placeholder-slate-500::placeholder {
  --tw-placeholder-opacity: 1;
  color: rgb(100 116 139 / var(--tw-placeholder-opacity, 1));
}
.placeholder-slate-600::placeholder {
  --tw-placeholder-opacity: 1;
  color: rgb(71 85 105 / var(--tw-placeholder-opacity, 1));
}
.opacity-0 {
  opacity: 0;
}
.opacity-100 {
  opacity: 1;
}
.opacity-75 {
  opacity: 0.75;
}
.shadow-2xl {
  --tw-shadow: 0 25px 50px -12px rgb(0 0 0 / 0.25);
  --tw-shadow-colored: 0 25px 50px -12px var(--tw-shadow-color);
  box-shadow: var(--tw-ring-offset-shadow, 0 0 #0000), var(--tw-ring-shadow, 0 0 #0000), var(--tw-shadow);
}
.shadow-inner {
  --tw-shadow: inset 0 2px 4px 0 rgb(0 0 0 / 0.05);
  --tw-shadow-colored: inset 0 2px 4px 0 var(--tw-shadow-color);
  box-shadow: var(--tw-ring-offset-shadow, 0 0 #0000), var(--tw-ring-shadow, 0 0 #0000), var(--tw-shadow);
}
.shadow-lg {
  --tw-shadow: 0 10px 15px -3px rgb(0 0 0 / 0.1), 0 4px 6px -4px rgb(0 0 0 / 0.1);
  --tw-shadow-colored: 0 10px 15px -3px var(--tw-shadow-color), 0 4px 6px -4px var(--tw-shadow-color);
  box-shadow: var(--tw-ring-offset-shadow, 0 0 #0000), var(--tw-ring-shadow, 0 0 #0000), var(--tw-shadow);
}
.shadow-sm {
  --tw-shadow: 0 1px 2px 0 rgb(0 0 0 / 0.05);
  --tw-shadow-colored: 0 1px 2px 0 var(--tw-shadow-color);
  box-shadow: var(--tw-ring-offset-shadow, 0 0 #0000), var(--tw-ring-shadow, 0 0 #0000), var(--tw-shadow);
}
.shadow-xl {
  --tw-shadow: 0 20px 25px -5px rgb(0 0 0 / 0.1), 0 8px 10px -6px rgb(0 0 0 / 0.1);
  --tw-shadow-colored: 0 20px 25px -5px var(--tw-shadow-color), 0 8px 10px -6px var(--tw-shadow-color);
  box-shadow: var(--tw-ring-offset-shadow, 0 0 #0000), var(--tw-ring-shadow, 0 0 #0000), var(--tw-shadow);
}
.shadow-black\\/90 {
  --tw-shadow-color: rgb(0 0 0 / 0.9);
  --tw-shadow: var(--tw-shadow-colored);
}
.shadow-emerald-500\\/20 {
  --tw-shadow-color: rgb(16 185 129 / 0.2);
  --tw-shadow: var(--tw-shadow-colored);
}
.shadow-emerald-500\\/25 {
  --tw-shadow-color: rgb(16 185 129 / 0.25);
  --tw-shadow: var(--tw-shadow-colored);
}
.shadow-emerald-600\\/30 {
  --tw-shadow-color: rgb(5 150 105 / 0.3);
  --tw-shadow: var(--tw-shadow-colored);
}
.shadow-emerald-600\\/40 {
  --tw-shadow-color: rgb(5 150 105 / 0.4);
  --tw-shadow: var(--tw-shadow-colored);
}
.shadow-emerald-950\\/80 {
  --tw-shadow-color: rgb(2 44 34 / 0.8);
  --tw-shadow: var(--tw-shadow-colored);
}
.outline {
  outline-style: solid;
}
.ring-2 {
  --tw-ring-offset-shadow: var(--tw-ring-inset) 0 0 0 var(--tw-ring-offset-width) var(--tw-ring-offset-color);
  --tw-ring-shadow: var(--tw-ring-inset) 0 0 0 calc(2px + var(--tw-ring-offset-width)) var(--tw-ring-color);
  box-shadow: var(--tw-ring-offset-shadow), var(--tw-ring-shadow), var(--tw-shadow, 0 0 #0000);
}
.ring-rose-500\\/50 {
  --tw-ring-color: rgb(244 63 94 / 0.5);
}
.blur {
  --tw-blur: blur(8px);
  filter: var(--tw-blur) var(--tw-brightness) var(--tw-contrast) var(--tw-grayscale) var(--tw-hue-rotate) var(--tw-invert) var(--tw-saturate) var(--tw-sepia) var(--tw-drop-shadow);
}
.blur-2xl {
  --tw-blur: blur(40px);
  filter: var(--tw-blur) var(--tw-brightness) var(--tw-contrast) var(--tw-grayscale) var(--tw-hue-rotate) var(--tw-invert) var(--tw-saturate) var(--tw-sepia) var(--tw-drop-shadow);
}
.blur-3xl {
  --tw-blur: blur(64px);
  filter: var(--tw-blur) var(--tw-brightness) var(--tw-contrast) var(--tw-grayscale) var(--tw-hue-rotate) var(--tw-invert) var(--tw-saturate) var(--tw-sepia) var(--tw-drop-shadow);
}
.filter {
  filter: var(--tw-blur) var(--tw-brightness) var(--tw-contrast) var(--tw-grayscale) var(--tw-hue-rotate) var(--tw-invert) var(--tw-saturate) var(--tw-sepia) var(--tw-drop-shadow);
}
.backdrop-blur-2xl {
  --tw-backdrop-blur: blur(40px);
  -webkit-backdrop-filter: var(--tw-backdrop-blur) var(--tw-backdrop-brightness) var(--tw-backdrop-contrast) var(--tw-backdrop-grayscale) var(--tw-backdrop-hue-rotate) var(--tw-backdrop-invert) var(--tw-backdrop-opacity) var(--tw-backdrop-saturate) var(--tw-backdrop-sepia);
  backdrop-filter: var(--tw-backdrop-blur) var(--tw-backdrop-brightness) var(--tw-backdrop-contrast) var(--tw-backdrop-grayscale) var(--tw-backdrop-hue-rotate) var(--tw-backdrop-invert) var(--tw-backdrop-opacity) var(--tw-backdrop-saturate) var(--tw-backdrop-sepia);
}
.backdrop-blur-xl {
  --tw-backdrop-blur: blur(24px);
  -webkit-backdrop-filter: var(--tw-backdrop-blur) var(--tw-backdrop-brightness) var(--tw-backdrop-contrast) var(--tw-backdrop-grayscale) var(--tw-backdrop-hue-rotate) var(--tw-backdrop-invert) var(--tw-backdrop-opacity) var(--tw-backdrop-saturate) var(--tw-backdrop-sepia);
  backdrop-filter: var(--tw-backdrop-blur) var(--tw-backdrop-brightness) var(--tw-backdrop-contrast) var(--tw-backdrop-grayscale) var(--tw-backdrop-hue-rotate) var(--tw-backdrop-invert) var(--tw-backdrop-opacity) var(--tw-backdrop-saturate) var(--tw-backdrop-sepia);
}
.backdrop-filter {
  -webkit-backdrop-filter: var(--tw-backdrop-blur) var(--tw-backdrop-brightness) var(--tw-backdrop-contrast) var(--tw-backdrop-grayscale) var(--tw-backdrop-hue-rotate) var(--tw-backdrop-invert) var(--tw-backdrop-opacity) var(--tw-backdrop-saturate) var(--tw-backdrop-sepia);
  backdrop-filter: var(--tw-backdrop-blur) var(--tw-backdrop-brightness) var(--tw-backdrop-contrast) var(--tw-backdrop-grayscale) var(--tw-backdrop-hue-rotate) var(--tw-backdrop-invert) var(--tw-backdrop-opacity) var(--tw-backdrop-saturate) var(--tw-backdrop-sepia);
}
.transition {
  transition-property: color, background-color, border-color, text-decoration-color, fill, stroke, opacity, box-shadow, transform, filter, backdrop-filter;
  transition-timing-function: cubic-bezier(0.4, 0, 0.2, 1);
  transition-duration: 150ms;
}
.transition-all {
  transition-property: all;
  transition-timing-function: cubic-bezier(0.4, 0, 0.2, 1);
  transition-duration: 150ms;
}
.duration-0 {
  transition-duration: 0s;
}
.duration-300 {
  transition-duration: 300ms;
}
.duration-500 {
  transition-duration: 500ms;
}
.ease-linear {
  transition-timing-function: linear;
}
.hover\\:bg-rose-500\\/20:hover {
  background-color: rgb(244 63 94 / 0.2);
}
.hover\\:bg-slate-700:hover {
  --tw-bg-opacity: 1;
  background-color: rgb(51 65 85 / var(--tw-bg-opacity, 1));
}
.hover\\:from-emerald-500:hover {
  --tw-gradient-from: #10b981 var(--tw-gradient-from-position);
  --tw-gradient-to: rgb(16 185 129 / 0) var(--tw-gradient-to-position);
  --tw-gradient-stops: var(--tw-gradient-from), var(--tw-gradient-to);
}
.hover\\:to-teal-500:hover {
  --tw-gradient-to: #14b8a6 var(--tw-gradient-to-position);
}
.hover\\:text-white:hover {
  --tw-text-opacity: 1;
  color: rgb(255 255 255 / var(--tw-text-opacity, 1));
}
.focus\\:border-emerald-500:focus {
  --tw-border-opacity: 1;
  border-color: rgb(16 185 129 / var(--tw-border-opacity, 1));
}
.focus\\:outline-none:focus {
  outline: 2px solid transparent;
  outline-offset: 2px;
}
.active\\:scale-90:active {
  --tw-scale-x: .9;
  --tw-scale-y: .9;
  transform: translate(var(--tw-translate-x), var(--tw-translate-y)) rotate(var(--tw-rotate)) skewX(var(--tw-skew-x)) skewY(var(--tw-skew-y)) scaleX(var(--tw-scale-x)) scaleY(var(--tw-scale-y));
}
.active\\:scale-95:active {
  --tw-scale-x: .95;
  --tw-scale-y: .95;
  transform: translate(var(--tw-translate-x), var(--tw-translate-y)) rotate(var(--tw-rotate)) skewX(var(--tw-skew-x)) skewY(var(--tw-skew-y)) scaleX(var(--tw-scale-x)) scaleY(var(--tw-scale-y));
}
.active\\:scale-\\[0\\.98\\]:active {
  --tw-scale-x: 0.98;
  --tw-scale-y: 0.98;
  transform: translate(var(--tw-translate-x), var(--tw-translate-y)) rotate(var(--tw-rotate)) skewX(var(--tw-skew-x)) skewY(var(--tw-skew-y)) scaleX(var(--tw-scale-x)) scaleY(var(--tw-scale-y));
}
    /* END GENERATED TAILWIND CSS */
  </style>
  <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=Manrope:wght@800&display=swap" rel="stylesheet" media="print" onload="this.media='all'">
  <style>
    * { font-family: 'DM Sans', -apple-system, sans-serif; -webkit-tap-highlight-color: transparent; }
    body { background-color: #090d16; color: #f8fafc; }
    .glass-card { background: rgba(18, 24, 38, 0.85); backdrop-filter: blur(12px); border: 1px solid rgba(255, 255, 255, 0.08); }
    .chip-btn { transition: all 0.15s ease; border: 1px solid rgba(255, 255, 255, 0.1); background: #131c2e; }
    .chip-btn:active { transform: scale(0.96); }
    .ui-icon-symbols { position: absolute; width: 0; height: 0; overflow: hidden; pointer-events: none; }
    .ui-icon {
      display: inline-block; width: 1rem; height: 1rem; flex: none; vertical-align: middle;
      fill: none; stroke: currentColor; stroke-width: 1.75; stroke-linecap: round; stroke-linejoin: round;
    }
    .ui-icon-sm { width: 0.8rem; height: 0.8rem; }
    .ui-icon-lg { width: 1.25rem; height: 1.25rem; }
    .category-chip {
      display: flex; min-height: 40px; min-width: 0; align-items: center; gap: 8px;
    }
    .category-chip, .account-chip { justify-content: center; text-align: center; }
    .category-chip > span, .account-chip > span { min-width: 0; overflow-wrap: anywhere; }
    .category-chip .ui-icon, .account-chip .ui-icon, .account-option-icon { color: #b9a7f4; }
    .chip-selected .ui-icon, .account-selected .ui-icon, .account-picker-option[aria-pressed="true"] .account-option-icon {
      color: inherit;
    }
    .submit-busy .ui-icon { animation: ui-icon-spin 0.85s linear infinite; }
    #successModal { overflow-y: auto; }
    #successCard { margin: auto; flex: none; overflow: clip; }
    #receiptExpenseAmount { gap: 8px; flex-wrap: wrap; }
    @media (max-width: 360px), (max-height: 560px) {
      #successCard { padding: 14px; }
      #receiptExpenseAmount { margin-block: 10px; padding: 10px; }
      #receiptExpenseDetails { margin-bottom: 12px; padding: 10px; }
    }
    @keyframes ui-icon-spin { to { transform: rotate(360deg); } }
    @media (prefers-reduced-motion: reduce) { .submit-busy .ui-icon { animation: none; } }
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
    .calendar-nav {
      width: 2.75rem;
      height: 2.75rem;
      display: grid;
      place-items: center;
      flex-shrink: 0;
      border-radius: 0.75rem;
      border: 1px solid #344b5b;
      background: linear-gradient(145deg, #233444, #182435);
      box-shadow: inset 0 1px 0 rgb(255 255 255 / 0.06);
      color: #d4e1ec;
      cursor: pointer;
      transition: color 150ms, border-color 150ms;
    }
    .calendar-nav::after {
      content: '';
      width: 0.5rem;
      height: 0.5rem;
      border-top: 2px solid currentColor;
      border-right: 2px solid currentColor;
      transform: translateX(-1px) rotate(45deg);
    }
    .calendar-nav[data-month-step="-1"]::after { transform: translateX(1px) rotate(-135deg); }
    .calendar-nav:hover:not(:disabled), .calendar-nav:active:not(:disabled) {
      background: #173b3a;
      border-color: #3e9277;
      color: #a7f3d0;
    }
    .calendar-nav:focus-visible { outline: 2px solid #6ee7b7; outline-offset: 2px; }
    .cal-cell:disabled, .calendar-nav:disabled { opacity: 0.4; cursor: default; }
    .cal-cell:active:not(:disabled) { transform: scale(0.92); }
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

    .centered-form-copy { text-align: center; }
    .category-card-header {
      display: grid;
      grid-template-columns: minmax(0, 1fr) auto minmax(0, 1fr);
      align-items: center;
      gap: 0.25rem;
      padding-inline: 0.25rem;
    }
    .category-card-header h2 { grid-column: 2; }
    #categoryCardBadge { justify-self: end; text-align: right; }
    .bill-card-picker {
      display: grid;
      gap: 12px;
      padding: 12px;
      border: 1px solid #4c3c64;
      border-radius: 14px;
      background: #21182f;
    }
    .bill-card-picker h2 {
      margin: 0;
      color: #eee7fa;
      font-size: 13px;
      font-weight: 800;
      text-align: center;
    }
    .bill-card-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }
    @media (max-width: 340px) { .bill-card-grid { grid-template-columns: minmax(0, 1fr); } }
    .bill-card-choice {
      display: flex;
      min-width: 0;
      min-height: 52px;
      align-items: center;
      justify-content: center;
      gap: 8px;
      padding: 8px 9px;
      border: 1px solid #504066;
      border-radius: 11px;
      background: #2d2240;
      color: #e5dbf4;
      font-size: 12px;
      font-weight: 700;
      line-height: 1.3;
      text-align: center;
      cursor: pointer;
      transition: background-color 150ms, border-color 150ms;
    }
    .bill-card-choice:last-child:nth-child(odd) { grid-column: 1 / -1; }
    .bill-card-choice > span:last-child { min-width: 0; overflow-wrap: anywhere; }
    .bill-card-choice:hover { border-color: #aa90d2; background: #392a50; }
    .bill-card-choice[aria-pressed="true"] {
      border-color: #63c6a1;
      background: #193d37;
      color: #f0fff8;
    }
    .bill-card-choice-icon {
      display: grid;
      flex: 0 0 26px;
      height: 26px;
      place-items: center;
      border-radius: 8px;
      background: #402f58;
      color: #cfbafa;
    }
    .bill-card-choice[aria-pressed="true"] .bill-card-choice-icon { background: #245046; color: #a5f0cf; }
    .bill-payment-note {
      display: grid;
      justify-items: center;
      gap: 4px;
      margin: 0;
      padding: 10px 8px;
      border: 1px solid #3d7467;
      border-radius: 11px;
      background: #1a302f;
      color: #d8f8ee;
      text-align: center;
    }
    .bill-payment-note strong { display: flex; align-items: center; justify-content: center; gap: 6px; font-size: 12px; }
    .bill-payment-note .ui-icon { color: #93e2c5; }
    .bill-payment-note > span, .bill-cycle-status, .bill-card-empty { font-size: 11px; line-height: 1.4; }
    .bill-payment-note > span { color: #b6d9d1; }
    .bill-cycle-status, .bill-card-empty { margin: 0; color: #c8c0da; text-align: center; }
    .bill-cycle-status:empty { display: none; }
    .bill-card-empty { grid-column: 1 / -1; padding: 6px; }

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
    .app-brand-icon {
      position: relative;
      display: grid;
      flex: 0 0 40px;
      place-items: center;
      width: 40px;
      height: 40px;
      overflow: hidden;
      border: 1px solid #38595a;
      border-radius: 12px;
      background: #0e1626;
      color: #5ee0ab;
    }
    .app-brand-icon img { position: absolute; inset: 0; width: 100%; height: 100%; object-fit: contain; }
    .card-strategy-picker { position: relative; }
    .card-strategy-picker[open] { z-index: 2; }
    .card-strategy-select {
      display: flex;
      box-sizing: border-box;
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
      background: transparent;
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
    .primary-control-label {
      font-family: Manrope, 'DM Sans', system-ui, sans-serif;
      font-size: 1rem;
      font-weight: 800;
      line-height: 1.2;
      letter-spacing: -0.015em;
    }
    .entry-mode-switch .entry-mode-button { min-height: 52px; }
    #purchasePaymentModes { grid-template-columns: .8fr 1.25fr 1.15fr; }
    #purchasePaymentModes .entry-mode-button { min-width: 0; gap: 5px; padding: 8px 4px; }
    #purchasePaymentModes .ui-icon { width: 21px; height: 21px; }
    [data-payment-mode="cash"] .ui-icon { color: #72e5b4; }
    [data-payment-mode="bank"] .ui-icon { color: #8bcaff; }
    [data-payment-mode="credit"] .ui-icon { color: #c9aeff; }
    #purchasePaymentModes [aria-pressed="true"] .ui-icon { color: #a7f3d0; }
    #spendingForHint strong { display: block; color: #c4b5fd; margin-bottom: 4px; }
    #spendingForHint .ui-icon { margin: 0 4px 2px 0; }
    @media (max-width: 430px) {
      #purchasePaymentModes .entry-mode-button { flex-direction: column; font-size: 11px; min-height: 60px; }
    }
    .manage-accounts-button {
      display: inline-flex;
      min-height: 44px;
      flex: none;
      align-items: center;
      gap: 7px;
      padding: 8px 13px;
      border: 1px solid #3f7869;
      border-radius: 12px;
      background: #203632;
      color: #b8f1db;
      white-space: nowrap;
      cursor: pointer;
    }
    .manage-accounts-button:hover { background: #2a4840; border-color: #76bca5; }
    .amount-card-header {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px 12px;
      margin-bottom: 8px;
      padding-bottom: 12px;
      border-bottom: 1px solid #45365e;
    }
    .amount-heading-group { display: flex; min-width: 0; align-items: center; gap: 10px; text-align: left; }
    .amount-heading-icon {
      display: grid;
      flex: 0 0 38px;
      height: 38px;
      box-sizing: border-box;
      place-items: center;
      border: 1px solid #8d5169;
      border-radius: 12px;
      background: linear-gradient(145deg, #623049, #3a243c);
      color: #ffbeda;
      box-shadow: 0 3px 9px #21132699;
    }
    .amount-heading-icon .ui-icon { width: 22px; height: 22px; }
    .amount-heading-label {
      display: flex;
      align-items: center;
      gap: 6px;
      color: #d1c2e5;
      font-size: 11px;
      font-weight: 800;
      letter-spacing: 0.08em;
    }
    .amount-heading-badges { display: flex; align-items: center; gap: 6px; margin-inline-start: auto; }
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
    .account-dialog {
      position: fixed;
      inset: 0;
      box-sizing: border-box;
      width: min(420px, calc(100% - 24px));
      height: 540px;
      max-height: calc(100vh - 24px);
      max-height: calc(100dvh - 24px);
      margin: auto;
      padding: 0;
      overflow: hidden;
      border: 1px solid #604e7a;
      border-radius: 22px;
      background: #251b36;
      color: #f3edff;
      color-scheme: dark;
      box-shadow: 0 24px 70px #0b0710d9;
    }
    .account-dialog[open], .account-form { display: flex; flex-direction: column; }
    .account-dialog::backdrop { background: #100b1dcc; }
    .account-dialog-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      padding: 12px 16px 6px;
    }
    .account-dialog-title { margin: 0; font-size: 17px; font-weight: 800; }
    .account-dialog-close {
      display: grid;
      place-items: center;
      width: 44px;
      height: 44px;
      border: 1px solid #604e7a;
      border-radius: 12px;
      background: #30243f;
      color: #e4d9f7;
      cursor: pointer;
    }
    .account-dialog-close:hover { background: #48365e; }
    .account-tabs {
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 4px;
      margin: 0 16px 8px;
      padding: 4px;
      border: 1px solid #45365e;
      border-radius: 14px;
      background: #1b1428;
    }
    .account-tab { min-height: 40px; background: transparent; cursor: pointer; }
    .account-tab:hover { background: #30243f; }
    .account-tab[aria-selected="true"] { color: #f0fdf8; background: #16483b; border-color: #4dba93; }
    .account-form { flex: 1; min-height: 0; }
    .account-form-body {
      flex: 1;
      min-height: 0;
      padding: 8px 16px 16px;
      overflow-y: auto;
      overscroll-behavior: contain;
      scrollbar-gutter: stable;
      scrollbar-color: #9276b9 #211830;
      scrollbar-width: thin;
    }
    .account-form-body::-webkit-scrollbar { width: 8px; }
    .account-form-body::-webkit-scrollbar-track { background: #211830; border-radius: 8px; }
    .account-form-body::-webkit-scrollbar-thumb { background: #9276b9; border-radius: 8px; }
    .account-fields { display: grid; gap: 10px; padding: 0; margin: 0; min-width: 0; border: 0; }
    .account-field-label { display: grid; min-width: 0; gap: 4px; color: #ddd0f0; font-size: 12px; font-weight: 700; }
    .account-field-row { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 10px; }
    .account-field {
      box-sizing: border-box;
      width: 100%;
      min-width: 0;
      min-height: 44px;
      padding: 8px 11px;
      border: 1px solid #604e7a;
      border-radius: 11px;
      background: #1b1428;
      color: #f3edff;
      font-size: 16px;
    }
    .account-field::placeholder { color: #aa9abf; opacity: 1; }
    .account-field:focus-visible { outline: 2px solid #b9a3ff; outline-offset: 1px; }
    .account-suggestions { display: flex; flex-wrap: wrap; gap: 6px; }
    .account-suggestion {
      min-height: 32px;
      padding: 4px 9px;
      border: 1px solid #57466f;
      border-radius: 8px;
      background: #30243f;
      color: #e4d9f7;
      font-size: 11px;
      font-weight: 650;
      cursor: pointer;
    }
    .account-suggestion:hover { background: #48365e; }
    .account-dialog .card-strategy-picker[open] { z-index: auto; }
    .account-dialog .card-strategy-options { position: static; margin-top: 5px; box-shadow: none; }
    .account-dialog .card-strategy-select { font-size: 14px; }
    .account-picker-trigger {
      min-width: 0;
      justify-content: center;
      padding-inline: 36px;
      font-weight: 700;
      text-align: center;
      outline-offset: 1px;
    }
    .account-picker-trigger > span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
    .account-picker-trigger[aria-disabled="true"] { color: #ae9dbf; cursor: default; }
    .account-picker-options {
      max-height: 214px;
      overflow-y: auto;
      overscroll-behavior: contain;
      scrollbar-color: #9276b9 #211830;
      scrollbar-width: thin;
    }
    .account-picker-option {
      display: grid;
      grid-template-columns: 0.8rem minmax(0, 1fr) 0.8rem;
      box-sizing: border-box;
      width: 100%;
      padding: 8px 10px;
      overflow-wrap: anywhere;
      text-align: center;
    }
    .account-picker-option:focus-visible { outline-offset: -2px; }
    .account-picker-option .card-strategy-check { grid-column: 3; justify-self: end; }
    .account-option-main {
      grid-column: 2;
      display: flex;
      min-width: 0;
      align-items: center;
      justify-content: center;
      gap: 9px;
    }
    .account-option-icon { display: flex; flex: none; }
    .account-option-copy { display: grid; min-width: 0; gap: 2px; }
    .account-option-caption { color: #cabbe3; font-size: 11px; font-weight: 550; }
    .account-picker-option[aria-pressed="true"] .account-option-caption { color: #bcefd8; }
    .account-removal-details { display: grid; gap: 10px; }
    .account-archive-note { margin: 0; color: #ddd0f0; font-size: 13px; line-height: 1.5; }
    .account-archive-check {
      display: flex;
      min-height: 44px;
      align-items: center;
      gap: 9px;
      padding: 8px 11px;
      border: 1px solid #885162;
      border-radius: 11px;
      background: #35202e;
      color: #ffe1e9;
      font-size: 13px;
      font-weight: 600;
      cursor: pointer;
    }
    .account-archive-check input { width: 17px; height: 17px; flex: 0 0 17px; accent-color: #fb7185; appearance: auto; }
    .account-form-footer { padding: 10px 16px 14px; border-top: 1px solid #45365e; }
    .account-form-error {
      margin: 0 0 8px;
      padding: 7px 10px;
      border-radius: 8px;
      background: #402333;
      color: #fecddc;
      font-size: 12px;
      line-height: 1.35;
    }
    .account-submit {
      width: 100%;
      min-height: 44px;
      border: 1px solid #4dba93;
      border-radius: 11px;
      background: #146049;
      color: #fff;
      font-size: 13px;
      font-weight: 800;
      cursor: pointer;
    }
    .account-submit:hover:not(:disabled) { background: #18765a; }
    .account-submit-danger { border-color: #d37089; background: #96354f; }
    .account-submit-danger:hover:not(:disabled) { background: #ac4260; }
    .account-dialog button:disabled { opacity: .5; cursor: default; }
    @media (max-height: 430px) {
      .account-dialog-header { padding-top: 4px; padding-bottom: 3px; }
      .account-tabs { margin-bottom: 4px; }
      .account-form-footer { padding-top: 6px; padding-bottom: 8px; }
    }
    #categoryGroup button { min-height: 48px; text-wrap: balance; }
    #categoryGroup button:last-child:nth-child(odd) { grid-column: 1 / -1; }
  </style>
</head>
<body class="min-h-screen flex flex-col items-center p-4 pb-12 max-w-md mx-auto relative">
  ${uiIconSymbols_()}

  <!-- Floating FinTech Dynamic Island Alert HUD -->
  <div id="alertHud" class="hud-hidden fixed top-3 left-3 right-3 max-w-md mx-auto z-50">
    <div id="alertHudCard" class="rounded-2xl p-3.5 bg-slate-900/95 backdrop-blur-2xl border border-slate-700/80 shadow-2xl shadow-black/90 flex items-start gap-3 relative overflow-hidden cursor-pointer" onclick="handleHudClick()">
      <!-- Ambient Glow Orb -->
      <div id="alertHudGlow" class="absolute -top-10 -left-10 w-28 h-28 rounded-full bg-rose-500/20 blur-2xl pointer-events-none transition-all duration-500"></div>

      <!-- Icon Pill -->
      <div id="alertHudIconWrap" class="w-9 h-9 rounded-xl flex items-center justify-center shrink-0 text-base shadow-inner bg-rose-500/20 border border-rose-500/40 text-rose-300 mt-0.5">
        <span id="alertHudIcon">${uiIcon_("warning", "ui-icon-lg")}</span>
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
      <button type="button" aria-label="Dismiss alert" onclick="event.stopPropagation(); hideAlertHud();" class="absolute top-2.5 right-2.5 w-6 h-6 rounded-lg bg-slate-800/80 hover:bg-slate-700 text-slate-400 hover:text-white flex items-center justify-center text-xs transition-all active:scale-90">
        ${uiIcon_("close", "ui-icon-sm")}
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
      <button type="button" aria-label="Close receipt" onclick="closeSuccessModal()" class="absolute top-4 right-4 w-7 h-7 rounded-full bg-slate-800/80 hover:bg-slate-700 text-slate-400 hover:text-white flex items-center justify-center text-xs transition-all active:scale-90">
        ${uiIcon_("close", "ui-icon-sm")}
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
            <span id="receiptAmountLabel">EXPENSE AMOUNT</span>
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
            <span id="receiptCategoryIcon" class="w-6 h-6 rounded-lg bg-purple-500/15 border border-purple-500/30 flex items-center justify-center text-purple-400 shrink-0">
              ${uiIcon_("tag", "ui-icon-sm")}
            </span>
            <span id="modalCategoryLabel">Category</span>
          </span>
          <span id="modalCategory" class="text-white font-bold text-right truncate max-w-[170px]">-</span>
        </div>

        <!-- Payment Mode Row -->
        <div class="flex items-center justify-between text-xs pb-2 border-b border-slate-800/60" id="modalAccountRow">
          <span class="text-slate-400 font-semibold flex items-center gap-2">
            <span id="receiptPaymentIcon" class="w-6 h-6 rounded-lg bg-emerald-500/15 border border-emerald-500/30 flex items-center justify-center text-emerald-400 shrink-0">
              ${uiIcon_("bank", "ui-icon-sm")}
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
            <span id="receiptDetailLabel">Note</span>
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

  <dialog id="accountsDialog" class="account-dialog" aria-labelledby="accountsTitle">
    <header class="account-dialog-header">
      <h2 id="accountsTitle" class="account-dialog-title">Payment accounts</h2>
      <button type="button" class="account-dialog-close" aria-label="Close payment accounts" onclick="closeAccounts()">${uiIcon_("close")}</button>
    </header>
    <div class="account-tabs" role="tablist" aria-label="Account actions" onkeydown="navigateAccountTabs(event)">
      <button type="button" role="tab" id="accountEditTab" class="entry-mode-button account-tab" aria-selected="false" aria-controls="accountEditPanel" tabindex="-1" onclick="showAccountActions('Edit')">${uiIcon_("edit", "ui-icon-sm")}<span>Update</span></button>
      <button type="button" role="tab" id="accountAddTab" class="entry-mode-button account-tab" aria-selected="true" aria-controls="accountAddPanel" onclick="showAccountActions('Add')" autofocus>${uiIcon_("plus", "ui-icon-sm")}<span>Add</span></button>
      <button type="button" role="tab" id="accountDeleteTab" class="entry-mode-button account-tab" aria-selected="false" aria-controls="accountDeletePanel" tabindex="-1" onclick="showAccountActions('Delete')">${uiIcon_("trash", "ui-icon-sm")}<span>Delete</span></button>
    </div>

    <form id="accountEditPanel" class="account-form" role="tabpanel" aria-labelledby="accountEditTab" hidden onsubmit="event.preventDefault(); saveEditedCardDetails()">
      <div class="account-form-body">
        <div class="account-fields">
          ${accountPicker_("editAccountSelect", "Account to Update", "Choose an account", "fillEditAccountDetails()")}
          <fieldset id="editNonCardDetails" class="account-fields" hidden disabled>
            ${accountPicker_("editNonCardKind", "Payment Account Type", "Choose a kind", "showAccountDialogError('')")}
          </fieldset>
          <fieldset id="editCreditDetails" class="account-fields" hidden disabled>
            ${accountCardFields_("edit")}
          </fieldset>
        </div>
      </div>
      <footer class="account-form-footer">
        <p class="account-form-error" role="alert" hidden></p>
        <button type="submit" id="updateAccountSubmit" class="account-submit" disabled>Save Changes</button>
      </footer>
    </form>

    <form id="accountAddPanel" class="account-form" role="tabpanel" aria-labelledby="accountAddTab" onsubmit="event.preventDefault(); handleAddAccountSubmit()">
      <div class="account-form-body">
        <div class="account-fields">
          ${accountPicker_("newAccountTypeInput", "Payment Account Type", "Choose a type", "setNewAccountType(this.value)")}
          <label class="account-field-label" for="newAccountNameInput">Account Name
            <input class="account-field" type="text" id="newAccountNameInput" maxlength="77" required>
          </label>
          <div class="account-suggestions" id="newAccountSuggestions" role="group" aria-label="Account name suggestions"></div>
          <fieldset id="newCardDetailsSection" class="account-fields">
            ${accountCardFields_("new")}
          </fieldset>
        </div>
      </div>
      <footer class="account-form-footer">
        <p class="account-form-error" role="alert" hidden></p>
        <button type="submit" id="addAccountSubmit" class="account-submit" aria-label="Add payment account"><span class="primary-control-label">Add</span></button>
      </footer>
    </form>

    <form id="accountDeletePanel" class="account-form" role="tabpanel" aria-labelledby="accountDeleteTab" hidden onsubmit="event.preventDefault(); executeAccountRemoval()">
      <div class="account-form-body">
        <div class="account-fields">
          ${accountPicker_("deleteAccountSelect", "Account to Delete", "Choose an account", "resetAccountDeletion()")}
          <div id="accountRemovalDetails" class="account-removal-details" hidden>
            <p class="account-archive-note">Past transactions will stay in the tracker.</p>
            <label class="account-archive-check" for="confirmDeleteAccount">
              <input type="checkbox" id="confirmDeleteAccount" onchange="updateAccountSubmitButtons()" required>
              Remove this account from new transactions
            </label>
          </div>
        </div>
      </div>
      <footer class="account-form-footer">
        <p class="account-form-error" role="alert" hidden></p>
        <button type="submit" id="deleteAccountSubmit" class="account-submit account-submit-danger" disabled>Delete Account</button>
      </footer>
    </form>
  </dialog>

  <!-- Top Header -->
  <header class="w-full flex items-center justify-between py-3 mb-3 border-b border-slate-800">
    <div class="flex items-center gap-2.5">
      <div class="app-brand-icon" aria-hidden="true">
        <svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="5" width="20" height="14" rx="2"/><line x1="2" y1="10" x2="22" y2="10"/></svg>
        <img id="expensoBrandIcon" src="${icon}" alt="" width="40" height="40" decoding="async"
          onerror="if (this.src === '${DEFAULT_EXPENSO_ICON_URL}') this.hidden = true; else this.src = '${DEFAULT_EXPENSO_ICON_URL}'">
      </div>
      <div>
        <span class="font-extrabold tracking-tight text-lg text-white">EXPENSO</span>
        <span class="text-[10px] text-slate-400 font-semibold block leading-tight">The Expense Tracker <span id="workbookYear" class="text-purple-400"></span></span>
      </div>
    </div>
    <button type="button" id="manageAccountsBtn" aria-label="Add or manage payment accounts" aria-haspopup="dialog" aria-controls="accountsDialog" onclick="openAccounts()" class="manage-accounts-button">
      ${uiIcon_("plus")}<span class="primary-control-label">Add</span>
    </button>
  </header>
  <p id="trackerYearNotice" class="text-center text-xs text-slate-400 mb-3" role="status" hidden></p>

  <form id="expenseForm" novalidate onsubmit="handleFormSubmit(event)" class="w-full space-y-4">

    <!-- 1. HERO AMOUNT CARD (PURE EXPENSE) -->
    <div class="entry-mode-switch" role="group" aria-label="What to record">
      <button type="button" id="expenseModeBtn" class="entry-mode-button" aria-label="Log an expense" aria-pressed="true" onclick="setPaymentMode('expense')">
        <span class="entry-mode-indicator" aria-hidden="true"></span><span class="primary-control-label">Log</span>
      </button>
      <button type="button" id="modeCCSettleBtn" class="entry-mode-button" aria-label="Record a paid card bill" aria-pressed="false" onclick="setPaymentMode('cc_settle')">
        <span class="entry-mode-indicator" aria-hidden="true"></span><span class="primary-control-label">Record</span>
      </button>
    </div>
    <div id="amountCard" class="glass-card rounded-2xl p-4 text-center shadow-xl transition-all">
      
      <!-- High-End Expense Amount Header -->
      <div class="amount-card-header">
        <div class="amount-heading-group">
          <span class="amount-heading-icon">${uiIcon_("rupee-receipt")}</span>
          <div class="amount-heading-label">
            <span id="amountHeading">EXPENSE AMOUNT</span>
            <span class="w-1.5 h-1.5 rounded-full bg-rose-400 animate-pulse" aria-hidden="true"></span>
          </div>
        </div>
        <div class="amount-heading-badges">
          <span id="amountCardBadge" class="hidden text-[9px] font-black uppercase tracking-wider px-2 py-0.5 rounded-md bg-rose-500/25 text-rose-300 border border-rose-500/40 animate-pulse">Enter Amount</span>
          <div class="text-[10px] font-extrabold uppercase tracking-wider px-2.5 py-1 rounded-lg bg-rose-500/10 text-rose-400 border border-rose-500/20">
            AMOUNT ₹
          </div>
        </div>
      </div>

      <!-- Dynamic Amount Input -->
      <div id="amountWrap" class="flex items-center justify-center gap-1.5 my-3 p-1 rounded-xl transition-all">
        <span class="text-4xl font-black text-rose-400" id="currencySymbol">₹</span>
        <input type="number" id="amount" step="any" placeholder="0" autofocus
               oninput="clearCardError('amountCard')"
               class="w-52 text-4xl font-extrabold bg-transparent text-white text-center focus:outline-none placeholder-slate-600">
      </div>
      <p id="amountHelp" class="centered-form-copy text-xs text-slate-300">Enter the purchase amount</p>

      <!-- Quick Amount Presets -->
      <div id="quickAmountPresets" class="flex justify-center items-center gap-1.5 mt-2 flex-wrap">
        <button type="button" onclick="addAmount(100)" class="text-xs font-bold px-3 py-1.5 rounded-lg bg-slate-800 text-slate-300 hover:bg-slate-700 active:scale-95 transition-all border border-slate-700/60">+₹100</button>
        <button type="button" onclick="addAmount(500)" class="text-xs font-bold px-3 py-1.5 rounded-lg bg-slate-800 text-slate-300 hover:bg-slate-700 active:scale-95 transition-all border border-slate-700/60">+₹500</button>
        <button type="button" onclick="addAmount(1000)" class="text-xs font-bold px-3 py-1.5 rounded-lg bg-slate-800 text-slate-300 hover:bg-slate-700 active:scale-95 transition-all border border-slate-700/60">+₹1,000</button>
        <button type="button" onclick="addAmount(2000)" class="text-xs font-bold px-3 py-1.5 rounded-lg bg-slate-800 text-slate-300 hover:bg-slate-700 active:scale-95 transition-all border border-slate-700/60">+₹2,000</button>
        <button type="button" aria-label="Clear amount" onclick="clearAmount()" class="text-xs font-bold px-2.5 py-1.5 rounded-lg bg-rose-500/10 text-rose-400 hover:bg-rose-500/20 active:scale-95 transition-all border border-rose-500/20">${uiIcon_("close", "ui-icon-sm")}</button>
      </div>
    </div>

    <!-- 2. UPGRADED DATE SELECTOR CARD -->
    <div id="dateCard" class="glass-card rounded-2xl p-4 shadow-lg space-y-3 transition-all">
      
      <!-- High-End Date Header -->
      <div class="flex items-center justify-between pb-3 border-b border-slate-800">
        <div class="flex items-center gap-2.5">
          <div class="w-8 h-8 rounded-xl bg-emerald-500/20 border border-emerald-500/30 flex items-center justify-center text-emerald-400 font-bold text-sm shadow-sm shadow-emerald-500/20">
            ${uiIcon_("calendar", "ui-icon-lg")}
          </div>
          <div>
            <div class="text-[10px] font-extrabold uppercase tracking-widest text-slate-400 flex items-center gap-1.5">
              <span id="dateHeading">TRANSACTION DATE</span>
              <span class="w-1.5 h-1.5 rounded-full bg-emerald-400 animate-pulse"></span>
            </div>
            <div id="activeDateDisplay" class="text-sm font-black text-white tracking-tight mt-0.5"></div>
          </div>
        </div>
        <span id="dateCardBadge" class="hidden text-[9px] font-black uppercase tracking-wider px-2 py-0.5 rounded-md bg-rose-500/20 text-rose-300 border border-rose-500/40 animate-pulse">Select Date</span>
      </div>

      ${calendarGridHtml_("paymentCalendar", "Logging date calendar")}
      <input type="hidden" id="txDate" value="">
    </div>

    <!-- 3. PAYMENT METHOD & SOURCE SECTION -->
    <div id="accountCard" class="glass-card rounded-2xl p-4 shadow-lg space-y-3 transition-all">
      <div class="flex items-center justify-between px-1">
        <h2 id="paymentSourceHeading" class="text-[11px] font-bold uppercase tracking-wider text-slate-400">Payment Method & Source</h2>
        <span id="accountCardBadge" class="text-[10px] font-bold text-rose-400/90 tracking-wide transition-all">*Required</span>
      </div>

      <div id="purchasePaymentModes" role="group" aria-label="Payment type" class="grid grid-cols-3 gap-2 p-1 bg-[#101726] rounded-xl border border-slate-700/60">
        <button type="button" data-payment-mode="cash" aria-pressed="false" onclick="setPaymentMode('cash')" class="entry-mode-button">${uiIcon_("cash")}<span>Cash</span></button>
        <button type="button" data-payment-mode="bank" aria-pressed="true" onclick="setPaymentMode('bank')" class="entry-mode-button">${uiIcon_("bank")}<span>Bank Account</span></button>
        <button type="button" data-payment-mode="credit" aria-pressed="false" onclick="setPaymentMode('credit')" class="entry-mode-button">${uiIcon_("card")}<span>Credit Card</span></button>
      </div>

      <div id="paymentOptionsStatus" class="bg-slate-800/70 rounded-xl px-3 py-2 text-center text-xs text-slate-300">
        <p id="paymentOptionsMessage" role="status">Loading payment options…</p>
        <button type="button" id="retryPaymentOptions" class="hidden min-h-9 px-3 font-bold text-emerald-300" onclick="loadTrackerSettings()">Retry</button>
      </div>

      <section id="ccSettleContainer" class="hidden bill-card-picker" aria-labelledby="billCardHeading">
        <h2 id="billCardHeading">Credit Card</h2>
        <div id="ccSettleChips" class="bill-card-grid" role="group" aria-labelledby="billCardHeading"></div>
        <input type="hidden" id="selectedSettleCC" value="">
        <p class="bill-payment-note">
          <strong>${uiIcon_("check", "ui-icon-sm")}<span>Full Outstanding Balance</span></strong>
          <span>Includes all unpaid purchases through the payment date.</span>
        </p>
        <p id="billCycleStatus" class="bill-cycle-status" role="status"></p>
      </section>

      <!-- Bank and card account selection -->
      <div id="paymentAccountsContainer" class="space-y-2">
        <div class="flex items-center justify-between px-1">
          <div class="text-[10px] font-extrabold uppercase tracking-wider text-slate-400 flex items-center gap-1.5">
            <span id="accountPickerHeading">Bank Account</span>
            <span id="accountCountBadge" class="px-1.5 py-0.5 rounded-md bg-slate-800 text-[9px] text-slate-400 font-bold border border-slate-700/50">0</span>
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
              ${uiIcon_("card", "ui-icon-sm")}<span id="cardBadgeName" class="truncate">-</span>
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
            <span>${uiIcon_("calendar", "ui-icon-sm")} Bill: <b id="cardBadgeStmtDay" class="text-white">15th</b> • Due: <b id="cardBadgeDueDay" class="text-white">5th</b></span>
            <span id="cardBadgeStrategy" class="text-emerald-400 font-bold"></span>
          </div>
        </div>
      </div>

      <input type="hidden" id="selectedPaymentMode" value="">
      <input type="hidden" id="selectedAccount" value="">
    </div>

    <div id="spendingForCard" class="hidden glass-card rounded-2xl p-4 shadow-lg space-y-2">
      <h2 id="spendingForHeading" class="centered-form-copy text-[11px] font-bold uppercase tracking-wider text-slate-400">Spending For</h2>
      <div class="grid grid-cols-2 gap-2" role="group" aria-labelledby="spendingForHeading">
        <button type="button" class="entry-mode-button" data-spending-for="${PERSONAL}" aria-pressed="true" onclick="chooseSpendingFor(this.dataset.spendingFor)">${PERSONAL}</button>
        <button type="button" class="entry-mode-button" data-spending-for="${SOMEONE_ELSE}" aria-pressed="false" onclick="chooseSpendingFor(this.dataset.spendingFor)">${SOMEONE_ELSE}</button>
      </div>
      <p id="spendingForHint" class="hidden text-xs text-slate-300 text-center" role="status">
        <strong>${uiIcon_("users")}Automatically filed under ${SOMEONE_ELSE}</strong>
        <span id="spendingForDetails">Excluded from your personal spending.</span>
      </p>
      <input type="hidden" id="spendingFor" value="${PERSONAL}">
    </div>

    <!-- 4. CATEGORIES SECTION -->
    <div id="categoryCard" class="glass-card rounded-2xl p-4 shadow-lg space-y-2 transition-all">
      <div class="category-card-header">
        <h2 class="centered-form-copy text-[11px] font-bold uppercase tracking-wider text-slate-400">Spending Category</h2>
        <span id="categoryCardBadge" class="text-[10px] font-bold text-rose-400/90 tracking-wide transition-all">*Required</span>
      </div>
      <div class="grid grid-cols-2 gap-2" id="categoryGroup"></div>
      <p id="categoryAvailability" class="text-center text-xs text-slate-400 py-2" role="status" hidden></p>
      <input type="hidden" id="selectedCategory" value="">

    </div>

    <!-- 5. DESCRIPTION INPUT -->
    <div id="descriptionRow">
      <label for="description" class="text-[11px] font-bold uppercase tracking-wider text-slate-400 mb-1 block px-1">Description (Optional)</label>
      <input type="text" id="description" placeholder="e.g. Swiggy, Metro, Groceries"
             class="w-full bg-[#131c2e] border border-slate-700/60 rounded-xl px-3 py-2.5 text-xs text-white placeholder-slate-500 focus:outline-none focus:border-emerald-500 transition-all">
    </div>

    <!-- Real-Time Alert & Status Toast -->

    <!-- 6. SUBMIT BUTTON -->
    <button type="submit" id="submitBtn"
            class="w-full py-3.5 mt-1 rounded-2xl bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 font-extrabold text-sm text-white tracking-wide shadow-lg shadow-emerald-600/30 active:scale-[0.98] transition-all flex items-center justify-center gap-2">
      ${uiIcon_("receipt")}<span id="submitLabel">Log expense</span>
    </button>

  </form>

  <script type="application/json" id="initialTrackerSettings">${initialSettings}</script>
  <script>
    // This guard also runs when the main script cannot initialize in the browser.
    window.setTimeout(function() {
      if (window.expensoPaymentBootStarted) return;
      document.getElementById('paymentOptionsMessage').textContent = 'The payment controls could not start. Reload Expenso to try again.';
      var retry = document.getElementById('retryPaymentOptions');
      retry.classList.remove('hidden');
      retry.onclick = function() { window.location.reload(); };
    }, 8000);
  </script>
  <script>
    const friendlyDate = new Intl.DateTimeFormat('en-GB', { weekday: 'short', day: '2-digit', month: 'short', year: 'numeric' });
    let trackerDateFormat;
    let workbookYear = null;
    let categoriesByMonth = null;
    let displayedMonth = '';

    function replaceContents(element, ...children) {
      while (element.firstChild) element.removeChild(element.firstChild);
      for (const child of children) element.appendChild(child);
    }

    function formatIso(d) {
      const year = d.getFullYear();
      const month = String(d.getMonth() + 1).padStart(2, '0');
      const day = String(d.getDate()).padStart(2, '0');
      return year + '-' + month + '-' + day;
    }

    function trackerToday() {
      const now = new Date();
      if (!trackerDateFormat) return now;
      const parts = Object.fromEntries(trackerDateFormat.formatToParts(now).map(part => [part.type, part.value]));
      return new Date(Number(parts.year), Number(parts.month) - 1, Number(parts.day), 12);
    }

    function createCalendar(id, onSelect, latestDate) {
      const root = document.getElementById(id);
      const title = root.querySelector('[data-month-title]');
      const days = root.querySelector('[data-calendar-days]');
      const previous = root.querySelector('[data-month-step="-1"]');
      const next = root.querySelector('[data-month-step="1"]');
      let selected = trackerToday();
      let view = new Date(selected.getFullYear(), selected.getMonth(), 1);

      function render() {
        const year = view.getFullYear();
        const month = view.getMonth();
        const limit = formatIso(latestDate());
        const todayIso = formatIso(trackerToday());
        const selectedIso = formatIso(selected);
        title.textContent = view.toLocaleDateString('en-US', { month: 'long', year: 'numeric' });
        previous.disabled = !!workbookYear && month === 0;
        next.disabled = (!!workbookYear && month === 11) || formatIso(new Date(year, month + 1, 1)) > limit;
        const cells = document.createDocumentFragment();
        for (let i = 0; i < view.getDay(); i++) {
          const empty = document.createElement('span');
          empty.className = 'cal-cell cal-cell-empty';
          cells.appendChild(empty);
        }
        const lastDay = new Date(year, month + 1, 0).getDate();
        for (let day = 1; day <= lastDay; day++) {
          const date = new Date(year, month, day);
          const iso = formatIso(date);
          const cell = document.createElement('button');
          cell.type = 'button';
          cell.textContent = day;
          cell.className = 'cal-cell bg-slate-800/80 border border-slate-700/60 text-slate-200';
          cell.classList.toggle('cal-cell-today', iso === todayIso);
          cell.classList.toggle('cal-cell-selected', iso === selectedIso);
          cell.setAttribute('aria-pressed', String(iso === selectedIso));
          cell.setAttribute('aria-label', friendlyDate.format(date));
          cell.disabled = iso > limit || (!!workbookYear && year !== workbookYear);
          cell.onclick = event => {
            onSelect(date);
            if (event.detail === 0) days.querySelector('[aria-pressed="true"]')?.focus({ preventScroll: true });
            if (navigator.vibrate) navigator.vibrate(10);
          };
          cells.appendChild(cell);
        }
        replaceContents(days, cells);
      }

      for (const button of root.querySelectorAll('[data-month-step]')) {
        button.onclick = () => {
          if (button.disabled) return;
          view = new Date(view.getFullYear(), view.getMonth() + Number(button.dataset.monthStep), 1);
          render();
        };
      }
      return { render, get date() { return selected; }, setDate(date) {
        selected = date;
        view = new Date(date.getFullYear(), date.getMonth(), 1);
        render();
      } };
    }

    function defaultPaymentDate() {
      const today = trackerToday();
      if (!workbookYear || today.getFullYear() === workbookYear) return today;
      return today.getFullYear() > workbookYear ? new Date(workbookYear, 11, 31) : new Date(workbookYear, 0, 1);
    }

    function setPaymentDate(date) {
      if (workbookYear && date.getFullYear() !== workbookYear) return;
      paymentCalendar.setDate(date);
      const iso = formatIso(date);
      document.getElementById('activeDateDisplay').textContent = friendlyDate.format(date);
      document.getElementById('txDate').value = iso;
      if (categoriesByMonth && displayedMonth !== iso.slice(0, 7)) showMonthCategories(date);
      if (document.getElementById('selectedPaymentMode').value === 'cc_settle') refreshBillQuote();
    }

    function selectToday() {
      setPaymentDate(defaultPaymentDate());
    }

    function refreshCalendarToday(force = false) {
      const today = trackerToday();
      const todayIso = formatIso(today);
      if (!force && todayIso === calendarTodayIso) return;
      const notice = document.getElementById('trackerYearNotice');
      notice.hidden = !workbookYear || workbookYear === today.getFullYear();
      notice.textContent = notice.hidden ? '' : workbookYear < today.getFullYear()
        ? 'This tracker is for ' + workbookYear + '. Check the date before recording a past transaction.'
        : 'This tracker opens for transactions in January ' + workbookYear + '.';
      const current = paymentCalendar.date;
      const selected = formatIso(current);
      const followedToday = selected === calendarTodayIso;
      calendarTodayIso = todayIso;
      if (followedToday || selected > todayIso || (workbookYear && current.getFullYear() !== workbookYear)) selectToday();
      else paymentCalendar.render();
    }

    const paymentCalendar = createCalendar('paymentCalendar', setPaymentDate, trackerToday);
    let calendarTodayIso = formatIso(trackerToday());
    selectToday();
    document.addEventListener('visibilitychange', () => {
      if (!document.hidden) refreshCalendarToday();
    });

    // =========================================================================
    // Account options come from Settings.
    var CARD_SUGGESTIONS = [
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
    var cardsMetadata = {};
    const newAccountTypes = [
      { value: 'credit', label: 'Credit Card', icon: 'card' },
      { value: 'bank', label: 'Bank Account', icon: 'bank' },
      { value: 'cash', label: 'Cash', caption: 'Wallet or prepaid balance', icon: 'wallet' }
    ];
    const nonCardKinds = [
      { value: 'Bank Account', label: 'Bank Account', icon: 'bank' },
      { value: 'Cash', label: 'Cash', caption: 'Includes wallets', icon: 'wallet' }
    ];

    function escapeHtml(str) {
      if (!str) return '';
      return String(str).replace(/&/g, '&amp;')
                        .replace(/</g, '&lt;')
                        .replace(/>/g, '&gt;')
                        .replace(/"/g, '&quot;')
                        .replace(/'/g, '&#039;');
    }

    function uiIcon(name, size = '') {
      return '<svg class="ui-icon ' + size + '" aria-hidden="true" focusable="false"><use href="#expenso-icon-' +
        name + '"></use></svg>';
    }

    function setUiIcon(container, name) {
      container.querySelector('use').setAttribute('href', '#expenso-icon-' + name);
    }

    function displayOptionName(value) {
      if (!value) return '';
      return value.replace(/^(?:(?:\\p{Extended_Pictographic}(?:\\uFE0F|\\p{Emoji_Modifier})?(?:\\u200D\\p{Extended_Pictographic}(?:\\uFE0F|\\p{Emoji_Modifier})?)*)|\\p{Regional_Indicator}{2})\\s*/u, '') || value;
    }

    function accountIcon(kind) {
      return kind === 'Credit Card' ? 'card' : kind === 'Cash' ? 'wallet' : 'bank';
    }

    function paymentIcon(name) {
      return name === cashAccount ? 'cash' : accountIcon(accountTypes[name]);
    }

    const categoryIcons = {
      '🏠': 'home', '🏡': 'home', '👨': 'users', '👩': 'users', '👪': 'users', '👥': 'users',
      '💡': 'bolt', '✈': 'plane', '🍱': 'dining', '🍕': 'dining', '🛍': 'shopping',
      '📈': 'chart', '📦': 'box', '🛒': 'cart', '🚗': 'car', '🎁': 'gift'
    };

    function categoryIcon(category) {
      const marker = Array.from(category || '')[0];
      return categoryIcons[marker] || (/^gift(?:s|ings?)?$/i.test(displayOptionName(category).trim()) ? 'gift' : 'tag');
    }

    function showMonthCategories(date) {
      displayedMonth = formatIso(date).slice(0, 7);
      const categories = categoriesByMonth[date.getMonth() + 1] || [];
      const selected = document.getElementById('selectedCategory');
      if (!categories.includes(selected.value)) selected.value = '';
      const message = document.getElementById('categoryAvailability');
      message.hidden = categories.length > 0;
      message.textContent = message.hidden ? '' : 'No categories for ' +
        date.toLocaleDateString('en-GB', { month: 'long', year: 'numeric' }) +
        '. Add categories to this month in Settings, then reload Expenso.';
      clearCardError('categoryCard');
      renderCategoryChips(categories, selected.value);
    }

    function renderCategoryChips(categories, selected) {
      const group = document.getElementById('categoryGroup');
      replaceContents(group, ...categories.map(category => {
        const chip = document.createElement('button');
        chip.type = 'button';
        chip.className = 'chip-btn category-chip py-2 px-2.5 rounded-xl text-xs font-medium text-slate-300';
        chip.classList.toggle('chip-selected', category === selected);
        chip.classList.toggle('text-slate-300', category !== selected);
        chip.setAttribute('aria-pressed', String(category === selected));
        const label = displayOptionName(category);
        chip.title = label;
        chip.innerHTML = uiIcon(categoryIcon(category)) +
          '<span>' + escapeHtml(label) + '</span>';
        chip.onclick = function() { selectCategory(chip, category); };
        return chip;
      }));
    }

    function availableAccounts(mode) {
      return paymentAccounts.filter(name => mode === 'cc_settle'
        ? accountTypes[name] === 'Bank Account' && accountModes[name] === 'bank'
        : accountModes[name] === mode);
    }

    function renderAccountChips() {
      const container = document.getElementById('accountGroup');
      const mode = document.getElementById('selectedPaymentMode').value;
      const visible = availableAccounts(mode);
      const selected = document.getElementById('selectedAccount').value;
      document.getElementById('accountCountBadge').textContent = visible.length;
      replaceContents(container);
      if (!visible.length) {
        if (accountLoadState !== 'ready') return;
        const message = document.createElement('p');
        message.className = 'col-span-2 text-center text-xs text-slate-400 py-2';
        message.textContent = 'No accounts available for this payment type.';
        container.appendChild(message);
        return;
      }
      visible.forEach((name, index) => {
        const button = document.createElement('button');
        const active = name === selected;
        const lastOdd = visible.length % 2 === 1 && index === visible.length - 1;
        button.type = 'button';
        button.className = 'chip-btn account-chip min-w-0 py-2.5 px-3 rounded-xl text-xs font-semibold flex items-center gap-2 ' +
          (lastOdd ? 'col-span-2 ' : '') +
          (active ? 'account-selected text-white' : 'text-slate-300 hover:text-white');
        button.setAttribute('aria-pressed', String(active));
        button.innerHTML = uiIcon(paymentIcon(name)) + '<span>' +
          escapeHtml(displayOptionName(name)) + '</span>';
        button.title = displayOptionName(name);
        button.onclick = function() { selectAccount(name); };
        container.appendChild(button);
      });
    }

    function openAccounts() {
      clearCardError('accountCard');
      document.getElementById('accountAddPanel').reset();
      chooseCardStrategy('newCardStrategy', 'two_part', false);
      populateAccountChoices('newAccountTypeInput', newAccountTypes, 'credit');
      setNewAccountType('credit');
      populateAccountManagementChoices();
      fillEditAccountDetails();
      resetAccountDeletion();
      showAccountActions('Add');
      document.getElementById('accountsDialog').showModal();
      document.getElementById('accountAddTab').focus({ preventScroll: true });
    }

    function populateAccountManagementChoices() {
      const accounts = paymentAccounts.filter(name => name !== cashAccount).map(name => {
        const kind = accountTypes[name];
        return {
          value: name,
          label: displayOptionName(name),
          caption: kind,
          icon: accountIcon(kind)
        };
      });
      const emptyLabel = accountLoadState === 'loading' ? 'Loading accounts…' :
        accountLoadState === 'failed' ? 'Accounts unavailable' : 'No accounts available';
      populateAccountChoices('editAccountSelect', accounts, '', emptyLabel);
      populateAccountChoices('deleteAccountSelect', accounts, '', emptyLabel);
    }

    function closeAccounts() {
      if (!accountSavePending) document.getElementById('accountsDialog').close();
    }

    function showAccountActions(action) {
      for (const tab of document.querySelectorAll('.account-tab')) {
        const active = tab.id === 'account' + action + 'Tab';
        tab.setAttribute('aria-selected', String(active));
        tab.tabIndex = active ? 0 : -1;
        const panel = document.getElementById(tab.getAttribute('aria-controls'));
        panel.hidden = !active;
        if (active) panel.querySelector('.account-form-body').scrollTop = 0;
      }
      showAccountDialogError('');
    }

    function navigateAccountTabs(event) {
      if (!['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) return;
      const tabs = Array.from(event.currentTarget.querySelectorAll('.account-tab'));
      const current = tabs.indexOf(event.target);
      if (current < 0) return;
      event.preventDefault();
      const index = event.key === 'Home' ? 0 : event.key === 'End' ? tabs.length - 1 :
        (current + (event.key === 'ArrowRight' ? 1 : tabs.length - 1)) % tabs.length;
      tabs[index].click();
      tabs[index].focus();
    }

    function populateAccountChoices(id, options, selected = '', emptyLabel = 'No accounts available') {
      const picker = document.getElementById(id + 'Picker');
      picker.dataset.emptyLabel = emptyLabel;
      const trigger = picker.querySelector('summary');
      trigger.setAttribute('aria-disabled', String(!options.length));
      trigger.tabIndex = options.length ? 0 : -1;
      replaceContents(picker.querySelector('.account-picker-options'), ...options.map(option => {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'card-strategy-option account-picker-option';
        button.dataset.value = option.value;
        button.dataset.label = option.label;

        const main = document.createElement('span');
        main.className = 'account-option-main';
        const icon = document.createElement('span');
        icon.className = 'account-option-icon';
        icon.innerHTML = uiIcon(option.icon);
        const copy = document.createElement('span');
        copy.className = 'account-option-copy';
        const label = document.createElement('span');
        label.textContent = option.label;
        copy.appendChild(label);
        if (option.caption) {
          const caption = document.createElement('span');
          caption.className = 'account-option-caption';
          caption.textContent = option.caption;
          copy.appendChild(caption);
        }
        main.append(icon, copy);
        const check = document.createElement('span');
        check.className = 'card-strategy-check';
        check.innerHTML = uiIcon('check', 'ui-icon-sm');
        button.append(main, check);
        button.onclick = function() { chooseAccountChoice(id, option.value, true); };
        return button;
      }));
      chooseAccountChoice(id, selected);
    }

    function chooseAccountChoice(id, value, notify = false) {
      const field = document.getElementById(id);
      const picker = document.getElementById(id + 'Picker');
      const options = [...picker.querySelectorAll('.account-picker-option')];
      const selected = options.find(option => option.dataset.value === value);
      field.value = selected?.dataset.value || '';
      for (const option of options) option.setAttribute('aria-pressed', String(option === selected));
      const text = document.getElementById(id + 'Text');
      text.textContent = selected?.dataset.label || (options.length ? text.dataset.placeholder : picker.dataset.emptyLabel);
      picker.open = false;
      if (notify) {
        picker.querySelector('summary').focus({ preventScroll: true });
        field.dispatchEvent(new Event('change', { bubbles: true }));
      }
    }

    function navigateAccountChoices(event) {
      if (!['ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) return;
      const picker = event.currentTarget;
      const options = [...picker.querySelectorAll('.account-picker-option')];
      if (!options.length) return;
      event.preventDefault();
      picker.open = true;
      const active = options.indexOf(event.target);
      const selected = options.findIndex(option => option.getAttribute('aria-pressed') === 'true');
      let index = selected < 0 ? 0 : selected;
      if (event.key === 'Home') index = 0;
      else if (event.key === 'End') index = options.length - 1;
      else if (active >= 0) index = (active + (event.key === 'ArrowDown' ? 1 : options.length - 1)) % options.length;
      else if (selected < 0 && event.key === 'ArrowUp') index = options.length - 1;
      options[index].focus();
    }

    function showAccountDialogError(message) {
      const error = document.querySelector('.account-form:not([hidden]) .account-form-error');
      error.textContent = message;
      error.hidden = !message;
    }

    document.getElementById('accountsDialog').addEventListener('cancel', function(event) {
      if (accountSavePending) event.preventDefault();
    });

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

    function setNewAccountType(type) {
      const isCard = type === 'credit';
      const cardDetails = document.getElementById('newCardDetailsSection');
      cardDetails.hidden = !isCard;
      cardDetails.disabled = !isCard;
      document.getElementById('newAccountNameInput').placeholder = isCard ? 'e.g. ICICI Coral' :
        type === 'cash' ? 'e.g. Amazon Pay Balance' : 'e.g. ICICI Bank';
      document.getElementById('newCardStrategy').closest('.card-strategy-picker').open = false;
      const suggestions = document.getElementById('newAccountSuggestions');
      replaceContents(suggestions);
      for (const name of isCard ? CARD_SUGGESTIONS : type === 'cash' ? [] : BANK_SUGGESTIONS) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'account-suggestion';
        button.textContent = name;
        button.onclick = function() {
          const input = document.getElementById('newAccountNameInput');
          input.value = name;
          input.focus();
        };
        suggestions.appendChild(button);
      }
    }

    function readAccountCard(prefix) {
      return {
        credit_limit: Number(document.getElementById(prefix + 'CardLimitInput').value),
        statement_day: Number(document.getElementById(prefix + 'CardStmtDayInput').value),
        due_day: Number(document.getElementById(prefix + 'CardDueDayInput').value),
        preferred_strategy: document.getElementById(prefix + 'CardStrategy').value
      };
    }

    function handleAddAccountSubmit() {
      const input = document.getElementById('newAccountNameInput');
      const name = input.value.trim().replace(/^[💳🏦📱]\\s*/u, '').trim();
      if (!name) {
        showAccountDialogError('Enter the name of the payment account.');
        input.focus();
        return;
      }
      if (paymentAccounts.some(account => account.replace(/^[💳🏦📱]\\s*/u, '').trim().toLowerCase() === name.toLowerCase())) {
        showAccountDialogError('An account with this name already exists.');
        input.focus();
        return;
      }
      const type = document.getElementById('newAccountTypeInput').value;
      const choice = newAccountTypes.find(item => item.value === type);
      if (!choice) return showAccountDialogError('Select an account type.');
      const prefix = type === 'credit' ? '💳' : type === 'cash' ? '📱' : '🏦';
      persistAccount({ action: 'add', name: prefix + ' ' + name,
        kind: choice.label, card: type === 'credit' ? readAccountCard('new') : null });
    }

    function resetAccountDeletion() {
      const confirmation = document.getElementById('confirmDeleteAccount');
      const selected = Boolean(document.getElementById('deleteAccountSelect').value);
      confirmation.checked = false;
      confirmation.disabled = !selected;
      document.getElementById('accountRemovalDetails').hidden = !selected;
      showAccountDialogError('');
      updateAccountSubmitButtons();
    }

    function executeAccountRemoval() {
      const name = document.getElementById('deleteAccountSelect').value;
      if (!name || !document.getElementById('confirmDeleteAccount').checked) return;
      persistAccount({ action: 'archive', name }, function() {
        for (const mode of ['bank', 'cash', 'credit']) {
          if (lastPurchaseAccounts[mode] === name) lastPurchaseAccounts[mode] = '';
        }
        if (lastCCSettleBank === name) lastCCSettleBank = '';
        if (lastCCSettleCard === name) lastCCSettleCard = '';
      });
    }

    let accountTypes = {};
    let accountModes = {};
    let cashAccount = "";
    let accountLoadState = 'loading';
    let settingsLoading = false;
    let settingsReady = false;
    let accountSavePending = false;
    let billQuote = null;
    let billQuoteVersion = 0;
    function applyAccounts(settings) {
      accountTypes = Object.fromEntries(settings.accounts.map(item => [item.name, item.type]));
      accountModes = Object.fromEntries(settings.accounts.map(item => [item.name, item.paymentMode]));
      cashAccount = settings.accounts.find(item => item.type === 'Cash' && displayOptionName(item.name).toLowerCase() === 'cash')?.name || '';
      paymentAccounts = settings.accounts.map(item => item.name);
      cardsMetadata = Object.fromEntries(settings.cards.map(item => [item.name, item]));
      accountLoadState = 'ready';
    }

    function updateAccountSubmitButtons() {
      document.getElementById('addAccountSubmit').disabled = accountSavePending;
      document.getElementById('updateAccountSubmit').disabled =
        accountSavePending || !document.getElementById('editAccountSelect').value;
      document.getElementById('deleteAccountSubmit').disabled = accountSavePending ||
        !document.getElementById('deleteAccountSelect').value || !document.getElementById('confirmDeleteAccount').checked;
    }

    function setAccountSavePending(pending) {
      accountSavePending = pending;
      const dialog = document.getElementById('accountsDialog');
      dialog.setAttribute('aria-busy', String(pending));
      for (const body of dialog.querySelectorAll('.account-form-body')) body.inert = pending;
      for (const button of dialog.querySelectorAll('.account-tab, .account-dialog-close')) button.disabled = pending;
      updateAccountSubmitButtons();
    }

    function persistAccount(change, after) {
      if (accountSavePending) return;
      if (typeof google === 'undefined' || !google.script?.run) {
        showAccountDialogError('The tracker connection is unavailable. Reopen the web app and try again.');
        return;
      }
      showAccountDialogError('');
      setAccountSavePending(true);
      const previousCard = cardsMetadata[change.name];
      google.script.run.withFailureHandler(function(error) {
        setAccountSavePending(false);
        showAccountDialogError(error?.message || String(error));
      }).withSuccessHandler(function(settings) {
        setAccountSavePending(false);
        if (settingsReady) {
          applyAccounts(settings);
          if (settings.categoriesByMonth) {
            categoriesByMonth = settings.categoriesByMonth;
            showMonthCategories(paymentCalendar.date);
          }
        } else applyTrackerSettings(settings);
        if (after) after();
        closeAccounts();
        setPaymentMode(document.getElementById('selectedPaymentMode').value || 'expense');
        showAccountConfirmation(change.action, change.name, cardsMetadata[change.name] || previousCard, settings.refreshPending);
      }).saveAccountSetting(change);
    }

    function showAccountConfirmation(action, name, card, refreshPending) {
      const type = card ? 'Card' : 'Payment account';
      const heading = action === 'edit' ? type + ' details saved' :
        type + (action === 'archive' ? ' removed' : ' added');
      let summary = action === 'archive' ? 'Past transactions are still available in your tracker.' :
        'Available in your payment accounts.';
      if (card && action !== 'archive') {
        const limit = card.credit_limit.toLocaleString(window.expensoLocale || 'en-IN');
        const strategy = card.preferred_strategy === 'single_payment' ? 'Single Due-Date Payment' : 'Two-Part Payment';
        summary = 'Limit ' + (window.expensoCurrency || '₹') + limit +
          ' · Statement day ' + card.statement_day + ' · Due day ' + card.due_day + ' · ' + strategy;
      }
      if (refreshPending) summary = 'Saved in Settings. Use Expenso → Refresh Card Activity to finish updating the tracker.';
      showSuccessModal({ accountUpdate: { heading, name, summary } });
    }

    function showPaymentOptionsStatus(message, canRetry = false) {
      document.getElementById('paymentOptionsStatus').classList.toggle('hidden', !message);
      document.getElementById('paymentOptionsMessage').textContent = message;
      document.getElementById('retryPaymentOptions').classList.toggle('hidden', !canRetry);
    }

    function reportSettingsFailure(error) {
      document.getElementById('submitBtn').disabled = true;
      if (accountLoadState !== 'ready') accountLoadState = 'failed';
      if (document.getElementById('accountsDialog').open) populateAccountManagementChoices();
      const details = error?.message || String(error || 'Check the tracker connection.');
      showPaymentOptionsStatus('Could not load payment options. ' + details, true);
    }

    function loadTrackerSettings() {
      if (settingsLoading || settingsReady) return;
      const button = document.getElementById('submitBtn');
      button.disabled = true;
      const runner = typeof google === 'undefined' ? null : google.script?.run;
      if (!runner) {
        reportSettingsFailure('Open Expenso from its web app link.');
        return;
      }
      settingsLoading = true;
      if (accountLoadState !== 'ready') accountLoadState = 'loading';
      showPaymentOptionsStatus('Loading payment options…');
      let finished = false;
      const finish = function() {
        if (finished) return false;
        finished = true;
        clearTimeout(timeout);
        settingsLoading = false;
        return !settingsReady;
      };
      const failed = error => { if (finish()) reportSettingsFailure(error); };
      const timeout = setTimeout(() => failed('The tracker did not respond in time.'), 15000);
      try {
        runner.withFailureHandler(failed).withSuccessHandler(function(settings) {
          if (!finish()) return;
          try {
            applyTrackerSettings(settings);
          } catch (error) {
            reportSettingsFailure(error);
          }
        }).getAppSettings();
      } catch (error) {
        failed(error);
      }
    }

    function applyTrackerSettings(settings) {
      if (!Array.isArray(settings?.accounts) || !Array.isArray(settings.cards) ||
          (!settings.categoriesByMonth && !Array.isArray(settings.categories))) {
        throw new Error('The tracker returned incomplete settings.');
      }
      applyAccounts(settings);
      if (document.getElementById('accountsDialog').open) populateAccountManagementChoices();
      try {
        trackerDateFormat = new Intl.DateTimeFormat('en-GB', {
          timeZone: settings.timeZone, year: 'numeric', month: '2-digit', day: '2-digit'
        });
      } catch (error) {
        if (!(error instanceof RangeError)) throw error;
        trackerDateFormat = null;
      }
      workbookYear = settings.year || trackerToday().getFullYear();
      document.getElementById('workbookYear').textContent = '· ' + workbookYear;
      // The standalone HTML preview can also supply one sample list for all months.
      categoriesByMonth = settings.categoriesByMonth ||
        Object.fromEntries(Array.from({ length: 12 }, (_, i) => [i + 1, settings.categories]));
      displayedMonth = '';
      refreshCalendarToday(true);
      const currency = settings.currencySymbol || '₹';
      document.querySelectorAll('body *').forEach(function(element) {
        for (const node of element.childNodes) {
          if (node.nodeType === 3 && element.tagName !== 'SCRIPT' && element.tagName !== 'STYLE') {
            node.nodeValue = node.nodeValue.split('₹').join(currency);
          }
        }
      });
      window.expensoCurrency = currency;
      window.expensoLocale = settings.locale;
      if (displayedMonth !== formatIso(paymentCalendar.date).slice(0, 7)) showMonthCategories(paymentCalendar.date);
      const selected = document.getElementById('selectedPaymentMode').value;
      const fallback = ['bank', 'cash', 'credit'].find(mode => availableAccounts(mode).length);
      document.getElementById('submitBtn').disabled = false;
      setPaymentMode(selected || fallback || 'bank');
      settingsReady = true;
      showPaymentOptionsStatus('');
    }

    function fillEditAccountDetails() {
      const name = document.getElementById('editAccountSelect').value;
      const isCredit = accountModes[name] === 'credit';
      const nonCard = document.getElementById('editNonCardDetails');
      const credit = document.getElementById('editCreditDetails');
      nonCard.hidden = nonCard.disabled = !name || isCredit;
      credit.hidden = credit.disabled = !isCredit;
      if (isCredit) {
        const card = cardsMetadata[name];
        document.getElementById('editCardLimitInput').value = card?.credit_limit || '';
        document.getElementById('editCardStmtDayInput').value = card?.statement_day || '';
        document.getElementById('editCardDueDayInput').value = card?.due_day || '';
        chooseCardStrategy('editCardStrategy', card?.preferred_strategy || 'two_part', false);
      } else if (name) {
        populateAccountChoices('editNonCardKind', nonCardKinds, accountTypes[name]);
      }
      showAccountDialogError('');
      updateAccountSubmitButtons();
    }

    function saveEditedCardDetails() {
      const name = document.getElementById('editAccountSelect').value;
      if (!name) return;
      const kind = document.getElementById('editNonCardKind').value;
      const card = accountModes[name] === 'credit' ? readAccountCard('edit') : null;
      persistAccount({ action: 'edit', name, kind, card });
    }

    function updateSelectedCardBadge(acc) {
      var badge = document.getElementById('selectedCardInfoBadge');
      if (!badge) return;
      if (!cardsMetadata[acc]) {
        badge.classList.add('hidden');
        return;
      }

      var meta = cardsMetadata[acc];
      var limit = meta.credit_limit;
      var safeCap = Math.round(limit * 0.30);
      var optCap = Math.round(limit * 0.15);
      const ordinal = day => day + (day >= 11 && day <= 13 ? 'th' : ({1:'st', 2:'nd', 3:'rd'}[day % 10] || 'th'));
      const currency = window.expensoCurrency || '₹';
      const locale = window.expensoLocale || 'en-IN';

      var cleanName = displayOptionName(acc);
      var nameEl = document.getElementById('cardBadgeName');
      if (nameEl) nameEl.innerText = cleanName;
      var limEl = document.getElementById('cardBadgeLimit');
      if (limEl) limEl.innerText = 'Limit: ' + currency + limit.toLocaleString(locale);
      var safeEl = document.getElementById('cardBadgeSafeCap');
      if (safeEl) safeEl.innerText = currency + safeCap.toLocaleString(locale);
      var optEl = document.getElementById('cardBadgeOptCap');
      if (optEl) optEl.innerText = currency + optCap.toLocaleString(locale);
      var stmtEl = document.getElementById('cardBadgeStmtDay');
      if (stmtEl) stmtEl.innerText = ordinal(meta.statement_day);
      var dueEl = document.getElementById('cardBadgeDueDay');
      if (dueEl) dueEl.innerText = ordinal(meta.due_day);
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
        setUiIcon(icon, 'warning');
        badge.className = 'text-[9px] font-black uppercase tracking-widest px-2 py-0.5 rounded-md bg-rose-500/20 text-rose-300 border border-rose-500/40';
        progress.className = 'h-full bg-rose-500 w-full';
        hint.innerText = opts.targetCardId ? 'Tap to jump' : '';
        hint.style.display = opts.targetCardId ? 'inline' : 'none';
        if (navigator.vibrate) navigator.vibrate([35, 45, 35]);
      } else if (opts.type === 'success') {
        glow.className = 'absolute -top-10 -left-10 w-28 h-28 rounded-full bg-emerald-500/25 blur-2xl pointer-events-none transition-all duration-500';
        iconWrap.className = 'w-9 h-9 rounded-xl flex items-center justify-center shrink-0 text-base shadow-inner bg-emerald-500/20 border border-emerald-500/40 text-emerald-300 mt-0.5';
        setUiIcon(icon, 'check');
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
          b.innerText = 'Enter Amount';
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
          b.innerText = 'Choose Bank';
        }
      } else if (cardId === 'categoryCard') {
        var b = document.getElementById('categoryCardBadge');
        if (b) {
          b.className = 'text-[9px] font-black uppercase tracking-wider text-rose-300 px-2 py-0.5 rounded-md bg-rose-500/25 border border-rose-500/40 animate-pulse';
          b.innerText = 'Choose Category';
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

    let lastPurchaseMode = 'bank';
    const lastPurchaseAccounts = { bank: '', credit: '', cash: '' };
    var lastCCSettleCard = '';
    var lastCCSettleBank = '';

    function updateBillMode(isBill) {
      document.getElementById('descriptionRow').classList.toggle('hidden', isBill);
      document.getElementById('quickAmountPresets').classList.toggle('hidden', isBill);
      document.getElementById('purchasePaymentModes').classList.toggle('hidden', isBill);
      document.getElementById('dateHeading').textContent = isBill ? 'PAID ON' : 'TRANSACTION DATE';
      document.getElementById('amountHeading').textContent = isBill ? 'CARD PAYMENT AMOUNT' : 'EXPENSE AMOUNT';
      document.getElementById('paymentSourceHeading').textContent = isBill ? 'Card & Payment Source' : 'Payment Method & Source';
      if (!isBill) document.getElementById('amountHelp').textContent = 'Enter the purchase amount';
      document.getElementById('expenseModeBtn').setAttribute('aria-pressed', String(!isBill));
      document.getElementById('modeCCSettleBtn').setAttribute('aria-pressed', String(isBill));
      if (!document.getElementById('submitBtn').disabled) updateSubmitButton(isBill);
    }

    function updateSubmitButton(isBill, pending = false) {
      const button = document.getElementById('submitBtn');
      button.disabled = pending;
      button.classList.toggle('submit-busy', pending);
      setUiIcon(button, pending ? 'loader' : isBill ? 'card' : 'receipt');
      document.getElementById('submitLabel').textContent = pending ?
        'Saving…' : isBill ? 'Record payment' : 'Log expense';
    }

    function setPaymentMode(mode) {
      if (mode === 'expense') mode = lastPurchaseMode;
      clearCardError('accountCard');
      const modeInput = document.getElementById('selectedPaymentMode');
      const wasBill = modeInput.value === 'cc_settle';
      const isBill = mode === 'cc_settle';
      const amount = document.getElementById('amount');
      if (isBill && !wasBill) refreshCalendarToday();
      modeInput.value = mode;
      if (!isBill) lastPurchaseMode = mode;
      if (wasBill !== isBill) {
        amount.value = '';
        billQuote = null;
        billQuoteVersion++;
      }

      updateBillMode(isBill);
      document.getElementById('spendingForCard').classList.toggle('hidden', isBill);
      document.getElementById('spendingForDetails').textContent = mode === 'credit'
        ? 'Included in your card bill and excluded from personal spending.'
        : 'Excluded from your personal spending.';
      chooseSpendingFor(isBill ? '${PERSONAL}' : document.getElementById('spendingFor').value);
      for (const button of document.querySelectorAll('[data-payment-mode]')) {
        button.setAttribute('aria-pressed', String(button.dataset.paymentMode === mode));
      }
      document.getElementById('ccSettleContainer').classList.toggle('hidden', !isBill);
      document.getElementById('accountPickerHeading').textContent = isBill ? 'Paid From Bank' :
        mode === 'credit' ? 'Credit Card' : mode === 'cash' ? 'Cash & Wallets' : 'Bank Account';
      const previous = isBill ? lastCCSettleBank : lastPurchaseAccounts[mode];
      const selected = availableAccounts(mode).includes(previous) ? previous : mode === 'cash' ? cashAccount : '';
      document.getElementById('selectedAccount').value = selected;
      renderAccountChips();

      if (isBill) {
        clearCardError('categoryCard');
        hideSelectedCardBadge();
        const card = cardsMetadata[lastCCSettleCard] ? lastCCSettleCard : '';
        document.getElementById('selectedSettleCC').value = card;
        renderCCSettleChips();
        if (!wasBill || !card) refreshBillQuote();
        else showBillAmount();
      } else {
        amount.readOnly = false;
        amount.classList.remove('opacity-75', 'cursor-not-allowed');
        updateSelectedCardBadge(selected);
      }
    }

    function chooseSpendingFor(value) {
      document.getElementById('spendingFor').value = value;
      const automatic = value === '${SOMEONE_ELSE}';
      const hideCategories = automatic || document.getElementById('selectedPaymentMode').value === 'cc_settle';
      document.getElementById('spendingForHint').classList.toggle('hidden', !automatic);
      document.getElementById('categoryCard').classList.toggle('hidden', hideCategories);
      if (hideCategories) clearCardError('categoryCard');
      for (const button of document.querySelectorAll('[data-spending-for]')) {
        button.setAttribute('aria-pressed', String(button.dataset.spendingFor === value));
      }
    }

    function renderCCSettleChips() {
      const container = document.getElementById('ccSettleChips');
      const cards = Object.keys(cardsMetadata).filter(name => paymentAccounts.includes(name));
      if (!cards.length) {
        container.innerHTML = accountLoadState === 'ready'
          ? '<p class="bill-card-empty">No credit cards configured.</p>' : '';
        return;
      }
      const selected = document.getElementById('selectedSettleCC').value;
      container.innerHTML = cards.map(card => {
        return '<button type="button" class="bill-card-choice" data-card="' + escapeHtml(card) +
          '" aria-pressed="' + (card === selected) + '" onclick="selectSettleCC(this.dataset.card)">' +
          '<span class="bill-card-choice-icon">' + uiIcon('card') + '</span>' +
          '<span>' + escapeHtml(displayOptionName(card)) + '</span></button>';
      }).join('');
    }

    function showBillAmount() {
      const amount = document.getElementById('amount');
      amount.readOnly = true;
      amount.classList.add('opacity-75', 'cursor-not-allowed');
      amount.value = billQuote?.amount > 0 ? billQuote.amount.toFixed(2) : '';
      document.getElementById('amountHelp').textContent = document.getElementById('selectedSettleCC').value
        ? 'Filled from the tracked full balance' : 'Choose a card to load its balance';
    }

    function refreshBillQuote() {
      if (document.getElementById('selectedPaymentMode').value !== 'cc_settle') return;
      const card = document.getElementById('selectedSettleCC').value;
      const date = document.getElementById('txDate').value;
      const status = document.getElementById('billCycleStatus');
      const version = ++billQuoteVersion;
      billQuote = null;
      showBillAmount();
      if (!card || !date) {
        status.textContent = '';
        return;
      }
      status.textContent = 'Checking the full balance…';
      google.script.run.withSuccessHandler(function(result) {
        if (version !== billQuoteVersion) return;
        if (!result?.success) {
          status.textContent = result?.error || 'Could not load the balance.';
          return;
        }
        billQuote = { amount: Number(result.amount), card, date, fingerprint: result.fingerprint };
        status.textContent = billQuote.amount > 0 ?
          'Full balance through ' + friendlyDate.format(paymentCalendar.date) + ' · ' + (window.expensoCurrency || '₹') +
            billQuote.amount.toLocaleString(window.expensoLocale || 'en-IN', {minimumFractionDigits: 2, maximumFractionDigits: 2}) :
          'No unpaid purchases through this payment date.';
        showBillAmount();
      }).withFailureHandler(function() {
        if (version === billQuoteVersion) status.textContent = 'Could not load the balance. Select the card again.';
      }).getCardSettlementQuote({ card, date });
    }

    function selectSettleCC(cardName) {
      lastCCSettleCard = cardName;
      document.getElementById('selectedSettleCC').value = cardName;
      for (const button of document.querySelectorAll('#ccSettleChips [data-card]')) {
        button.setAttribute('aria-pressed', String(button.dataset.card === cardName));
      }
      refreshBillQuote();
      if (navigator.vibrate) navigator.vibrate(10);
    }

    function resetEntry(isBill) {
      lastCCSettleCard = '';
      lastCCSettleBank = '';
      if (isBill) {
        // No selected card means refreshBillQuote clears the previous balance.
        setPaymentMode('cc_settle');
        selectToday();
        clearErrors();
        (document.querySelector('#ccSettleChips button') || document.getElementById('modeCCSettleBtn')).focus();
        return;
      }
      chooseSpendingFor('${PERSONAL}');
      document.getElementById('amount').value = '';
      document.getElementById('description').value = '';
      lastPurchaseAccounts.credit = '';
      lastPurchaseAccounts.bank = '';
      lastPurchaseAccounts.cash = '';
      setPaymentMode('expense');
      document.getElementById('selectedSettleCC').value = '';
      document.getElementById('billCycleStatus').textContent = '';
      document.getElementById('selectedCategory').value = '';
      for (const button of document.querySelectorAll('#categoryGroup button.chip-selected')) {
        button.setAttribute('aria-pressed', 'false');
        button.classList.remove('chip-selected');
        button.classList.add('text-slate-300');
      }
      selectToday();
      clearErrors();
      document.getElementById('amount').focus();
    }

    function selectAccount(name) {
      clearCardError('accountCard');
      const mode = document.getElementById('selectedPaymentMode').value;
      if (!availableAccounts(mode).includes(name)) return;
      if (mode === 'cc_settle') lastCCSettleBank = name;
      else lastPurchaseAccounts[mode] = name;
      document.getElementById('selectedAccount').value = name;
      renderAccountChips();
      if (mode !== 'cc_settle') updateSelectedCardBadge(name);
      if (navigator.vibrate) navigator.vibrate(10);
    }

    function selectCategory(btn, cat) {
      clearCardError('categoryCard');
      var group = document.getElementById('categoryGroup');
      var buttons = group.getElementsByTagName('button');
      for (var i = 0; i < buttons.length; i++) {
        buttons[i].setAttribute('aria-pressed', 'false');
        buttons[i].classList.remove('chip-selected');
        buttons[i].classList.add('text-slate-300');
      }
      btn.setAttribute('aria-pressed', 'true');
      btn.classList.add('chip-selected');
      btn.classList.remove('text-slate-300');
      document.getElementById('selectedCategory').value = cat;

      if (navigator.vibrate) navigator.vibrate(10);
    }

    function handleFormSubmit(e) {
      e.preventDefault();
      if (document.getElementById('submitBtn').disabled) return;

      const mode = document.getElementById('selectedPaymentMode').value;
      const isBill = mode === 'cc_settle';
      const date = document.getElementById('txDate').value;
      const card = isBill ? document.getElementById('selectedSettleCC').value : '';
      let amount = document.getElementById('amount').value;

      if (isBill) {
        if (!card) {
          highlightError('accountCard', 'Select a card', 'Choose the credit card you paid.', 'CARD REQUIRED');
          return;
        }
        if (!billQuote || billQuote.card !== card || billQuote.date !== date || !billQuote.fingerprint) {
          highlightError('accountCard', 'Balance required', 'Load the full balance before recording the payment.', 'BALANCE REQUIRED');
          return;
        }
        if (!(billQuote.amount > 0)) {
          highlightError('accountCard', 'No balance to pay', 'There are no unpaid purchases through this payment date.', 'NO BALANCE');
          return;
        }
        amount = billQuote.amount.toFixed(2);
      } else if (!amount || isNaN(amount) || parseFloat(amount) <= 0) {
        highlightError('amountCard', 'Enter Valid Amount', 'Enter an amount greater than zero.', 'AMOUNT REQUIRED');
        return;
      }

      const account = document.getElementById('selectedAccount').value;
      if (!availableAccounts(mode).includes(account)) {
        const label = isBill ? 'bank' : mode === 'cash' ? 'cash or wallet' : mode === 'credit' ? 'credit card' : 'bank account';
        highlightError('accountCard', 'Select a ' + label, 'Choose an available payment account.', 'ACCOUNT REQUIRED');
        return;
      }

      const spendingFor = isBill ? '${PERSONAL}' : document.getElementById('spendingFor').value;
      const category = isBill ? '' : spendingFor === '${SOMEONE_ELSE}' ? '${OTHER_CATEGORY}' :
        document.getElementById('selectedCategory').value;
      if (!date || Number(date.slice(0, 4)) !== workbookYear || date > formatIso(trackerToday())) {
        highlightError('dateCard', 'Check the date', 'Select a date in ' + workbookYear + ' on or before today.', 'DATE REQUIRED');
        return;
      }
      if (!isBill && spendingFor === '${PERSONAL}' && !categoriesByMonth[Number(date.slice(5, 7))]?.includes(category)) {
        highlightError('categoryCard', 'Select Spending Category', 'Choose a category configured in your tracker.', 'CATEGORY REQUIRED');
        return;
      }

      const description = isBill ? '' : document.getElementById('description').value;
      const fingerprint = JSON.stringify([amount, account, category, date, card, isBill, description, spendingFor, isBill && billQuote.fingerprint]);
      if (window.expensoPending?.fingerprint !== fingerprint) {
        window.expensoPending = { fingerprint, id: globalThis.crypto?.randomUUID?.() ||
          Date.now().toString(36) + '-' + Math.random().toString(36).slice(2) + Math.random().toString(36).slice(2) };
      }
      var payload = {
        id: window.expensoPending.id,
        card: card,
        fingerprint: isBill ? billQuote.fingerprint : '',
        amount: amount,
        account: account,
        paymentMode: mode,
        category: category,
        spendingFor,
        description,
        date: date,
        dateFriendly: document.getElementById('activeDateDisplay').innerText
      };

      updateSubmitButton(isBill, true);

      if (typeof google !== 'undefined' && google.script && google.script.run) {
        const runner = google.script.run
          .withSuccessHandler(function(res) {
            updateSubmitButton(isBill);
            if (!res || !res.success) {
              if (res?.refreshQuote) refreshBillQuote();
              alert(res?.error || 'Could not save this transaction.');
              return;
            }
            window.expensoPending = null;
            if (res.refreshPending) alert('Saved. If card activity has not updated, use Expenso → Refresh Card Activity in the tracker.');
            if (isBill) payload.billRecorded = true;
            else payload.description = res.description || '';
            showSuccessModal(payload);
          })
          .withFailureHandler(function(err) {
            updateSubmitButton(isBill);
            alert('Could not save: ' + err);
          });
        if (isBill) runner.logCreditCardBillPayment(payload);
        else runner.logExpenseFromWebApp(payload);
      } else {
        updateSubmitButton(isBill);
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
      document.getElementById('receiptActionLabel').textContent = account ? 'Done' :
        data.billRecorded ? 'Record Another Bill' : 'Log another expense';
      document.getElementById('receiptBadgeLabel').textContent = account ? 'Accounts updated' :
        data.billRecorded ? 'Payment recorded' : 'Expense recorded';
      if (account) {
        document.getElementById('receiptHeading').textContent = account.heading;
        document.getElementById('receiptAccountName').textContent = displayOptionName(account.name);
        document.getElementById('receiptAccountSummary').textContent = account.summary;
      } else {
        const amount = parseFloat(data.amount) || 0;
        document.getElementById('receiptAmountLabel').textContent = data.billRecorded ? 'PAYMENT AMOUNT' : 'EXPENSE AMOUNT';
        document.getElementById('modalAmount').textContent = amount.toLocaleString(window.expensoLocale || 'en-IN', {
          minimumFractionDigits: 2, maximumFractionDigits: 2
        });
        document.getElementById('modalDate').textContent = data.dateFriendly || data.date;
        document.getElementById('receiptHeading').textContent = data.billRecorded ? 'Full card payment recorded' :
          data.spendingFor === '${SOMEONE_ELSE}' ? 'Purchase for someone else saved' : 'Expense saved';
        document.getElementById('modalCategoryLabel').textContent = data.billRecorded ? 'Credit Card' : 'Category';
        setUiIcon(document.getElementById('receiptCategoryIcon'), data.billRecorded ? 'card' : categoryIcon(data.category));
        document.getElementById('modalCategory').textContent = displayOptionName(data.billRecorded ? data.card : data.category);
        setUiIcon(document.getElementById('receiptPaymentIcon'), paymentIcon(data.account));
        document.getElementById('modalAccount').textContent = displayOptionName(data.account);
        const description = data.billRecorded ? '' : (data.description || '').trim();
        document.getElementById('receiptDetailLabel').textContent = 'Note';
        document.getElementById('modalDescription').textContent = description;
        document.getElementById('modalDescRow').classList.toggle('hidden', !description);
      }

      // 2. Open modal with smooth spring entrance
      clearTimeout(modalCloseTimer);
      var modal = document.getElementById('successModal');
      modal.dataset.receiptType = account ? 'account' : data.billRecorded ? 'bill' : 'expense';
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
      const receiptType = modal.dataset.receiptType;

      modal.classList.remove('opacity-100');
      modal.classList.add('opacity-0');
      if (card) {
        card.classList.remove('scale-100');
        card.classList.add('scale-95');
      }

      modalCloseTimer = setTimeout(function() {
        modal.classList.add('hidden', 'pointer-events-none');
        if (receiptType === 'account') {
          const manage = document.getElementById('manageAccountsBtn');
          (manage.getClientRects().length ? manage : document.getElementById('expenseModeBtn'))
            .focus({ preventScroll: true });
        } else {
          resetEntry(receiptType === 'bill');
        }
      }, 250);
    }
    window.expensoPaymentBootStarted = true;
    document.getElementById('submitBtn').disabled = true;
    try {
      const startup = JSON.parse(document.getElementById('initialTrackerSettings').textContent);
      if (startup?.settings) applyTrackerSettings(startup.settings);
      else if (startup?.error) reportSettingsFailure(startup.error);
      else loadTrackerSettings();
    } catch (error) {
      reportSettingsFailure(error);
    }
  </script>
</body>
</html>
`;
}

function showWebAppDeploymentInstructions_() {
  SpreadsheetApp.getUi().alert("Expenso mobile app",
    "Open Extensions → Apps Script, then Deploy → New deployment → Web app. " +
    "Choose Execute as Me and limit access to yourself. Open the deployment URL on your phone.",
    SpreadsheetApp.getUi().ButtonSet.OK);
}
