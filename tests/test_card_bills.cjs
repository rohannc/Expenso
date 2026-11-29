const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const bills = [];
const rawRows = [];
const scheduled = [];
const events = [];
const properties = new Map();
const syncCalls = { report: 0, drive: 0 };
const trackerId = 'production-tracker';
function makeEvent(title, start, owner, end = new Date(start.getTime() + 30 * 60000)) {
  return {
    deleted: false,
    getTitle: () => title,
    getStartTime: () => start,
    getEndTime: () => end,
    deleteEvent() { this.deleted = true; },
    setTime(nextStart, nextEnd) { start = nextStart; end = nextEnd; },
    getTag: () => owner,
    setTag(_key, value) { owner = value; return this; },
    addPopupReminder() {}
  };
}
const app = vm.createContext({
  Logger: { log() {} },
  PropertiesService: {
    getScriptProperties: () => ({
      getProperty: key => properties.get(key),
      setProperty: (key, value) => properties.set(key, value),
      deleteProperty: key => properties.delete(key)
    })
  },
  LockService: {
    getScriptLock() {
      let held = false;
      return { waitLock() { held = true; }, hasLock() { return held; }, releaseLock() { held = false; } };
    }
  },
  Utilities: {
    formatDate(date, _zone, pattern) {
      const timestamp = date.toISOString();
      if (pattern === 'yyyy-MM') return timestamp.slice(0, 7);
      if (pattern === 'yyyy-MM-dd') return timestamp.slice(0, 10);
      return timestamp.slice(0, 19).replace('T', ' ');
    }
  },
  Session: { getScriptTimeZone: () => 'UTC' },
  CalendarApp: {
    getDefaultCalendar: () => ({
      getEvents: (start, end) => events.filter(event => !event.deleted && event.getStartTime() >= start && event.getStartTime() < end),
      createEvent(title, start, end) {
        const event = makeEvent(title, start, null, end);
        events.push(event);
        scheduled.push(title);
        return event;
      }
    })
  },
  SpreadsheetApp: { flush() {} },
  bills,
  rawRows,
  syncCalls
});

const source = fs.readFileSync(path.join(__dirname, '..', 'scripts', 'ExpensoSync.gs'), 'utf8');
vm.runInContext(source, app);
vm.runInContext(`
  getTracker_ = () => ({ getId: () => 'production-tracker', getSheetByName: () => ({}), getSpreadsheetTimeZone: () => 'UTC' });
  getAppSettings = () => ({
    cards: [{ name: 'Personal Card', due_day: 15, statement_day: 20, preferred_strategy: 'single_payment' }],
    accounts: [{ name: 'Checking', type: 'Bank Account' }, { name: 'Savings', type: 'Bank Account' }],
    categories: [], currencyFormat: '0.00'
  });
  billRows_ = () => bills;
  appendBillRows_ = (_sheet, rows) => bills.push(...rows);
  ledgerRows_ = () => rawRows;
  refreshCardTransactions_ = () => { syncCalls.report++; };
`, app);

const today = new Date();
const due = new Date(today.getFullYear(), today.getMonth() + 1, 12, 9);
const cycle = `${due.getFullYear()}-${String(due.getMonth() + 1).padStart(2, '0')}`;
const title = `[Expenso Remind] Due date: Personal Card (${cycle})`;
const calendarEvent = makeEvent(title, due, trackerId);
const foreignDue = makeEvent(title, due, 'test-tracker');
events.push(calendarEvent, foreignDue);
const date = new Date(today.getFullYear(), today.getMonth(), 1).toISOString().slice(0, 10);
rawRows.push([date, date, 125.75, 'Expense', 'Personal Card', 'Older charge']);
rawRows.push([date, date, 74.25, 'Expense', 'Personal Card', 'Newer charge']);
const payload = {
  id: 'payment-id-test-0001', card: 'Personal Card', account: 'Checking',
  amount: 50, date, confirmedFull: false
};
const log = value => app.logCreditCardBillPayment(value);
assert.equal(app.getCardSettlementQuote(payload).amount, 200);
assert.equal(log({ ...payload, amount: 0 }).success, false);
assert.equal(log({ ...payload, date: '2026-02-30' }).success, false);
assert.equal(log(payload).status, 'Partial');
assert.equal(log(payload).success, true, 'Same request is idempotent');
assert.equal(app.getCardSettlementQuote(payload).amount, 150);
assert.equal(app.syncRecentChanges_().success, true);
assert.equal(calendarEvent.deleted, false, 'A partial payment leaves the due reminder in place');
assert.equal(scheduled.length, 0, 'The short job never schedules reminders');
const full = { ...payload, id: 'payment-id-test-0002', account: 'Savings', confirmedFull: true };
assert.equal(log({ ...full, amount: 200 }).refreshQuote, true, 'A stale quote is rejected');
assert.equal(log({ ...full, amount: 150 }).status, 'Paid');
assert.equal(app.getCardSettlementQuote(payload).amount, 0);
assert.equal(bills.length, 2);
assert.equal(app.billRecord_(bills[0])['Payment Status'], 'Partial');
assert.equal(app.billRecord_(bills[1])['Covered Due Cycles'], '|' + cycle + '|');
assert.equal(properties.get('EXPENSO_SYNC_PENDING'), 'true');
assert.equal(properties.get('EXPENSO_REMINDERS_PENDING'), 'true');
const attribution = app.cardActivity_(rawRows, bills, 'Personal Card').purchases;
assert.deepEqual(Array.from(attribution[0].banks, entry => Array.from(entry)), [['Checking', 5000], ['Savings', 7575]]);
assert.deepEqual(Array.from(attribution[1].banks, entry => Array.from(entry)), [['Savings', 7425]]);
assert.equal(calendarEvent.deleted, false, 'Save returns before Calendar work');

const statementTitle = `[Expenso Remind] Statement date: Personal Card (${cycle})`;
const obsolete = makeEvent(statementTitle, due, trackerId);
const legacy = makeEvent(title, due, null);
const otherCard = makeEvent(`[Expenso Remind] Due date: Another card (${cycle})`, due, trackerId);
const pastReminder = makeEvent(title, new Date(today.getTime() - 60000), trackerId);
events.push(obsolete, legacy, otherCard, pastReminder);

assert.equal(app.syncRecentChanges_().removed, 1);
assert.equal(syncCalls.report, 2);
assert.equal(calendarEvent.deleted, true, 'The short job removes this tracker’s paid due reminder');
assert.equal(scheduled.length, 0, 'Paid reminder cleanup never creates events');
assert.equal(obsolete.deleted, false, 'Statement reminder is outside paid cleanup');
assert.equal(otherCard.deleted, false);
assert.equal(pastReminder.deleted, false);
assert.equal(foreignDue.deleted, false);
assert.equal(legacy.deleted, false);
assert.equal(app.syncRecentChanges_().skipped, true);

// A daily backup runs independently and leaves newly queued view/reminder work for the short job.
vm.runInContext(`
  getOrCreateVaultFolder_ = () => ({ getFiles: () => ({ hasNext: () => false }) });
  getLedgerFile_ = () => ({
    getBlob: () => ({ getDataAsString: () => '' }),
    setContent: () => { syncCalls.drive++; }
  });
  queueTrackerSync_(true);
`, app);
assert.equal(app.syncDailyTransactionsToDriveVault_().success, true);
assert.equal(syncCalls.drive, 1);
assert.equal(syncCalls.report, 2);
assert.equal(properties.get('EXPENSO_SYNC_PENDING'), 'true');
assert.equal(properties.get('EXPENSO_REMINDERS_PENDING'), 'true');
assert.equal(scheduled.length, 0);
assert.equal(app.syncRecentChanges_().success, true);
assert.equal(syncCalls.drive, 1, 'The short job does not touch Drive, even after it is configured');

app.scheduleCreditCardReminders_();
assert.ok(!scheduled.includes(title), 'A paid due cycle is skipped by Calendar scheduling');
assert.ok(scheduled.length > 0, 'Other due reminders still get scheduled');
assert.equal(obsolete.deleted, true, 'Switching to one payment removes the owned statement reminder');
assert.equal(legacy.deleted, false, 'Unowned legacy reminders are retained by default');
assert.equal(app.scheduleCreditCardReminders_().scheduled, 0, 'Repeated reconciliation adds no duplicates');

const original = events.find(event => !event.deleted && event.getTag() === trackerId && event.getStartTime() > today);
const duplicate = makeEvent(original.getTitle(), original.getStartTime(), trackerId);
events.push(duplicate);
assert.equal(app.scheduleCreditCardReminders_().cleaned, 1);
assert.equal(duplicate.deleted, true, 'Duplicate event owned by the tracker is removed');

properties.set('EXPENSO_ADOPT_LEGACY_REMINDERS', 'true');
assert.equal(app.scheduleCreditCardReminders_().cleaned, 1);
assert.equal(legacy.deleted, true, 'Explicit migration reconciles old reminders');
assert.equal(properties.has('EXPENSO_ADOPT_LEGACY_REMINDERS'), false);
assert.equal(foreignDue.deleted, false);
console.log('Apps Script balance quotes, FIFO attribution, separate backup and paid reminder cleanup passed.');

// Card logging writes the source row and refreshes the existing report before returning.
const expenseRows = [];
const reportRows = [["Purchase Date", "Credit Card", "Category", "Description", "Purchase Amount",
  "Paid Amount", "Remaining", "Paid Via Bank"]];
let reportName = 'Card_Transactions';
let reportWrites = 0;
const styledRows = [];
function recordRowStyle(range, sheet, row, column, count, width) {
  for (const method of ['setFontFamily', 'setFontSize', 'setFontColor', 'setFontWeight',
    'setVerticalAlignment', 'setHorizontalAlignments', 'setBorder', 'setWrap']) {
    range[method] = function() { return this; };
  }
  range.setBackgrounds = function(backgrounds) {
    styledRows.push({ sheet, row, column, count, width, backgrounds: JSON.parse(JSON.stringify(backgrounds)) });
    return this;
  };
  return range;
}
const expenseSheet = {
  getLastColumn: () => 11,
  getLastRow: () => expenseRows.length + 1,
  getMaxRows: () => 100,
  setRowHeights() {},
  getRange: (row, column, count, width) => recordRowStyle({
    setNumberFormats() { return this; },
    setValues(values) { expenseRows.push(...values); return this; },
    createTextFinder(id) {
      return { matchEntireCell() { return this; }, findNext() { return expenseRows.find(row => row[8] === id); } };
    }
  }, 'expenses', row, column, count, width)
};
const reportSheet = {
  getLastRow: () => reportRows.length,
  getMaxRows: () => 100,
  setName: name => { reportName = name; },
  setRowHeights() {},
  getRange: (row, column, count, width) => recordRowStyle({
    getValues: () => [reportRows[0]],
    setNumberFormats() { return this; },
    setValues(values) { reportRows.splice(1, reportRows.length - 1, ...values); reportWrites++; return this; }
  }, 'card report', row, column, count, width)
};
const expenseApp = vm.createContext({
  Logger: app.Logger, LockService: app.LockService,
  SpreadsheetApp: { ...app.SpreadsheetApp, BorderStyle: { SOLID: 'SOLID' } },
  PropertiesService: app.PropertiesService, Utilities: app.Utilities,
  expenseRows, expenseSheet,
  getReport: name => name === reportName ? reportSheet : null
});
vm.runInContext(source, expenseApp);
vm.runInContext(`
  getTracker_ = () => ({
    getSheetByName: name => name === 'Raw_Expenses' ? expenseSheet : getReport(name),
    getSpreadsheetTimeZone: () => 'UTC'
  });
  expenseSettings_ = () => ({
    categories: ['Dining'],
    accounts: [{ name: 'Personal Card', type: 'Credit' }, { name: 'Checking', type: 'Bank Account' }],
    currencyFormat: '0.00'
  });
  trackerCards_ = () => [{ name: 'Personal Card' }];
  ledgerRows_ = () => expenseRows;
  billRows_ = () => [];
`, expenseApp);
const expense = {
  id: 'expense-id-test-0001', category: 'Dining', account: 'Personal Card',
  amount: 123.45, date, description: 'Card purchase'
};
assert.equal(expenseApp.logExpenseFromWebApp(expense).success, true);
assert.equal(reportName, 'Credit Card Transactions');
assert.equal(reportRows.length, 2);
assert.deepEqual(Array.from(reportRows[1]), [date, 'Personal Card', 'Dining', 'Card purchase', 123.45, 0, 123.45, '']);
assert.equal(expenseApp.logExpenseFromWebApp(expense).success, true);
assert.equal(expenseRows.length, 1, 'Repeating the same purchase does not duplicate it');
assert.equal(expenseApp.logExpenseFromWebApp({ ...expense, id: 'expense-id-test-0002', account: 'Checking' }).success, true);
assert.equal(reportWrites, 1, 'Bank transactions keep the fast path');
assert.deepEqual(styledRows, [
  { sheet: 'expenses', row: 2, column: 1, count: 1, width: 11, backgrounds: [Array(11).fill('#FAF8FD')] },
  { sheet: 'card report', row: 2, column: 1, count: 1, width: 8, backgrounds: [Array(8).fill('#FAF8FD')] },
  { sheet: 'expenses', row: 3, column: 1, count: 1, width: 11, backgrounds: [Array(11).fill('#F1EDF8')] }
]);

reportRows[0] = ['Another layout'];
const queued = expenseApp.logExpenseFromWebApp({ ...expense, id: 'expense-id-test-0003' });
assert.equal(queued.success, true, 'Report problems never undo a saved expense');
assert.equal(queued.cardReportPending, true);
assert.equal(expenseRows.length, 3);
assert.equal(reportWrites, 1, 'An unrelated report layout stays intact');
console.log('Credit purchase updates and safely renames the card report before confirming the save.');

// Verify default Drive isolation and reject copied or conflicting bindings.
const folders = new Map();
const files = new Map();
const projects = new Map();
let sheetId = 'sheet-prod';
let nextDriveId = 0;
const iterator = values => {
  let i = 0;
  return { hasNext: () => i < values.length, next: () => values[i++] };
};
function newFolder(name) {
  let description = '';
  const id = 'folder-' + ++nextDriveId;
  const entry = { name };
  const folder = {
    getId: () => id,
    getName: () => entry.name,
    setName: value => { entry.name = value; },
    getDescription: () => description,
    setDescription: value => { description = value; },
    getParents: () => iterator([root]),
    getFiles: () => iterator([...files.values()].filter(file => file.folder === folder)),
    getFilesByName: filename => iterator([...files.values()].filter(file =>
      file.folder === folder && file.name === filename
    )),
    createFile(filename, content = '') {
      const id = 'file-' + ++nextDriveId;
      const file = {
        folder, name: filename, getId: () => id, getParents: () => iterator([file.folder]),
        getName: () => file.name, setName: value => { file.name = value; },
        moveTo: destination => { file.folder = destination; },
        getBlob: () => ({ getDataAsString: () => content }),
        setContent: value => { content = value; }
      };
      files.set(id, file);
      return file;
    }
  };
  entry.folder = folder;
  folders.set(id, entry);
  return folder;
}
const root = {
  createFolder: newFolder,
  getFoldersByName: name => iterator([...folders.values()].filter(item => item.name === name).map(item => item.folder))
};
const legacyFolder = newFolder('Expenso_Vault');
const legacyLedger = legacyFolder.createFile('expenso_master_transactions.jsonl', '{"Amount (₹)":42}  \n');
const priorSnapshot = legacyFolder.createFile('expenso_snapshot_2026-11-29.jsonl');
const priorConfig = legacyFolder.createFile('expenso_cards_config.json');
const drive = vm.createContext({
  PropertiesService: {
    getScriptProperties() {
      if (!projects.has(sheetId)) projects.set(sheetId, new Map());
      const props = projects.get(sheetId);
      return { getProperty: key => props.get(key), setProperty: (key, value) => props.set(key, value) };
    }
  },
  DriveApp: {
    createFolder: newFolder,
    getFoldersByName: root.getFoldersByName,
    getFolderById: id => folders.get(id).folder,
    getFileById: id => files.get(id)
  },
  SpreadsheetApp: { getActiveSpreadsheet: () => ({ getId: () => sheetId, getSheetByName: () => null }) },
  LockService: app.LockService,
  Logger: app.Logger,
  MimeType: { PLAIN_TEXT: 'text/plain' }
});
vm.runInContext(source, drive);
const initializeVault = () => vm.runInContext(`
  (() => {
    const folder = getOrCreateVaultFolder_();
    if (!getLedgerFile_(folder)) createLedgerFile_(folder, '');
    return getLedgerFile_(folder).getId();
  })()
`, drive);
const productionLedger = initializeVault();
assert.equal(initializeVault(), productionLedger);
assert.equal(files.get(productionLedger).folder.getName(), 'Expenso Vault');
assert.notEqual(projects.get(sheetId).get('EXPENSO_VAULT_FOLDER_ID'), legacyFolder.getId());
sheetId = 'sheet-review';
const reviewLedger = initializeVault();
assert.notEqual(productionLedger, reviewLedger);
const reviewProps = projects.get(sheetId);
reviewProps.set('EXPENSO_LEDGER_FILE_ID', productionLedger);
assert.throws(initializeVault, /outside this tracker/);
reviewProps.set('EXPENSO_LEDGER_FILE_ID', reviewLedger);
reviewProps.set('EXPENSO_VAULT_FOLDER_ID', projects.get('sheet-prod').get('EXPENSO_VAULT_FOLDER_ID'));
assert.throws(initializeVault, /already belongs to a different tracker/);
sheetId = 'copied-sheet';
projects.set(sheetId, new Map(projects.get('sheet-prod')));
assert.throws(initializeVault, /bound to another spreadsheet/);

sheetId = 'legacy-tracker';
projects.set(sheetId, new Map([
  ['EXPENSO_VAULT_FOLDER_ID', legacyFolder.getId()],
  ['EXPENSO_LEDGER_FILE_ID', legacyLedger.getId()]
]));
assert.equal(initializeVault(), legacyLedger.getId(), 'Existing explicit vault stays connected');
assert.equal(legacyFolder.getName(), 'Expenso Vault');
vm.runInContext(`
  ledgerRows_ = () => [["2026-11-29 17:00:00", "2026-11-28", 123, "Dining", "Bank", "", "", "2026-11", "ledger-test-id", "Expense", ""]];
  billRows_ = () => [];
`, drive);
const firstBackup = drive.syncDailyTransactionsToDriveVault_();
assert.equal(firstBackup.success, true, firstBackup.error);
assert.equal(firstBackup.appended, 1, 'Date of transaction does not prevent catch-up after a missed run');
const content = legacyLedger.getBlob().getDataAsString();
assert.ok(content.startsWith('{"Amount (₹)":42}  \n'), 'Original ledger lines are preserved exactly');
assert.equal(content.trimEnd().split('\n').length, 2);
assert.equal(drive.syncDailyTransactionsToDriveVault_().appended, 0);
assert.equal(legacyLedger.getBlob().getDataAsString(), content);
assert.deepEqual([...files.values()].filter(file => file.folder === legacyFolder), [legacyLedger]);
assert.equal(priorSnapshot.folder.getName(), 'Expenso Vault Archive - legacy-tracker');
assert.equal(priorSnapshot.folder, priorConfig.folder);
console.log('Drive vault ownership, exact folder naming, legacy archiving and idempotent daily append passed.');
