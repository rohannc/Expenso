const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const source = fs.readFileSync(path.join(__dirname, '..', 'scripts', 'ExpensoSync.gs'), 'utf8');
let clock = '2026-12-02T10:00:00Z';
class TrackerDate extends Date {
  constructor(...args) { super(...(args.length ? args : [clock])); }
}

class Sheet {
  constructor(name, headerRow, headers, rows = []) {
    this.name = name;
    this.rows = [...Array.from({ length: headerRow - 1 }, () => []), headers, ...rows];
    this.hidden = [];
    this.writes = [];
    this.valueReads = [];
    this.formats = new Map();
    this.heights = new Map();
    this.charts = [];
    this.chartUpdates = 0;
    this.validation = new Map();
    this.notes = new Map();
  }
  getName() { return this.name; }
  getCharts() { return this.charts; }
  getColumnWidth() { return 120; }
  insertChart(chart) { this.charts.push(chart); }
  newChart() {
    let source;
    let anchor;
    return {
      asColumnChart() { return this; }, addRange(range) { source = range; return this; },
      setNumHeaders() { return this; }, setPosition(_row, column) { anchor = column; return this; },
      setOption() { return this; }, build: () => dashboardChart(anchor, [source])
    };
  }
  updateChart(chart) {
    this.charts = this.charts.map(item => item.anchorColumn === chart.anchorColumn ? chart : item);
    this.chartUpdates++;
  }
  getLastRow() { return this.rows.findLastIndex(row => row.some(value => value !== '' && value != null)) + 1; }
  getMaxRows() { return 1000; }
  getMaxColumns() { return this.name === 'Settings' ? 50 : 26; }
  getRowHeight(row) { return this.heights.get(row) || 24; }
  setRowHeightsForced(row, count, height) {
    for (let i = row; i < row + count; i++) this.heights.set(i, height);
  }
  insertRowsBefore(row, count) {
    this.rows.splice(row - 1, 0, ...Array.from({ length: count }, () => []));
    for (const property of ['formats', 'validation', 'notes']) {
      this[property] = new Map(Array.from(this[property], ([key, value]) => {
        const [cellRow, column] = key.split(':').map(Number);
        return [(cellRow >= row ? cellRow + count : cellRow) + ':' + column, value];
      }));
    }
    this.heights = new Map(Array.from(this.heights, ([cellRow, height]) => [cellRow >= row ? cellRow + count : cellRow, height]));
  }
  hideColumns(first, count = 1) { this.hidden.push([first, count]); }
  getDataRange() {
    return { getFormulas: () => this.rows.map(row => row.map(value => String(value).startsWith('=') ? value : '')) };
  }
  getRange(row, col, count = 1, width = 1) {
    let openEnded = false;
    if (typeof row === 'string') {
      const [, letter, number, endLetter = letter, endNumber = number] = row.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d*))?$/);
      const columnIndex = name => [...name].reduce((sum, c) => sum * 26 + c.charCodeAt(0) - 64, 0);
      col = columnIndex(letter);
      openEnded = endNumber === '';
      count = (openEnded ? this.getMaxRows() : Number(endNumber)) - Number(number) + 1;
      width = columnIndex(endLetter) - col + 1;
      row = Number(number);
    }
    const cells = () => Array.from({ length: count }, (_, i) => Array.from({ length: width }, (_, j) =>
      this.rows[row + i - 1]?.[col + j - 1] ?? ''));
    const a1Column = column => String.fromCharCode(64 + column);
    const range = {
      getA1Notation: () => a1Column(col) + row + ':' + a1Column(col + width - 1) + (openEnded ? '' : row + count - 1),
      getSheet: () => this,
      getRow: () => row,
      getColumn: () => col,
      getLastRow: () => row + count - 1,
      getLastColumn: () => col + width - 1,
      getNumRows: () => count,
      getNumColumns: () => width,
      getValues: () => {
        this.valueReads.push(count * width);
        return cells();
      },
      getValue: () => cells()[0][0],
      getNextDataCell: direction => {
        assert.equal(direction, 'UP');
        for (let candidate = row - 1; candidate > 0; candidate--) {
          if (this.rows[candidate - 1]?.[col - 1]) return this.getRange(candidate, col);
        }
        return this.getRange(1, col);
      },
      getNotes: () => cells().map((entries, i) => entries.map((_, j) => this.notes.get((row + i) + ':' + (col + j)) || '')),
      setNote: note => { this.notes.set(row + ':' + col, note); return range; },
      getFormula: () => String(cells()[0][0]).startsWith('=') ? cells()[0][0] : '',
      getCell: (i, j) => this.getRange(row + i - 1, col + j - 1),
      getFormulas: () => cells().map(values => values.map(value => typeof value === 'string' && value.startsWith('=') ? value : '')),
      getBandings: () => [],
      breakApart: () => range,
      merge: () => range,
      clearDataValidations: () => {
        for (let i = 0; i < count; i++) for (let j = 0; j < width; j++) this.validation.delete((row + i) + ':' + (col + j));
        return range;
      },
      setBorder: () => range,
      getDataValidation: () => this.validation.get(row + ':' + col),
      getNumberFormat: () => this.formats.get(row + ':' + col)?.numberFormat || 'General',
      getNumberFormats: () => cells().map((entries, i) => entries.map((_, j) =>
        this.formats.get((row + i) + ':' + (col + j))?.numberFormat || 'General')),
      setValues: values => {
        this.writes.push({ row, col, width, values });
        values.forEach((entries, i) => {
          this.rows[row + i - 1] ??= [];
          entries.forEach((entry, j) => { this.rows[row + i - 1][col + j - 1] = entry; });
        });
        return range;
      },
      setValue: value => range.setValues([[value]]),
      setFormula: formula => range.setValue(formula),
      setFormulas: values => range.setValues(values),
      copyFormatToRange: (sheet, left, right, first, last) => {
        for (let i = first; i <= last; i++) {
          for (let j = left; j <= right; j++) {
            const template = this.formats.get(row + ':' + (j - left + col));
            const copied = { ...template };
            if (sheet.skipNumberFormatOnCopy) delete copied.numberFormat;
            sheet.formats.set(i + ':' + j, copied);
          }
        }
      },
      clearContent: () => range.setValues(cells().map(entries => entries.map(() => ''))),
      createTextFinder: needle => ({ matchEntireCell() { return this; }, findNext: () => cells().flat().includes(needle) }),
      sort: keys => range.setValues(cells().sort((a, b) => {
        for (const key of keys) {
          const compare = Number(a[key.column - 1]) - Number(b[key.column - 1]);
          if (compare) return key.ascending ? compare : -compare;
        }
        return 0;
      }))
    };
    for (const [method, attribute] of [['setBackgrounds', 'background'], ['setBackground', 'background'],
      ['setFontFamily', 'font'], ['setFontSize', 'fontSize'], ['setFontWeight', 'fontWeight'], ['setFontColor', 'fontColor'],
      ['setHorizontalAlignment', 'alignment'], ['setNumberFormat', 'numberFormat']]) {
      range[method] = value => {
        if (method === 'setNumberFormat' && col === this.typedNumberColumn) {
          throw new Error('This operation is not allowed on cells in typed columns.');
        }
        for (let i = row; i < row + count; i++) {
          for (let j = col; j < col + width; j++) {
            const key = i + ':' + j;
            this.formats.set(key, { ...this.formats.get(key), [attribute]: method === 'setBackgrounds' ? value[i - row][j - col] : value });
          }
        }
        return range;
      };
    }
    range.setDataValidation = rule => {
      if (this.validationError && col === 12) throw new Error(this.validationError);
      this.validation.set(row + ':' + col, rule);
      return range;
    };
    return range;
  }
}

const systems = {
  'All Expenses': new Sheet('All Expenses', 5, ['Date', 'Amount', 'Category', 'Payment Account', 'Account Type', 'Description', 'Recorded At', 'Transaction ID', 'Spending For']),
  'Card Bill Payments': new Sheet('Card Bill Payments', 5, ['Due Cycle', 'Credit Card', 'Statement Through', 'Paid On', 'Amount', 'Paid From', 'Status', 'Recorded At', 'Transaction ID', 'Covered Due Cycles']),
  'Credit Cards': new Sheet('Credit Cards', 5, ['Credit Card', 'Credit Limit', 'Outstanding', 'Available Limit', 'Utilization', 'CIBIL Status', '30% Threshold', '15% Target', 'Statement Day', 'Due Day', 'Next Bill Payment Date', 'Payment Strategy', 'Personal Outstanding', 'Others Outstanding', 'Utilization Bar'], [
    ['Personal Card', 5000, 0, 5000, 0, '', 1500, 750, 20, 10, '', 'Two-Part Payment'], [], ['Portfolio total', 5000]
  ]),
  'Credit Transactions': new Sheet('Credit Transactions', 5, ['Purchase Date', 'Credit Card', 'Category', 'Description', 'Purchase Amount', 'Paid Amount', 'Remaining', 'Paid Via Bank', 'Spending For', 'Transaction ID']),
  Dashboard: new Sheet('Dashboard', 1, ['=SUM(ExpenseLedger[Amount])']),
  Trends: new Sheet('Trends', 1, ['=SUM(ImportedMonths[Actual Spend])']),
  Settings: new Sheet('Settings', 6, ['Category', 'Monthly Budget', '', 'Payment Account', '', 'Payment Account', 'Account Kind', '', 'Preference', 'Value'], [
    ['Dining', 500, '', 'Personal Card', '', 'Checking', 'Bank Account', '', 'Currency Format', 'Indian'],
    ['', '', '', '', '', 'Savings', 'Bank Account', '', 'Currency Symbol', '₹'],
    ['', '', '', '', '', 'Cash', 'Wallet', '', 'Locale', 'en-IN'],
    ['', '', '', '', '', 'Digital Wallet', 'Wallet', '', 'Currency Preview', 1234.5]
  ])
};
const properties = new Map();
const settingsCache = new Map();
let settingsRevision = 0;
let cacheUnavailable = false;
const dashboard = systems.Dashboard;
dashboard.getRange('G4').setValue('December 2026');
dashboard.getRange('B12').setFormula('=REPT("█",4)');
dashboard.getRange('I28').setFormula('=Settings!AH2');
systems.Trends.getRange('A4').setValue(2026);
systems.Settings.getRange('R15001').setFormula('=1');
systems['All Expenses'].formats.set('6:1', { background: '#f4f1fa', numberFormat: 'dd mmm yyyy', font: 'Arial' });
systems.Settings.formats.set('7:4', { background: '#ffffff', font: 'Arial', align: 'left' });
systems.Settings.formats.set('10:8', { numberFormat: '₹0.00' });
systems.Settings.heights.set(7, 32);
systems['Credit Transactions'].formats.set('6:5', { numberFormat: '₹0.00', font: 'Aptos' });
systems['Credit Transactions'].heights.set(6, 27);
const owner = 'final-workbook';
let activeId = owner;
const active = { getId: () => activeId, getSheetByName: name => systems[name], getSpreadsheetTimeZone: () => 'UTC' };
const app = vm.createContext({
  Date: TrackerDate, Logger: { log() {} },
  Utilities: {
    getUuid: () => 'settings-revision-' + ++settingsRevision,
    formatDate(date, zone, format) {
      if (format === 'MMMM yyyy') return new Intl.DateTimeFormat('en-US', { timeZone: zone, month: 'long', year: 'numeric' }).format(date);
      return new Intl.DateTimeFormat('sv-SE', { timeZone: zone }).format(date).slice(0, format === 'yyyy-MM' ? 7 : 10);
    },
    parseDate(date) { return new TrackerDate(date + 'T00:00:00Z'); }
  },
  Session: { getScriptTimeZone: () => 'UTC' },
  HtmlService: {
    createHtmlOutput: content => ({
      content, setTitle() { return this; }, addMetaTag() { return this; },
      setFaviconUrl(url) { this.faviconUrl = url; return this; }
    })
  },
  SpreadsheetApp: {
    getActiveSpreadsheet: () => active, flush() {},
    Direction: { UP: 'UP' },
    BorderStyle: { SOLID: 'SOLID' },
    DataValidationCriteria: { VALUE_IN_RANGE: 'VALUE_IN_RANGE' },
    getUi: () => ({
      alert() {}, ButtonSet: { OK: 1 },
      createMenu: () => ({ addItem() { return this; }, addToUi() {} })
    }),
    newDataValidation: () => ({
      requireValueInList() { this.type = 'VALUE_IN_LIST'; return this; },
      requireValueInRange(range, showDropdown) { this.type = 'VALUE_IN_RANGE'; this.criteria = [range, showDropdown]; return this; },
      setAllowInvalid(value) { this.allowInvalid = value; return this; },
      build() {
        return { getCriteriaType: () => this.type, getCriteriaValues: () => this.criteria, getAllowInvalid: () => this.allowInvalid };
      }
    })
  },
  PropertiesService: { getScriptProperties: () => ({
    getProperty: key => properties.get(key), setProperty: (key, value) => properties.set(key, value),
    deleteProperty: key => properties.delete(key)
  }) },
  CacheService: { getScriptCache() {
    if (cacheUnavailable) throw new Error('Cache temporarily unavailable');
    return {
      get: key => settingsCache.get(key) || null,
      put(key, value, expiry) {
        assert.equal(expiry, 30);
        settingsCache.set(key, value);
      }
    };
  } },
  LockService: { getScriptLock() {
    let held = false;
    return { waitLock() { held = true; }, tryLock() { held = true; return true; }, hasLock() { return held; }, releaseLock() { held = false; } };
  } }
});
vm.runInContext(source, app);
assert.doesNotMatch(source, /DriveApp|Raw_Expenses|Settings_and_Categories|Card_Bill_Payments|localStorage/);
assert.doesNotMatch(source, /CalendarApp|EXPENSO_REMINDERS_PENDING|scheduleCreditCardReminders/);
properties.set('EXPENSO_SHEET_ID', owner);
app.onOpen({ source: active });
const expectedHiddenColumns = {
  'All Expenses': [[8, 1], [10, 17]], 'Card Bill Payments': [[9, 18]], 'Credit Cards': [[16, 11]],
  'Credit Transactions': [[10, 17]], Dashboard: [[13, 14]], Trends: [[16, 11]], Settings: [[16, 35]]
};
const hiddenColumns = () => Object.fromEntries(Object.entries(systems).map(([name, sheet]) => [name, sheet.hidden]));
assert.deepEqual(hiddenColumns(), expectedHiddenColumns);
const defaultIcon = app.doGet().faviconUrl;
assert.match(defaultIcon, /^https:\/\/.*\/expenso_app_icon\.png$/);
assert.ok(systems.Settings.valueReads.length > 0);
assert.ok(systems.Settings.valueReads.every(size => size <= 16), 'Startup reads only the populated Settings tables');
const readsBeforeReload = systems.Settings.valueReads.length;
const liveHtml = app.doGet().content;
assert.equal(systems.Settings.valueReads.length, readsBeforeReload, 'A warm launch reuses the startup settings');
assert.match(liveHtml, /<style id="expenso-utility-styles">[\s\S]*?\.rounded-xl\s*\{/);
assert.doesNotMatch(liveHtml, /<script[^>]+src="https:\/\/cdn\.tailwindcss\.com/);
assert.ok(liveHtml.includes('id="expensoBrandIcon" src="' + defaultIcon + '"'));
const bootPayload = content => JSON.parse(content.match(/id="initialTrackerSettings">([\s\S]*?)<\/script>/)[1]);
assert.deepEqual(bootPayload(liveHtml).settings.accounts.map(account => account.paymentMode), ['credit', 'debit', 'debit', 'cash', 'debit']);
assert.equal(bootPayload(liveHtml).settings.cards[0].name, 'Personal Card');
const extraCategory = systems.Settings.getRange('A40');
extraCategory.setValue('Weekend');
assert.ok(app.getAppSettings().categories.includes('Weekend'), 'Live settings bypass the startup cache');
app.onEdit({ range: extraCategory, source: active });
assert.ok(bootPayload(app.doGet().content).settings.categories.includes('Weekend'), 'Manual Settings edits invalidate startup');
extraCategory.setValue('');
app.onEdit({ range: extraCategory, source: active });
const statementDay = systems['Credit Cards'].getRange('I6');
statementDay.setValue(21);
app.onEdit({ range: statementDay, source: active });
assert.equal(bootPayload(app.doGet().content).settings.cards[0].statement_day, 21);
statementDay.setValue(20);
app.onEdit({ range: statementDay, source: active });
cacheUnavailable = true;
assert.equal(bootPayload(app.doGet().content).settings.cards[0].statement_day, 20, 'Startup reads Sheets when the cache is unavailable');
cacheUnavailable = false;
const specialName = '</script><b>Test Account</b>';
assert.equal(bootPayload(app.getFintechAppHtml_(defaultIcon, { settings: { accounts: [{ name: specialName }] } }))
  .settings.accounts[0].name, specialName);
properties.set('EXPENSO_ICON_URL', 'https://example.invalid/custom.png?size=192&v=2');
const customIcon = app.doGet();
assert.equal(customIcon.faviconUrl, 'https://example.invalid/custom.png?size=192&v=2');
assert.ok(customIcon.content.includes('custom.png?size=192&amp;v=2'));
properties.set('EXPENSO_ICON_URL', 'not-a-png');
assert.equal(app.doGet().faviconUrl, defaultIcon);
properties.delete('EXPENSO_ICON_URL');
assert.equal(app.getAppSettings().locale, 'en-IN');
const modes = Object.fromEntries(app.getAppSettings().accounts.map(account => [account.name, account.paymentMode]));
assert.deepEqual(modes, { 'Personal Card': 'credit', Checking: 'debit', Savings: 'debit', Cash: 'cash', 'Digital Wallet': 'debit' });
const importedSettings = new Sheet('Settings', 6, ['', '', '', 'Payment Account', '', 'Payment Account', 'Account Kind'], [
  ['', '', '', 1234, '', 'Imported Bank', ' bank account '],
  ['', '', '', 'Imported Card', '', 'Cash', 'WALLET']
]);
assert.deepEqual(Array.from(app.accountRoster_(importedSettings), account => [account.name, account.type]), [
  ['Imported Card', 'Credit'], ['Imported Bank', 'Bank Account'], ['Cash', 'Wallet']
]);
assert.equal(app.syncDailyTransactionsToDriveVault_().skipped, true);
const initialDashboardWrites = dashboard.writes.length;
const html = app.getFintechAppHtml_();
const script = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].at(-1)[1];
new vm.Script(script);
assert.deepEqual([...html.matchAll(/data-payment-mode="([^"]+)"/g)].map(match => match[1]), ['cash','credit','debit']);
assert.match(html, /id="accountsDialog"/);
assert.match(html, /id="retryPaymentOptions"[^>]*onclick="loadTrackerSettings\(\)"/);
assert.match(html, /data-spending-for="Personal" aria-pressed="true"/);
assert.match(html, /data-spending-for="For Someone Else" aria-pressed="false"/);
assert.doesNotMatch(html.match(/<button\b[^>]*\bid="manageAccountsBtn"[^>]*>/)[0], /\bdisabled\b/);
const browser = vm.createContext({ sample: app.getAppSettings() });
function clientFunction(name) {
  const start = script.indexOf('    function ' + name + '(');
  assert.ok(start >= 0);
  return script.slice(start, script.indexOf('\n    }', start) + 6);
}
vm.runInContext([
  "let paymentAccounts, accountTypes, accountModes, cashAccount, cardsMetadata;",
  clientFunction('availableAccounts'), clientFunction('applyAccounts'), 'applyAccounts(sample);'
].join('\n'), browser);
for (const [mode, names] of Object.entries({
  cash: ['Cash'], credit: ['Personal Card'], debit: ['Checking', 'Savings', 'Digital Wallet'], cc_settle: ['Checking', 'Savings']
})) {
  assert.deepEqual(Array.from(browser.availableAccounts(mode)), names);
}

activeId = 'copied-workbook';
assert.throws(app.getAppSettings, /another spreadsheet/);
activeId = owner;
dashboard.getRange('G4').setValue('November 2026');
app.onEdit({ range: dashboard.getRange('G4'), source: active });
assert.equal(properties.has('EXPENSO_SYNC_PENDING'), false);

function expense(id, date, amount, account = 'Personal Card') {
  return { id: 'expense-record-' + id, date, amount, account, category: 'Dining', description: 'Test purchase' };
}
const first = { ...expense('0001', '2026-11-15', 125.75), paymentMode: 'credit' };
assert.equal(app.logExpenseFromWebApp({ ...first, paymentMode: 'debit' }).success, false);
assert.equal(app.logExpenseFromWebApp(first).success, true);
assert.equal(app.logExpenseFromWebApp(first).success, true);
assert.equal(app.logExpenseFromWebApp(expense('0002', '2026-11-20', 74.25)).success, true);
assert.equal(app.logExpenseFromWebApp(expense('0003', '2026-11-29', 40)).success, true);
assert.equal(app.logExpenseFromWebApp(expense('0004', '2026-11-02', 5, 'Checking')).success, true);
assert.equal(app.logExpenseFromWebApp(expense('0005', '2026-02-30', 10)).success, false);
assert.equal(app.logExpenseFromWebApp(expense('0006', '2026-11-30', 0.001)).success, false);
const expenses = systems['All Expenses'].rows.slice(5);
assert.equal(expenses.length, 4);
assert.deepEqual(expenses.map(row => row[7]), ['expense-record-0003', 'expense-record-0002', 'expense-record-0001', 'expense-record-0004']);
assert.equal(systems['Credit Transactions'].rows.slice(5).length, 3);
assert.deepEqual(systems['All Expenses'].formats.get('9:1'), { ...systems['All Expenses'].formats.get('6:1'), background: '#f4f1fa' });
assert.deepEqual(systems['Credit Transactions'].formats.get('8:5'), systems['Credit Transactions'].formats.get('6:5'));
assert.equal(systems['Credit Transactions'].formats.get('7:5').background, '#f4f1fa');
assert.equal(systems['Credit Transactions'].formats.get('8:8').alignment, 'right');
assert.equal(systems['Credit Transactions'].getRowHeight(8), 27);
for (const row of [6, 7, 8, 9]) {
  assert.equal(systems['All Expenses'].getRange(`A${row}`).getNumberFormat(), 'dd mmm yyyy');
  assert.equal(systems['All Expenses'].getRange(`B${row}`).getNumberFormat(), '"₹"#,##0.00');
  assert.equal(systems['All Expenses'].getRange(`G${row}`).getNumberFormat(), 'dd mmm yyyy hh:mm:ss');
}
for (const row of [6, 7, 8]) {
  assert.deepEqual(systems['Credit Transactions'].getRange(`E${row}:G${row}`).getNumberFormats(), [[
    '"₹"#,##0.00', '"₹"#,##0.00', '"₹"#,##0.00'
  ]]);
  assert.equal(systems['Credit Transactions'].getRange(`A${row}`).getNumberFormat(), 'dd mmm yyyy');
}
assert.deepEqual(expenses.map(row => row[4]), ['Credit Account', 'Credit Account', 'Credit Account', 'Debit Account']);
assert.ok(expenses[0][6] instanceof Date);
assert.equal(expenses[0][5], 'Test purchase');
assert.equal(systems['Credit Transactions'].rows[5][7], 'Not Paid Yet');
assert.match(systems['Credit Cards'].getRange('C6').getFormula(), /'Credit Transactions'!\$G:\$G/);
assert.equal(dashboard.getRange('B12').getFormula(), '=REPT("█",4)');
assert.equal(dashboard.getRange('I28').getFormula(), '=Settings!AH2');

const request = { card: 'Personal Card', date: '2026-12-01' };
assert.equal(app.getAppSettings().timeZone, 'Asia/Kolkata');
clock = '2026-11-30T20:30:00Z';
assert.equal(app.getCardSettlementQuote(request).success, true, 'The Indian tracker has reached December even if the imported spreadsheet is on UTC');
clock = '2026-12-02T10:00:00Z';
assert.match(app.getCardSettlementQuote({ ...request, card: 'Removed Card' }).error, /card is unavailable/);
assert.equal(app.getCardSettlementQuote({ ...request, date: '2026-11-31' }).error, 'Choose a valid payment date.');
assert.match(app.getCardSettlementQuote({ ...request, date: '2026-12-03' }).error, /on or before 2026-12-02/);
const todayQuote = app.getCardSettlementQuote(request);
assert.equal(todayQuote.statementThrough, '2026-12-01');
assert.equal(todayQuote.cycle, '2026-12');
assert.equal(todayQuote.amount, 240, 'The default includes purchases through the payment date');
assert.equal(app.getCardSettlementQuote({ ...request, date: '2026-12-02' }).statementThrough, '2026-12-02');
const quote = app.getCardSettlementQuote({ ...request, statementThrough: '2026-11-20' });
assert.equal(quote.statementThrough, '2026-11-20');
assert.equal(quote.cycle, '2026-12');
assert.equal(quote.amount, 200, 'Post-statement purchases are excluded from the quote');
assert.equal(app.getCardSettlementQuote({ ...request, statementThrough: '2026-12-03' }).success, false);
assert.throws(() => app.saveAccountSetting({ action: 'archive', name: 'Personal Card' }), /outstanding balance/);
const partial = { ...request, statementThrough: quote.statementThrough, account: 'Checking', amount: 50, id: 'payment-record-0001' };
assert.equal(app.logCreditCardBillPayment({ ...partial, account: 'Digital Wallet' }).success, false);
assert.equal(app.logCreditCardBillPayment(partial).status, 'Partial');
assert.equal(app.logCreditCardBillPayment(partial).status, 'Partial');
assert.equal(app.getCardSettlementQuote({ ...request, statementThrough: quote.statementThrough }).amount, 150);
const full = { ...partial, account: 'Savings', confirmedFull: true, id: 'payment-record-0002' };
assert.equal(app.logCreditCardBillPayment({ ...full, amount: 200 }).refreshQuote, true);
assert.equal(app.logCreditCardBillPayment({ ...full, amount: 150 }).status, 'Paid');
assert.equal(app.logCreditCardBillPayment({ ...full, amount: 150 }).success, true);
assert.equal(app.logCreditCardBillPayment({ ...full, amount: 150, statementThrough: '2026-11-21' }).success, false);
assert.equal(app.getCardSettlementQuote({ ...request, statementThrough: quote.statementThrough }).amount, 0);
assert.equal(app.getCardSettlementQuote(request).amount, 40);
assert.equal(app.getCardSettlementQuote({ ...request, statementThrough: '2026-11-30' }).amount, 40);
assert.equal(systems['All Expenses'].rows.slice(5).reduce((total, row) => total + row[1], 0), 245);
const payments = systems['Card Bill Payments'].rows.slice(5);
assert.equal(payments.length, 2);
assert.deepEqual(Array.from(payments[1].slice(0, 7), value => value instanceof Date ? value.toISOString().slice(0, 10) : value),
 ['2026-12', 'Personal Card', '2026-11-20', '2026-12-01', 150, 'Savings', 'Paid']);
assert.equal(payments[1][8], 'payment-record-0002');
assert.equal(payments[1][9], '|2026-12|');
for (const row of [6, 7]) {
  const register = systems['Card Bill Payments'];
  assert.equal(register.getRange(`A${row}`).getNumberFormat(), '@');
  assert.deepEqual(register.getRange(`C${row}:E${row}`).getNumberFormats(), [['dd mmm yyyy', 'dd mmm yyyy', '"₹"#,##0.00']]);
  assert.equal(register.getRange(`H${row}`).getNumberFormat(), 'dd mmm yyyy hh:mm:ss');
  assert.ok(payments[row - 6][7] instanceof Date);
}
const report = systems['Credit Transactions'].rows.slice(5);
assert.equal(report[0][6], 40);
assert.equal(report[0][7], 'Not Paid Yet');
assert.equal(report[2][7], 'Checking (50.00) · Savings (75.75)');
report[0][6] = 0;
assert.equal(app.syncTrackerNow_().success, true);
assert.equal(systems['Credit Transactions'].rows[5][6], 40, 'The sheet-only refresh can rebuild card activity');
assert.equal(app.syncRecentChanges_().skipped, true);
assert.equal(app.logCreditCardBillPayment({ ...partial, date: '2026-11-30', id: 'payment-record-0003', amount: 151 }).success,
  false, 'A backdated payment cannot overlap a payment already recorded');

assert.equal(app.logCreditCardBillPayment({ ...full, date: '2026-12-02', statementThrough: '2026-12-02',
  id: 'payment-record-0004', amount: 40 }).status, 'Paid');
assert.equal(app.syncRecentChanges_().success, true);

const details = { credit_limit: 10000, statement_day: 31, due_day: 5, preferred_strategy: 'single_payment' };
assert.throws(() => app.saveAccountSetting({ action: 'add', name: '💳 checking', card: details }), /already has this name/);
const cardsSheet = systems['Credit Cards'];
const spacerStyle = { background: '#ffffff' };
const totalStyle = { background: '#ddd6ea', font: 'Arial', fontWeight: 'bold', verticalAlignment: 'middle' };
for (let column = 1; column <= 15; column++) {
  cardsSheet.formats.set('6:' + column, { background: '#ffffff', font: 'Arial', fontSize: 10 });
}
const cardNumberFormats = { 2: '"₹"#,##0.00', 3: '"₹"#,##0.00', 4: '"₹"#,##0.00', 5: '0.0%',
  7: '"₹"#,##0.00', 8: '"₹"#,##0.00', 11: 'dd mmm yyyy', 13: '"₹"#,##0.00', 14: '"₹"#,##0.00' };
for (const [column, numberFormat] of Object.entries(cardNumberFormats)) {
  cardsSheet.formats.get('6:' + column).numberFormat = numberFormat;
}
cardsSheet.formats.set('7:1', spacerStyle);
cardsSheet.formats.set('8:1', totalStyle);
cardsSheet.heights.set(6, 28);
cardsSheet.heights.set(7, 20);
cardsSheet.heights.set(8, 28);

assert.ok(app.saveAccountSetting({ action: 'add', name: 'New Card', card: details }).cards.some(card => card.name === 'New Card'));
assert.deepEqual(systems.Settings.formats.get('8:4'), { ...systems.Settings.formats.get('7:4'), background: '#f4f1fa' });
assert.equal(systems.Settings.getRowHeight(8), 32);
assert.equal(cardsSheet.rows[6][11], 'Single Due-Date Payment');
assert.equal(cardsSheet.rows[6][10], app.nextBillPaymentFormula_(7));
assert.match(cardsSheet.rows[6][10], /\$L7="Two-Part Payment".*TODAY\(\)\+5.*TODAY\(\)\+20/);
for (let column = 1; column <= 15; column++) {
  assert.deepEqual(cardsSheet.formats.get('7:' + column), { ...cardsSheet.formats.get('6:' + column), background: '#f4f1fa' });
}
assert.equal(cardsSheet.getRowHeight(7), 28);
assert.deepEqual(cardsSheet.formats.get('8:1'), spacerStyle);
assert.equal(cardsSheet.getRowHeight(8), 20);
assert.deepEqual(cardsSheet.formats.get('9:1'), totalStyle);
assert.equal(cardsSheet.getRowHeight(9), 28);
assert.equal(cardsSheet.rows[6].length, 15);
assert.equal(cardsSheet.rows[8][1], '=SUM(B6:B7)');
assert.equal(cardsSheet.getRange('N9').getFormula(), '=SUM(N6:N7)');
assert.match(cardsSheet.getRange('N7').getFormula(), /'Credit Transactions'!\$I:\$I,"For Someone Else"/);
assert.equal(cardsSheet.getRange('L7').getDataValidation().getCriteriaType(), 'VALUE_IN_LIST');
cardsSheet.skipNumberFormatOnCopy = true;
assert.ok(app.saveAccountSetting({ action: 'edit', name: 'New Card', card: { ...details, credit_limit: '10000.50', due_day: 8 } })
  .cards.some(card => card.credit_limit === 10000.5 && card.due_day === 8));
assert.equal(cardsSheet.getRange('B7').getValue(), 10000.5);
assert.equal(cardsSheet.getRange('B7').getNumberFormat(), '"₹"#,##0.00');
cardsSheet.skipNumberFormatOnCopy = false;
assert.ok(!app.saveAccountSetting({ action: 'archive', name: 'New Card' }).cards.some(card => card.name === 'New Card'));

const blankCards = new Sheet('Credit Cards', 5, cardsSheet.rows[4], [['', '', '=IF(A6="","",0)'], [], ['Portfolio total', '=SUM(B6:B6)']]);
blankCards.heights.set(6, 28);
blankCards.heights.set(7, 20);
const blankTracker = { getSheetByName: () => blankCards };
app.saveCardDetails_(blankTracker, 'First Card', details);
assert.equal(blankCards.getRange('A6').getValue(), 'First Card');
assert.equal(blankCards.formats.get('6:1').background, '#ffffff');
assert.equal(blankCards.getRange('A8').getValue(), 'Portfolio total');
app.saveCardDetails_(blankTracker, 'Second Card', details);
app.saveCardDetails_(blankTracker, 'Third Card', details);
assert.equal(blankCards.getRange('A8').getValue(), 'Third Card');
assert.equal(blankCards.formats.get('7:1').background, '#f4f1fa');
assert.equal(blankCards.formats.get('8:1').background, '#ffffff');
assert.equal(blankCards.getRowHeight(8), 28);
assert.equal(blankCards.getRange('A9').getValue(), '');
assert.equal(blankCards.getRowHeight(9), 20);
assert.equal(blankCards.getRange('B10').getFormula(), '=SUM(B6:B8)');

const shortMonth = app.statementQuote_([], [], { name: 'New Card', statement_day: 31, due_day: 5 }, '2026-03-05', '');
assert.equal(shortMonth.statementThrough, '2026-03-05');
assert.equal(shortMonth.cycle, '2026-03');

assert.equal(systems.Settings.getRange('D8').getValue(), 'New Card', 'Archiving keeps the historical classification lookup');
assert.match(systems.Settings.getRange('D8').getNotes()[0][0], /archived payment account/);
assert.ok(app.saveAccountSetting({ action: 'add', name: 'New Card', card: details }).cards.some(card => card.name === 'New Card'));
assert.equal(systems.Settings.getRange('D8').getNotes()[0][0], '');
assert.ok(!bootPayload(app.doGet().content).settings.accounts.some(account => account.name === 'New Bank'));
assert.ok(app.saveAccountSetting({ action: 'add', name: 'New Bank' }).accounts.some(account => account.name === 'New Bank' && account.paymentMode === 'debit'));
assert.ok(bootPayload(app.doGet().content).settings.accounts.some(account => account.name === 'New Bank'));
assert.equal(systems.Settings.getRange('F11').getValue(), 'New Bank');
assert.equal(systems.Settings.getRange('G11').getValue(), 'Bank Account');
app.saveAccountSetting({ action: 'edit', name: 'New Bank', kind: 'Wallet' });
assert.equal(systems.Settings.getRange('G11').getValue(), 'Wallet');
app.saveAccountSetting({ action: 'archive', name: 'New Bank' });
assert.equal(systems.Settings.getRange('F11').getValue(), 'New Bank');
assert.ok(!app.getAppSettings().accounts.some(account => account.name === 'New Bank'));
assert.ok(!bootPayload(app.doGet().content).settings.accounts.some(account => account.name === 'New Bank'));

// Simulate an imported native table and the card row left by a failed older deployment.
cardsSheet.skipNumberFormatOnCopy = true;
cardsSheet.validationError = 'This operation is not allowed on cells in typed columns.';
cardsSheet.insertRowsBefore(8, 1);
cardsSheet.getRange('A8:L8').setValues([['Existing Partial Card', 3000, 0, 3000, 0, 'No spends', 900, 450, 15, 5, 46372, 'Two-Part Payment']]);
const recovered = app.saveAccountSetting({ action: 'add', name: 'Existing Partial Card', card: { ...details, credit_limit: 3000 } });
assert.ok(recovered.cards.some(card => card.name === 'Existing Partial Card' && card.credit_limit === 3000));
assert.equal(cardsSheet.getRange('A8').getValue(), 'Existing Partial Card');
assert.equal(cardsSheet.getRange('A9').getValue(), '');
assert.equal(cardsSheet.getRange('A10').getValue(), 'Portfolio total');

const added = app.saveAccountSetting({ action: 'add', name: 'Native Table Card', card: details });
assert.ok(added.cards.some(card => card.name === 'Native Table Card'));
assert.equal(cardsSheet.getRange('A9').getValue(), 'Native Table Card');
assert.equal(cardsSheet.getRange('L9').getValue(), 'Single Due-Date Payment');
assert.equal(cardsSheet.getRange('B11').getFormula(), '=SUM(B6:B9)');
for (const row of [8, 9]) {
  for (const [column, numberFormat] of Object.entries(cardNumberFormats)) {
    assert.equal(cardsSheet.getRange(row, Number(column)).getNumberFormat(), numberFormat);
  }
}

cardsSheet.validationError = 'Unexpected Sheets error';
assert.throws(() => app.saveAccountSetting({ action: 'add', name: 'Retry Card', card: details }), /Unexpected Sheets error/);
assert.equal(cardsSheet.getRange('A10').getValue(), '');
assert.ok(!app.getAppSettings().cards.some(card => card.name === 'Retry Card'));
cardsSheet.validationError = null;
assert.ok(app.saveAccountSetting({ action: 'add', name: 'Retry Card', card: details }).cards.some(card => card.name === 'Retry Card'));
assert.equal(cardsSheet.getRange('A10').getValue(), 'Retry Card');

cardsSheet.typedNumberColumn = 11;
assert.throws(() => app.saveAccountSetting({ action: 'add', name: 'Blocked Date Card', card: details }), /blocked custom formatting in Credit Cards/);
assert.equal(cardsSheet.getRange('A11').getValue(), '');
assert.ok(!app.getAppSettings().cards.some(card => card.name === 'Blocked Date Card'));
cardsSheet.typedNumberColumn = null;

assert.equal(app.logExpenseFromWebApp({ ...expense('0007', '2026-12-02', 8, 'Cash'), paymentMode: 'cash' }).success, true);
assert.equal(systems['All Expenses'].getRange('E6').getValue(), 'Debit Account');
const logged = systems['All Expenses'].getRange('A6');
app.onEdit({ range: logged, source: active });
assert.equal(properties.get('EXPENSO_SYNC_PENDING'), 'true');
assert.equal(app.syncRecentChanges_().success, true);

const mixedCard = 'Native Table Card';
const personalCharge = expense('0008', '2026-12-01', 3000, mixedCard);
const otherCharge = { ...expense('0009', '2026-12-01', 2000, mixedCard), spendingFor: 'For Someone Else' };
assert.equal(app.logExpenseFromWebApp({ ...otherCharge, account: 'Checking' }).success, false);
assert.equal(app.logExpenseFromWebApp(personalCharge).success, true);
assert.equal(app.logExpenseFromWebApp(otherCharge).success, true);
assert.equal(app.logExpenseFromWebApp(otherCharge).success, true);
const mixedLedger = systems['All Expenses'].rows.filter(row => row[3] === mixedCard);
assert.deepEqual(mixedLedger.map(row => row[8]).sort(), ['For Someone Else', 'Personal']);
assert.equal(mixedLedger.filter(row => row[8] === 'Personal').reduce((sum, row) => sum + row[1], 0), 3000);
const mixedQuote = app.getCardSettlementQuote({ card: mixedCard, date: '2026-12-02', statementThrough: '2026-12-02' });
assert.equal(mixedQuote.amount, 5000);
const bill = app.logCreditCardBillPayment({ card: mixedCard, date: '2026-12-02', statementThrough: '2026-12-02',
  account: 'Checking', amount: mixedQuote.amount, confirmedFull: true, id: 'payment-record-0005' });
assert.equal(bill.status, 'Paid');
const mixedReport = systems['Credit Transactions'].rows.filter(row => row[1] === mixedCard);
assert.equal(mixedReport.length, 2);
assert.deepEqual(mixedReport.map(row => row[6]), [0, 0]);
assert.deepEqual(mixedReport.map(row => row[7]).sort(), ['Checking (2000.00)', 'Checking (3000.00)']);
assert.deepEqual(mixedReport.map(row => row[9]).sort(), [personalCharge.id, otherCharge.id]);
for (const row of mixedReport) assert.match(row[8], /COUNTIFS\('All Expenses'!\$H:\$H,\$J\d+,'All Expenses'!\$I:\$I,"For Someone Else"\)/);

assert.equal(dashboard.writes.length, initialDashboardWrites + 1, 'Only the test changed the selected month. App operations never write the Dashboard.');
assert.deepEqual(hiddenColumns(), expectedHiddenColumns, 'Web app operations do not change column visibility.');
console.log('Current workbook logging, statement payments, payment date formulas, and account management passed.');
