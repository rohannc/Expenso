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
    this.validation = new Map();
    this.notes = new Map();
  }
  getName() { return this.name; }
  getRangeList(addresses) {
    return { setValue: value => {
      for (const ref of addresses) {
        this.getRange(ref).setValue(value);
        if (this.interruptLinks) {
          this.interruptLinks = false;
          throw new Error('Interrupted link write');
        }
      }
    } };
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
        const values = cells();
        // Simulate the ID-based formulas after a credit view rebuild.
        if (this.name === 'Credit Card Transactions' && col === 1 && width >= 9) {
          for (const line of values) {
            if (!String(line[0]).startsWith('=')) continue;
            const original = systems['All Expenses'].rows.find(item => item[8] === line[7]);
            if (!original) continue;
            for (const [index, field] of [0, 3, 2, 5, 1, 6].entries()) line[index] = original[field];
            line[8] = original[9];
            line[6] = line[8] ? systems['Credit Bill Payments'].rows.find(item => item[6] === line[8])?.[4] : 'Not Paid Yet';
          }
        }
        return values;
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
      createTextFinder: needle => ({ matchEntireCell() { return this; }, findNext: () => {
        const index = cells().findIndex(entries => entries.includes(needle));
        return index < 0 ? null : this.getRange(row + index, col);
      } }),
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
    range.getDataValidations = () => cells().map((line, i) =>
      line.map((_, j) => this.validation.get((row + i) + ':' + (col + j)) || null));
    range.setDataValidations = rules => {
      if (this.validationError && col === 5) throw new Error(this.validationError);
      assert.equal(rules.length, count);
      rules.forEach((line, i) => {
        assert.equal(line.length, width);
        line.forEach((rule, j) => this.validation.set((row + i) + ':' + (col + j), rule));
      });
      return range;
    };
    range.setDataValidation = rule => range.setDataValidations(Array.from({ length: count }, () => Array(width).fill(rule)));
    return range;
  }
}

// Synthetic annual tracker. No local workbook or private entries are required.
const settings = new Sheet('Settings', 6, ['Currency Format', 'Indian', '', 'Locale', 'en-IN', '', 'Workbook Year', 2026], [
  ['Currency Symbol', '₹', '', 'Tracker Time Zone', 'Asia/Kolkata'],
  ['', '', '', '', '', '', 'Reporting Cutoff', 46000],
  [], [],
  ['Credit Cards', '', '', '', '', '', 'Bank Accounts', '', '', 'Cash & Digital Wallet'],
  ['Credit Card', 'Credit Limit', 'Statement Day', 'Due Day', 'Payment Strategy', '', 'Account Name', 'Account Type', '', 'Account Name', 'Account Type'],
  ['Personal Card', 5000, 20, 10, 'Two-Part Payment', '', 'Checking', 'Bank Account', '', 'Cash', 'Cash'],
  ['', '', '', '', '', '', 'Savings', 'Bank Account', '', 'Digital Wallet', 'Cash'],
  [], [], [], [], ['Imported Monthly Totals'], [], ['Monthly Categories & Budgets']
]);
const months = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
for (const month of months) {
  settings.rows.push([month + ' · Category & Budget'], ['Category', 'Monthly Budget'],
    month === 'November' ? ['Dining', 500] : month === 'December' ? ['Travel', 800] : [], [], ['Total']);
}

const ledger = new Sheet('All Expenses', 5, ['Date', 'Amount', 'Category', 'Payment Account', 'Payment Account Type',
  'Description', 'Spending For', 'Recorded At', 'Transaction ID', 'Bill Payment ID']);
const bills = new Sheet('Credit Bill Payments', 5, ['Due Cycle', 'Credit Card', 'Payment Date', 'Amount Paid',
  'Paid From', 'Recorded At', 'Bill Payment ID']);
const credit = new Sheet('Credit Card Transactions', 5, ['Purchase Date', 'Credit Card', 'Category', 'Description',
  'Purchase Amount', 'Spending For', 'Paid Via Bank', 'Transaction ID', 'Bill Payment ID']);
const summary = new Sheet('Credit Summary', 5, ['Credit Card', 'Credit Limit', 'Outstanding', 'Available Limit',
  'Utilization', 'Usage Status', '30% Threshold', '15% Target', 'Next Payment Date', 'Payment Strategy', 'Personal Balance',
  'Others’ Balance', 'Usage'], [['Personal Card', 5000], [], ['Portfolio Total', 5000]]);
const dashboard = new Sheet('Dashboard', 1, ['Dashboard']);
const systems = Object.fromEntries([ledger, bills, credit, summary, settings, dashboard, new Sheet('Trends', 1, ['Trends'])]
  .map(sheet => [sheet.name, sheet]));

const properties = new Map();
const settingsCache = new Map();
let settingsRevision = 0;
let cacheUnavailable = false;
dashboard.getRange('G4').setValue('December 2026');
dashboard.getRange('B12').setFormula('=REPT("█",4)');
dashboard.getRange('I28').setFormula('=Settings!AH2');
systems.Trends.getRange('A4').setValue(2026);
systems.Settings.getRange('R15001').setFormula('=1');
systems['All Expenses'].formats.set('6:1', { background: '#f4f1fa', numberFormat: 'dd mmm yyyy', font: 'Arial' });
settings.heights.set(13, 32);
credit.formats.set('6:5', { numberFormat: '₹0.00', font: 'Aptos' });
credit.heights.set(6, 27);
const owner = 'final-workbook';
let activeId = owner;
const ranges = new Map();
const active = {
  getId: () => activeId, getSheetByName: name => systems[name],
  getSpreadsheetTimeZone: () => active.zone || 'UTC', setSpreadsheetTimeZone: zone => { active.zone = zone; },
  getNamedRanges: () => Array.from(ranges.keys(), name => ({ getName: () => name, setRange: range => ranges.set(name, range) })),
  setNamedRange: (name, range) => ranges.set(name, range),
  toast(message) { assert.fail(message); }
};
const app = vm.createContext({
  Date: TrackerDate, Logger: { log() {} },
  Utilities: {
    DigestAlgorithm: { SHA_256: 'sha256' },
    computeDigest: (algorithm, data) => require('node:crypto').createHash(algorithm).update(data).digest(),
    base64EncodeWebSafe: bytes => bytes.toString('base64url'),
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
      requireFormulaSatisfied(formula) { this.type = 'CUSTOM_FORMULA'; this.criteria = [formula]; return this; },
      requireValueInList(list) { this.criteria = [Array.from(list)]; this.type = 'VALUE_IN_LIST'; return this; },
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
  'All Expenses': [[9, 18]], 'Credit Bill Payments': [[7, 20]], 'Credit Summary': [[14, 13]],
  'Credit Card Transactions': [[8, 19]], Dashboard: [[13, 14]], Trends: [[16, 11]], Settings: [[12, 39]]
};
const hiddenColumns = () => Object.fromEntries(Object.entries(systems).map(([name, sheet]) => [name, sheet.hidden]));
assert.deepEqual(hiddenColumns(), expectedHiddenColumns);
const defaultIcon = app.doGet().faviconUrl;
assert.match(defaultIcon, /^https:\/\/.*\/expenso_app_icon\.png$/);
assert.ok(systems.Settings.valueReads.length > 0);
assert.ok(systems.Settings.valueReads.every(size => size <= 256 * 11), 'Startup excludes hidden formula columns');
const readsBeforeReload = systems.Settings.valueReads.length;
const liveHtml = app.doGet().content;
assert.equal(systems.Settings.valueReads.length, readsBeforeReload, 'A warm launch reuses the startup settings');
assert.match(liveHtml, /<style id="expenso-utility-styles">[\s\S]*?\.rounded-xl\s*\{/);
assert.doesNotMatch(liveHtml, /<script[^>]+src="https:\/\/cdn\.tailwindcss\.com/);
assert.ok(liveHtml.includes('id="expensoBrandIcon" src="' + defaultIcon + '"'));
const bootPayload = content => JSON.parse(content.match(/id="initialTrackerSettings">([\s\S]*?)<\/script>/)[1]);
assert.deepEqual(bootPayload(liveHtml).settings.accounts.map(account => account.paymentMode), ['credit', 'bank', 'bank', 'cash', 'cash']);
assert.equal(bootPayload(liveHtml).settings.cards[0].name, 'Personal Card');
const extraCategory = settings.getRange(21 + 11 * 5 + 4, 1);
extraCategory.setValue('Weekend');
assert.ok(app.getAppSettings().categoriesByMonth[12].includes('Weekend'), 'Live settings bypass the startup cache');
app.onEdit({ range: extraCategory, source: active });
assert.ok(bootPayload(app.doGet().content).settings.categoriesByMonth[12].includes('Weekend'), 'Manual Settings edits invalidate startup');
extraCategory.setValue('');
app.onEdit({ range: extraCategory, source: active });
const statementDay = settings.getRange('C13');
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
assert.equal(app.syncDailyTransactionsToDriveVault_().skipped, true);
const initialDashboardWrites = dashboard.writes.length;
const html = app.getFintechAppHtml_();
const script = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].at(-1)[1];
new vm.Script(script);
assert.deepEqual([...html.matchAll(/<button\b[^>]*data-payment-mode="([^"]+)"/g)].map(match => match[1]), ['cash', 'bank', 'credit']);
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
  clientFunction('displayOptionName'), clientFunction('availableAccounts'), clientFunction('applyAccounts'), 'applyAccounts(sample);'
].join('\n'), browser);
for (const [mode, names] of Object.entries({
  cash: ['Cash', 'Digital Wallet'], credit: ['Personal Card'], bank: ['Checking', 'Savings'], cc_settle: ['Checking', 'Savings']
})) {
  assert.deepEqual(Array.from(browser.availableAccounts(mode)), names);
}

activeId = 'copied-workbook';
assert.throws(app.getAppSettings, /another spreadsheet/);
activeId = owner;
dashboard.getRange('G4').setValue('November 2026');
app.onEdit({ range: dashboard.getRange('G4'), source: active });
assert.equal(properties.has('EXPENSO_SYNC_PENDING'), false);

// The bill receipt and the expense receipt share a dialog. Exercise all
// close paths through the same handler, including the scheduled dismissal.
const elements = new Map();
const timers = new Map();
function element(id) {
  if (!elements.has(id)) {
    const classes = new Set();
    elements.set(id, {
      dataset: {}, value: '', focus() {}, setAttribute() {}, querySelector: () => element(id + '-icon'),
      classList: {
        add: (...names) => names.forEach(name => classes.add(name)),
        remove: (...names) => names.forEach(name => classes.delete(name)),
        contains: name => classes.has(name),
        toggle: (name, shown) => shown ? classes.add(name) : classes.delete(name)
      }
    });
  }
  return elements.get(id);
}
Object.assign(browser, {
  document: { getElementById: element, querySelectorAll: () => [], querySelector: () => null },
  navigator: {}, window: {}, setTimeout: (fn, ms) => timers.set(ms, fn),
  clearTimeout() {}, setInterval() {}, clearInterval() {}
});
vm.runInContext([
  'let modalTimer, modalCloseTimer, modalCountdownTimer, lastCCSettleBank, lastCCSettleCard;',
  'let lastPurchaseAccounts = {}, lastPurchaseMode = "credit", billQuote, billQuoteVersion = 0;',
  'function clearCardError() {} function clearErrors() {} function selectToday() {}',
  'function renderCCSettleChips() {} function renderAccountChips() {} function hideSelectedCardBadge() {}',
  'function updateSelectedCardBadge() {} function refreshCalendarToday() {}',
  ...['paymentIcon', 'accountIcon', 'chooseSpendingFor', 'setPaymentMode', 'updateBillMode', 'updateSubmitButton',
    'setUiIcon', 'showBillAmount', 'refreshBillQuote', 'resetEntry', 'showSuccessModal', 'closeSuccessModal']
    .map(clientFunction)
].join('\n'), browser);
for (const [name, icon] of [['Cash', 'cash'], ['Digital Wallet', 'wallet'], ['Checking', 'bank'], ['Personal Card', 'card']]) {
  assert.equal(browser.paymentIcon(name), icon);
  assert.ok(html.includes('id="expenso-icon-' + icon + '"'));
}
element('spendingFor').value = 'Personal';
browser.setPaymentMode('credit');
element('selectedCategory').value = 'Dining';
browser.chooseSpendingFor('For Someone Else');
for (const mode of ['credit', 'cash', 'bank']) {
  browser.setPaymentMode(mode);
  assert(!element('spendingForCard').classList.contains('hidden'));
  assert.equal(element('spendingFor').value, 'For Someone Else');
  assert(element('categoryCard').classList.contains('hidden'));
  assert.equal(element('spendingForDetails').textContent.includes('card bill'), mode === 'credit');
}
browser.chooseSpendingFor('Personal');
assert(!element('categoryCard').classList.contains('hidden'));
assert.equal(element('selectedCategory').value, 'Dining');
browser.setPaymentMode('cc_settle');
assert(element('spendingForCard').classList.contains('hidden'));
for (const timed of [false, true]) {
  element('amount').value = '12.50';
  element('selectedAccount').value = 'Checking';
  element('selectedSettleCC').value = 'Personal Card';
  browser.showSuccessModal({ billRecorded: true, card: 'Personal Card', amount: 12.50, account: 'Checking' });
  assert.equal(element('receiptActionLabel').textContent, 'Record Another Bill');
  if (timed) timers.get(6000)();
  else browser.closeSuccessModal();
  timers.get(250)();
  assert.equal(element('selectedPaymentMode').value, 'cc_settle');
  for (const id of ['amount', 'selectedAccount', 'selectedSettleCC']) assert.equal(element(id).value, '');
  assert(element('amount').readOnly);
  assert(element('categoryCard').classList.contains('hidden'));
}

function expense(id, date, amount, account = 'Personal Card') {
  return { id: 'expense-record-' + id, date, amount, account, category: 'Dining', description: 'Test purchase' };
}
function log(data) {
  const result = app.logExpenseFromWebApp(data);
  assert(result.success && !result.refreshPending, JSON.stringify(result));
}
const first = { ...expense('0001', '2026-11-15', 125.75), paymentMode: 'credit' };
assert.equal(app.logExpenseFromWebApp({ ...first, paymentMode: 'bank' }).success, false);
log(first);
log(first);
log(expense('0002', '2026-11-20', 74.25));
log(expense('0003', '2026-11-29', 40));
log(expense('0004', '2026-11-02', 5, 'Checking'));
assert.equal(app.logExpenseFromWebApp(expense('0005', '2026-02-30', 10)).success, false);
assert.equal(app.logExpenseFromWebApp(expense('0006', '2026-11-30', 0.001)).success, false);
const expenses = ledger.rows.slice(5);
assert.equal(expenses.length, 4);
assert.deepEqual(expenses.map(row => row[8]), ['expense-record-0003', 'expense-record-0002', 'expense-record-0001', 'expense-record-0004']);
assert.equal(credit.getLastRow(), 8);
assert.deepEqual(ledger.formats.get('9:1'), { ...ledger.formats.get('6:1'), background: '#f4f1fa' });
assert.deepEqual(credit.formats.get('8:5'), credit.formats.get('6:5'));
assert.equal(credit.formats.get('7:5').background, '#f4f1fa');
assert.equal(credit.formats.get('8:7').alignment, 'center');
assert.equal(credit.getRowHeight(8), 27);
for (const row of [6, 7, 8, 9]) {
  assert.equal(ledger.getRange('A' + row).getNumberFormat(), 'dd mmm yyyy');
  assert.equal(ledger.getRange('B' + row).getNumberFormat(), '"₹"#,##0.00');
  assert.equal(ledger.getRange('H' + row).getNumberFormat(), 'dd mmm yyyy hh:mm:ss');
}
assert.deepEqual(expenses.map(row => row[4]), ['Credit Card', 'Credit Card', 'Credit Card', 'Bank Account']);
assert.ok(expenses[0][7] instanceof Date);
assert.equal(expenses[0][5], 'Test Purchase');
assert.equal(credit.getRange('A6:I6').getValues()[0][6], 'Not Paid Yet');
assert.equal(active.zone, 'Asia/Kolkata');

const request = { card: 'Personal Card', date: '2026-12-01' };
clock = '2026-11-30T20:30:00Z';
assert.equal(app.getCardSettlementQuote(request).amount, 240);
clock = '2026-12-02T10:00:00Z';
assert.equal(app.getCardSettlementQuote({ ...request, card: 'Removed Card' }).success, false);
for (const date of ['2026-11-31', '2026-12-03', '2025-12-01', '', '2026-11-15T02:00:00Z']) {
  assert.equal(app.getCardSettlementQuote({ ...request, date }).success, false);
}
const quote = app.getCardSettlementQuote(request);
assert.equal(quote.cycle, '2026-12');
assert.equal(quote.amount, 240);
assert.equal(app.getCardSettlementQuote({ ...request, date: '2026-11-20' }).amount, 200);
const receipt = { ...request, account: 'Checking', amount: quote.amount, fingerprint: quote.fingerprint, id: 'payment-record-0001' };
for (const change of [{ amount: 1 }, { fingerprint: 'stale' }, { account: 'Cash' }, { date: '2026-12-03' }]) {
  assert.equal(app.logCreditCardBillPayment({ ...receipt, ...change }).success, false);
}
assert.equal(bills.getLastRow(), 5);
credit.rows.splice(5, 3, ...credit.rows.slice(5).reverse());
ledger.interruptLinks = true;
assert.equal(app.logCreditCardBillPayment(receipt).success, false);
assert(properties.has('EXPENSO_PENDING_PAYMENT_V2'));
assert.equal(app.getCardSettlementQuote(request).amount, 0);
assert(!properties.has('EXPENSO_PENDING_PAYMENT_V2'));
assert(app.logCreditCardBillPayment(receipt).success);
assert.equal(bills.getLastRow(), 6);
assert.equal(bills.getRange('B6').getValue(), request.card);
assert.equal(bills.getRange('C6').getNumberFormat(), 'dd mmm yyyy');
assert.equal(bills.getRange('D6').getNumberFormat(), '"₹"#,##0.00');
assert.equal(bills.getRange('D6').getValue(), 240);
assert.equal(bills.getRange('C6').getDataValidation().getCriteriaValues()[0],
  '=OR(C6="",AND(COUNT(C6)=1,C6=INT(C6),YEAR(C6)=INDIRECT("Settings!H6"),OR(C6<=TODAY(),AND($G6<>"",COUNT($F6)=1,INT($F6)=TODAY(),C6=TODAY()+1))))');
assert.equal(ledger.getLastRow(), 9, 'Recording a bill must not create an expense');
assert.equal(ledger.rows.filter(line => line[9] === receipt.id).length, 3);
assert.equal(credit.getRange('A6:I8').getValues().every(line => line[6] === 'Checking'), true);

const details = { credit_limit: 10000, statement_day: 31, due_day: 5, preferred_strategy: 'single_payment' };
const newCard = 'Second Card';
const addCard = { action: 'add', name: newCard, card: details };
assert.throws(() => app.saveAccountSetting({ ...addCard, card: { ...details, statement_day: 32 } }));
settings.validationError = 'Unexpected Sheets error';
assert.throws(() => app.saveAccountSetting(addCard), /Unexpected Sheets error/);
assert.equal(app.getAppSettings().cards.length, 1);
settings.validationError = 'This operation is not allowed on cells in typed columns.';
summary.typedNumberColumn = 9;
const added = app.saveAccountSetting(addCard);
assert.equal(added.cards.length, 2);
assert(!added.refreshPending);
settings.validationError = null;
summary.typedNumberColumn = null;
assert.throws(() => app.saveAccountSetting(addCard), /already exists/);
assert.equal(settings.getRange('E14').getValue(), 'Single Due-Date Payment');
assert.equal(settings.getRowHeight(14), 32);
assert.equal(summary.getRange('A8').getValue(), '');
assert.equal(summary.getRange('B9').getFormula(), '=SUM(B6:B7)');
assert.equal(summary.getRange('E7').getNumberFormat(), '0.0%');
assert.match(summary.getRange('C7').getFormula(), /'Credit Card Transactions'!\$E:\$E/);
assert.match(summary.getRange('L7').getFormula(), /For Someone Else/);
assert.equal(bills.getRange('B6').getDataValidation().getCriteriaValues()[0].getA1Notation(), 'A13:A14');
app.saveAccountSetting({ ...addCard, action: 'edit', card: { ...details, credit_limit: 9000 } });
assert.equal(settings.getRange('B14').getValue(), 9000);
assert.equal(summary.getRange('I7').getNumberFormat(), 'dd mmm yyyy');

const other = { ...expense('0007', '2026-11-18', 2000, newCard), spendingFor: 'For Someone Else' };
const fixed = '👥 For Someone Else';
const choices = row => ledger.getRange('C' + row).getDataValidation().getCriteriaValues()[0];
assert.equal(app.logExpenseFromWebApp({ ...other, account: 'Checking', spendingFor: 'Invalid' }).success, false);
assert.equal(app.logExpenseFromWebApp({ ...first, category: fixed }).success, false);
assert.equal(app.logExpenseFromWebApp(expense('0008', '2026-12-02', 5)).success, false);
log({ ...other, category: undefined });
log({ ...other, category: 'Old category' });
assert.equal(ledger.rows.filter(row => row[8] === other.id).length, 1);
assert.deepEqual(choices(8), [fixed]);
log({ ...expense('0008', '2026-12-01', 3000, newCard), category: 'Travel' });
log({ ...expense('0009', '2026-12-02', 10, 'Cash'), category: 'Travel' });
assert.deepEqual(choices(6), ['Travel']);
assert.deepEqual(choices(7), ['Travel']);
assert.deepEqual(choices(8), ['Dining']);
assert.deepEqual(choices(10), [fixed]);
assert.deepEqual(choices(12), ['Dining']);
assert.equal(ledger.getRange('C10').getValue(), fixed);
assert.equal(ledger.getRange('G10').getValue(), 'For Someone Else');
ledger.getRange('C10').setValue('Dining');
app.onEdit({ range: ledger.getRange('C10'), source: active });
assert(app.syncRecentChanges_().success);
assert.equal(ledger.getRange('C10').getValue(), fixed);
assert.equal(ledger.getRange('C8').getValue(), 'Dining');
assert(app.syncTrackerNow_().success);
assert.equal(ledger.getRange('C10').getValue(), fixed);
assert.equal(credit.getRange('A6:I10').getValues().find(row => row[7] === other.id)[2], fixed);
assert.throws(() => app.saveAccountSetting({ action: 'archive', name: newCard }), /outstanding/);
const mixed = { ...request, card: newCard };
const mixedQuote = app.getCardSettlementQuote(mixed);
assert.equal(mixedQuote.amount, 5000);
const second = { ...mixed, account: 'Savings', amount: mixedQuote.amount, fingerprint: mixedQuote.fingerprint, id: 'payment-record-0002' };
assert(app.logCreditCardBillPayment(second).success);
assert.equal(app.getCardSettlementQuote(mixed).amount, 0);
assert.equal(ledger.rows.filter(row => row[9] === second.id).length, 2);
assert.equal(ledger.getLastRow(), 12);
assert.equal(bills.getRange('D7').getValue(), 5000);
assert.match(bills.getRange('C7').getDataValidation().getCriteriaValues()[0], /YEAR\(C7\)/);
assert.equal(app.saveAccountSetting({ action: 'archive', name: newCard }).cards.length, 1);
assert.equal(summary.getRange('A8').getValue(), 'Portfolio Total');
assert.equal(bills.getRange('B7').getValue(), newCard);

const january = expense('0010', '2026-01-01', 8);
assert.equal(app.logExpenseFromWebApp(january).success, false);
log({ ...january, spendingFor: 'For Someone Else' });
assert.equal(ledger.getRange('C13').getValue(), fixed);
assert.deepEqual(choices(13), [fixed]);
assert.equal(app.getCardSettlementQuote(request).amount, 8);
const creditCount = credit.getLastRow();
const paymentCount = bills.getLastRow();
for (const [account, paymentMode] of [['Cash', 'cash'], ['Digital Wallet', 'cash'], ['Checking', 'bank']]) {
  const purchase = { ...expense(String(ledger.getLastRow()), '2026-12-02', 20, account),
    paymentMode, spendingFor: 'For Someone Else', category: undefined };
  log(purchase);
  log({ ...purchase, category: 'Travel' });
  const matching = ledger.rows.filter(row => row[8] === purchase.id);
  assert.equal(matching.length, 1);
  const row = matching[0];
  assert.equal(row[6], 'For Someone Else');
  assert.equal(row[2], fixed);
  assert.equal(row[9], '');
  assert.deepEqual(choices(ledger.rows.indexOf(row) + 1), [fixed]);
  row[2] = 'Travel';
  assert(app.syncTrackerNow_().success);
  assert.equal(ledger.rows.find(line => line[8] === purchase.id)[2], fixed);
}
assert.equal(credit.getLastRow(), creditCount);
assert.equal(bills.getLastRow(), paymentCount);
assert.equal(app.getCardSettlementQuote(request).amount, 8);
assert.equal(dashboard.writes.length, initialDashboardWrites + 1, 'Only the test changed the selected month.');
assert.deepEqual(hiddenColumns(), expectedHiddenColumns);
console.log('Annual tracker, sorted category lists, bill receipts, full payments and account management passed.');
