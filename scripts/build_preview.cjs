const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const root = path.resolve(__dirname, '..');
const context = vm.createContext({});
new vm.Script(fs.readFileSync(path.join(__dirname, 'ExpensoSync.gs'), 'utf8')).runInContext(context);
const config = require('./preview_settings.json');
const purchasePaymentMode = vm.runInContext('purchasePaymentMode_', context);
const settings = {
  ...config,
  categoriesByMonth: Object.fromEntries(Array.from({ length: 12 }, (_, i) => [i + 1, config.categories])),
  accounts: config.accounts.map(account => ({ ...account, paymentMode: purchasePaymentMode(account) }))
};
const renderApp = vm.runInContext('getFintechAppHtml_', context);
const html = renderApp('../assets/expenso_app_icon.png', { settings });

function runDemo(demo) {
  const transactions = [];
  const billPayments = [];
  const trackerDate = new Intl.DateTimeFormat('sv-SE', { timeZone: demo.timeZone });
  const calls = {
    getAppSettings() {
      return demo;
    },
    logExpenseFromWebApp(row) {
      if (!demo.accounts.some(account => account.name === row.account && account.paymentMode === row.paymentMode)) {
        return { success: false, error: 'Choose an account for this payment type.' };
      }
      if (row.spendingFor && row.spendingFor !== PERSONAL && row.spendingFor !== SOMEONE_ELSE) {
        return { success: false, error: 'Choose who the purchase was for.' };
      }
      const category = row.spendingFor === SOMEONE_ELSE ? OTHER_CATEGORY : row.category;
      if (!categoryChoices_(demo.categoriesByMonth, row.date, row.spendingFor).includes(category)) {
        return { success: false, error: 'Choose a category for the selected month.' };
      }
      const description = formatDescription_(row.description);
      if (!transactions.some(item => item.id === row.id)) {
        transactions.push({ ...row, category, description, card: row.paymentMode === 'credit' ? row.account : '' });
      }
      return { success: true, description };
    },
    getCardSettlementQuote({ card, date }) {
      const details = demo.cards.find(item => item.name === card);
      if (!details) return { success: false, error: 'This card is unavailable. Reload the app and choose an active card.' };
      if (!validDate_(date) || date > trackerDate.format(new Date())) {
        return { success: false, error: 'Choose a payment date on or before today.' };
      }
      const rows = openPurchases_(transactions, card, date);
      const fingerprint = rows.map(row => row.id + ':' + paymentCents_(row.amount)).sort().join('|');
      return { success: true, amount: purchaseTotal_(rows) / 100, fingerprint };
    },
    logCreditCardBillPayment(row) {
      const existing = billPayments.find(item => item.id === row.id);
      if (existing) return { success: true, paidOn: existing.paidOn };
      const amount = Number(row.amount);
      const quote = calls.getCardSettlementQuote(row);
      if (!paymentCents_(amount) || !quote.success ||
          !demo.accounts.some(account => account.name === row.account && account.type === 'Bank Account')) {
        return { success: false, error: 'Check the card, bank, date and amount.' };
      }
      if (amount !== quote.amount || row.fingerprint !== quote.fingerprint) {
        return { success: false, refreshQuote: true, error: 'Check the new full balance before recording.' };
      }
      for (const purchase of openPurchases_(transactions, row.card, row.date)) purchase.billId = row.id;
      billPayments.push({ ...row, amount, paidOn: row.date, bank: row.account });
      return { success: true, paidOn: row.date };
    },
    saveAccountSetting(change) {
      const existing = demo.accounts.find(item => item.name === change.name);
      if (change.action === 'archive') {
        if (existing?.type === 'Credit Card' && openPurchases_(transactions, change.name).length) {
          throw new Error('Pay the outstanding balance before archiving this card.');
        }
        demo.accounts = demo.accounts.filter(item => item.name !== change.name);
        demo.cards = demo.cards.filter(item => item.name !== change.name);
      } else {
        const type = change.card ? 'Credit Card' : change.kind || existing?.type || 'Bank Account';
        if (change.action === 'add') {
          const account = { name: change.name, type };
          demo.accounts.push({ ...account, paymentMode: purchasePaymentMode_(account) });
        } else if (existing) {
          existing.type = type;
          existing.paymentMode = purchasePaymentMode_(existing);
        }
        if (change.card) {
          demo.cards = demo.cards.filter(item => item.name !== change.name);
          demo.cards.push({ name: change.name, ...change.card });
        }
      }
      return calls.getAppSettings();
    }
  };
  function makeRunner(success, failure) {
    return new Proxy({}, { get(_, method) {
      if (method === 'withSuccessHandler') return handler => makeRunner(handler, failure);
      if (method === 'withFailureHandler') return handler => makeRunner(success, handler);
      return (...args) => Promise.resolve().then(() => calls[method](...args)).then(success, failure);
    } });
  }
  window.google = { script: { get run() { return makeRunner(); } } };
}

const accounting = vm.runInContext(
  '[validDate_, validId_, paymentCents_, openPurchases_, purchaseTotal_, formatDescription_, purchasePaymentMode_, categoryChoices_].map(fn => fn.toString())',
  context
);
const labels = vm.runInContext('({ PERSONAL, SOMEONE_ELSE, OTHER_CATEGORY })', context);
const adapter = '(function({ PERSONAL, SOMEONE_ELSE, OTHER_CATEGORY }) {\n' + accounting.join('\n') + '\n(' + runDemo.toString() + ')(' +
  JSON.stringify(settings).replaceAll('<', '\\u003c') + ');\n})(' + JSON.stringify(labels) + ');';
const preview = html.replace('</head>', () => '<script>' + adapter + '</script>\n</head>')
  .replace(/<body([^>]*)>/, (_, attrs) => '<body' + attrs + '><div style="text-align:center;padding:8px;background:#372653;color:#eee;font:600 13px system-ui">Local preview - Demo transactions reset on reload</div>');
const previewDir = path.join(root, '.preview');
fs.mkdirSync(previewDir, { recursive: true });
fs.writeFileSync(path.join(previewDir, 'expenso.html'), '<!-- Generated by node scripts/build_preview.cjs -->\n' + preview.trimStart());
