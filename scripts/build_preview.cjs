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
      if (row.spendingFor && row.spendingFor !== 'Personal' &&
          (row.spendingFor !== 'For Someone Else' || row.paymentMode !== 'credit')) {
        return { success: false, error: 'Choose who the credit purchase was for.' };
      }
      if (!transactions.some(item => item.id === row.id)) transactions.push(row);
      return { success: true };
    },
    getCardSettlementQuote({ card, date, statementThrough }) {
      const details = demo.cards.find(item => item.name === card);
      if (!details) return { success: false, error: 'This card is unavailable. Reload the app and choose an active card.' };
      const dateError = paymentDateError_(date, trackerDate.format(new Date()));
      if (dateError) return { success: false, error: dateError };
      try {
        const { amount, statementThrough: cutoff, cycle } = statementQuote_(transactions, billPayments, details, date, statementThrough);
        return { success: true, amount, statementThrough: cutoff, cycle };
      } catch (error) {
        return { success: false, error: error.message };
      }
    },
    logCreditCardBillPayment(row) {
      const existing = billPayments.find(item => item.id === row.id);
      if (existing) return { success: true, status: existing.status, paidOn: existing.paidOn };
      const amount = Number(row.amount);
      const quote = calls.getCardSettlementQuote(row);
      if (!paymentCents_(amount) || !quote.success ||
          !demo.accounts.some(account => account.name === row.account && account.type === 'Bank Account')) {
        return { success: false, error: 'Check the card, bank, statement cutoff and amount.' };
      }
      if (amount > quote.amount || (row.confirmedFull && amount !== quote.amount)) {
        return { success: false, refreshQuote: true, error: 'Review the remaining statement balance and try again.' };
      }
      const status = amount === quote.amount ? 'Paid' : 'Partial';
      billPayments.push({ ...row, amount, status, paidOn: row.date, bank: row.account });
      return { success: true, paidOn: row.date, status };
    },
    saveAccountSetting(change) {
      const existing = demo.accounts.find(item => item.name === change.name);
      if (change.action === 'archive') {
        if (existing?.type === 'Credit' && cardActivity_(transactions, billPayments, change.name).remaining > 0) {
          throw new Error('Pay the outstanding balance before archiving this card.');
        }
        demo.accounts = demo.accounts.filter(item => item.name !== change.name);
        demo.cards = demo.cards.filter(item => item.name !== change.name);
      } else {
        const type = change.card ? 'Credit' : change.kind || 'Bank Account';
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
  '[validDate_, paymentDateError_, paymentCents_, cardActivity_, statementDate_, statementDueCycle_, statementQuote_, isCashAccount_, purchasePaymentMode_].map(fn => fn.toString())',
  context
);
const adapter = '(function() {\n' + accounting.join('\n') + '\n(' + runDemo.toString() + ')(' +
  JSON.stringify(settings).replaceAll('<', '\\u003c') + ');\n})();';
const preview = html.replace('</head>', () => '<script>' + adapter + '</script>\n</head>')
  .replace(/<body([^>]*)>/, (_, attrs) => '<body' + attrs + '><div style="text-align:center;padding:8px;background:#372653;color:#eee;font:600 13px system-ui">Local preview - Demo transactions reset on reload</div>');
const previewDir = path.join(root, '.preview');
fs.mkdirSync(previewDir, { recursive: true });
fs.writeFileSync(path.join(previewDir, 'expenso.html'), '<!-- Generated by node scripts/build_preview.cjs -->\n' + preview.trimStart());
