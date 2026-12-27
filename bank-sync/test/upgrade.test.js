// The one-time move from the old tabs. Synthetic people, merchants and account numbers only.
const test = require('node:test');
const assert = require('node:assert');
const BS = require('./load.js');

const iso = (d) => d.toISOString().slice(0, 10);
const live = (o) => ({
  provider: 'csv', bank: 'Testbank', connection: 'csv-alex', accountName: 'Main', accountId: 'testbank-1', transactionId: 'a', bookingDate: '2026-03-10',
  status: 'booked', amount: -10, currency: 'EUR', amountEur: -10, fxRate: 1, fxRateDate: '2026-03-10', counterparty: 'Corner Market', category: '', classification: '', ...o
});
const label = (o) => ({ transactionId: 'a', type: 'Essentials', category: 'Groceries', subCategory: 'Other', reviewed: false, updatedAt: '2026-03-11T00:00:00Z', ...o });
const owner = (o) => ({ owner: 'Alex', bank: 'Testbank', accountName: 'Main', ibanMasked: '', connection: 'csv-alex', provider: 'csv', accountId: 'testbank-1', frequency: 'monthly', ...o });
const old = (o) => ({ transactions: [live()], unclassified: [], categorised: [label()], owners: [owner()], coverage: [], manual: [], balances: [], history: [], ...o });
const build = (o) => BS.Upgrade.build(old(o), '2026-04-01', iso);

test('upgrade: categories map onto the new list, and every result is on it', () => {
  const to = (type, category, subCategory, amount) => BS.Upgrade.categoryFor({ type, category, subCategory, amount: amount || -10 });
  assert.deepStrictEqual([
    to('Income', 'Income Alex', 'Salary'), to('Income', 'Other', 'Cashback'), to('Essentials ', 'Mortgage', 'Mortgage'), to('Essentials', 'Mortgage', 'Mortgage', -300000),
    to('Wants/Pleasure', 'Vacation', 'Food'), to('Wants/Pleasure', 'Activities, sports etc.', 'AI models'), to('Savings', 'Alex Savings', 'x'), to('Extra', 'Mortgage', 'Cellar'), to('', '', '')
  ], ['Salary', 'Other income', 'Housing', 'House purchase', 'Travel', 'Subscriptions', 'Transfer', 'House purchase', '']);
  const names = BS.Categories.DEFAULTS.map((d) => d[1]);
  ['Income', 'Essentials', 'Wants/Pleasure', 'Extra', 'Savings', 'Internal Transfer'].forEach((type) =>
    ['Children', 'Mortgage', 'Rent', 'Car', 'Gifts', 'Anything'].forEach((c) => assert.ok(names.includes(to(type, c, 'x')))));
  Object.values(BS.Categories.BY_BANK_TYPE).forEach((c) => assert.ok(names.includes(c), c));
});

test('upgrade: a reviewed line stays the owner\'s choice, others are "before"; card payments filed as savings are decided again', () => {
  const built = build({
    transactions: [live(), live({ transactionId: 'b' }), live({ transactionId: 'c', classification: 'card', counterparty: 'Bistro Demo', category: 'RESTAURANTS' }),
      live({ transactionId: 'd', category: 'MONTHLY_VISA_PAYMENT', counterparty: '', description: '4940000000000001 25/02/2026' })],
    categorised: [label({ reviewed: true }), label({ transactionId: 'b' }), label({ transactionId: 'c', type: 'Savings', category: 'Alex Savings' }),
      label({ transactionId: 'd', type: 'Internal Transfer', category: 'Internal Transfer' })]
  });
  const by = Object.fromEntries(built.transactions.map((t) => [t.transactionId, [t.choice, t.setBy]]));
  assert.deepStrictEqual(by, { a: ['Groceries', 'you'], b: ['Groceries', 'before'], c: ['Eating out', 'auto'], d: ['Not itemised', 'auto'] });
});

test('upgrade: older transactions come along once; a source that copies a live account is left out', () => {
  const row = (Source, Date, Amount, o) => ({ Source, Type: 'Wants/Pleasure', Category: 'Gifts', 'Sub-Category': 'x', Date, Amount, 'Beneficiary Name': 'Toy Demo', ...o });
  const days = [1, 2, 3, 4, 5, 6, 7];
  const built = build({
    transactions: days.map((d) => live({ transactionId: 'l' + d, bookingDate: '2026-03-0' + d, amount: -d, amountEur: -d })), categorised: [],
    history: days.map((d) => row('Main copy', '0' + d + '/03/2026', -d)).concat([row('Closed Alex ', '2024-05-01', '-1,234.50'), row('Closed Alex ', '2024-05-01', '-1,234.50'), row('Closed Alex ', '', '')])
  });
  const history = built.transactions.filter((t) => t.provider === 'history');
  assert.deepStrictEqual(history.map((t) => [t.account, t.owner, t.bookingDate, t.amountEur, t.choice]), Array(2).fill(['Closed Alex', 'alex', '2024-05-01', -1234.5, 'Gifts']));
  assert.strictEqual(new Set(history.map((t) => t.transactionId)).size, 2);
  assert.match(built.report.join('\n'), /copies of live accounts: Main copy\./);
});

test('upgrade: typed balances join their account; an item without transactions gets its own line', () => {
  const built = build({ coverage: [{ accountId: 'testbank-1', upTo: '2026-03-31' }], manual: [
    { date: '2026-03-01', bank: 'Testbank', accountName: 'Main', owner: 'alex', kind: 'Cash', amountEur: 50 },
    { date: '2026-02-01', bank: 'Testbank', accountName: 'Main', owner: 'alex', kind: 'Cash', amountEur: 40 },
    { date: '2026-03-01', bank: 'Property', accountName: 'House', owner: 'common', kind: 'Property', amountEur: 1000 }] });
  assert.deepStrictEqual(built.accounts.map((a) => [a.name, a.kind, a.balance, a.balanceDate, a.upTo, a.tracked]),
    [['Testbank Main', 'Cash', 50, '2026-03-01', '2026-03-31', true], ['House', 'Property', 1000, '2026-03-01', '', false]]);
});

test('upgrade: stops when an account loses a row', () => {
  const real = BS.Categorise.run;
  BS.Categorise.run = (rows, c) => { const done = real(rows, c); return { ...done, rows: done.rows.slice(1) }; };
  try {
    assert.throws(() => build(), /totals of 1 accounts differ after the move; nothing was written/);
  } finally {
    BS.Categorise.run = real;
  }
});
