// Transactions, Accounts, Categories and Overview on an in-memory spreadsheet, and the edits made on them.
const test = require('node:test');
const assert = require('node:assert');
const BS = require('./load.js');
const { fourTabs } = require('./four-tabs.js');

require('../src/entry/edits.js');

const T = BS.TransactionsTab;
let next = 0;
const tx = (o) => ({
  ...T.stored({ provider: 'csv', accountId: 'testbank-1', account: 'Testbank Main', transactionId: 't' + next++, bookingDate: '2026-03-10', status: 'booked',
    amount: -10, amountEur: -10, currency: 'EUR', counterparty: 'Corner Market', ...o }),
  choice: '', onlyThis: false, setBy: '', chosenAt: '', ...(o && o.pick)
});
const account = (o) => ({ include: true, name: 'Testbank Main', owner: 'alex', kind: 'Cash', balance: null, balanceDate: '', upTo: '', todo: '',
  id: 'testbank-1', provider: 'csv', connection: 'csv-alex', holder: '', iban: '', frequency: 'monthly', tracked: true, ...o });
const refresh = (rows, run) => BS.Accounts.refresh(rows, { balances: [], readIds: [], csvEnds: {}, transactions: [], today: '2026-04-20', ...run });

test('transactions tab: rows round-trip; the owner sees who was paid, not the card number; formulas stay text', () => {
  const { book, store } = fourTabs();
  const row = tx({ counterparty: 'CORNER MARKET 10/03/2026 18:20 4395990000001234', description: '=SUM(A1)', transactionId: '007' });
  store.save([row]);
  assert.deepStrictEqual(store.load(), [row]);
  const grid = book.sheets.Transactions.grid;
  const cell = (header) => grid[1][grid[0].indexOf(header)];
  assert.deepStrictEqual([cell('Merchant'), cell('Amount €'), cell('month'), cell('counts')], ['CORNER MARKET', -10, 202603, true]);
  const text = book.sheets.Transactions.formats.map((f) => f[0]);
  assert.ok(text.includes(grid[0].indexOf('description') + 1) && !text.includes(grid[0].indexOf('Amount €') + 1));
});

test('transactions tab: fewer rows leave nothing behind; a renamed header is an error, a moved column is not', () => {
  const { book, store } = fourTabs();
  store.save([tx(), tx(), tx()]);
  store.save([tx()]);
  assert.strictEqual(store.load().length, 1);
  const grid = book.sheets.Transactions.grid;
  grid.forEach((r) => r.reverse());
  assert.strictEqual(store.load()[0].counterparty, 'Corner Market');
  grid[0][grid[0].indexOf('accountId')] = 'renamed';
  assert.throws(() => store.load(), /missing the columns accountId/);
});

test('transactions tab: a category chosen while a sync runs is not overwritten by the sync', () => {
  const { book, store } = fourTabs();
  store.save([tx({ transactionId: 'a' }), tx({ transactionId: 'b' })]);
  const read = store.load();
  const [header, first] = book.sheets.Transactions.grid;
  Object.entries({ Category: 'Gifts', setBy: 'you', chosenAt: '2026-04-01T00:00:00Z' }).forEach(([h, v]) => { first[header.indexOf(h)] = v; });
  store.save(read.map((t) => ({ ...t, choice: 'Groceries', setBy: 'auto' })));
  assert.deepStrictEqual(store.load().map((t) => [t.choice, t.setBy]), [['Gifts', 'you'], ['Groceries', 'auto']]);
});

test('merge: a re-fetched row keeps the owner\'s category', () => {
  const stored = tx({ transactionId: 'a', pick: { choice: 'Gifts', setBy: 'you', chosenAt: 'x' } });
  const again = BS.TxnMerge.merge([stored], [T.stored(stored)], []);
  assert.deepStrictEqual([again.updated, again.rows[0].choice, again.rows[0].setBy], [0, 'Gifts', 'you']);
});

test('accounts: a new account gets a line; the owner\'s changes stay; a provider total splits into cash and investments', () => {
  const { accountsTab, accounts } = fourTabs();
  const connection = BS.T212Credentials.connections({ getKeys: () => ['T212_API_KEY_ALEX'] })[0];
  const listed = [{ provider: 'trading212', accountId: '77', bank: 'Trading 212', connection: 'trading212-alex', currency: 'EUR', accountName: 'Trading 212 EUR' }];
  assert.strictEqual(accounts.assign(listed, connection)[0].owner, 'alex');
  const balances = [{ accountId: '77', valueKind: 'total', amountEur: 100 }, { accountId: '77', valueKind: 'investments', amountEur: 80.5 }];
  accounts.update({ balances, readIds: ['77'], csvEnds: {}, transactions: [], today: '2026-04-20' });
  assert.deepStrictEqual(accountsTab.load().map((a) => [a.name, a.kind, a.balance, a.upTo, a.tracked]),
    [['Trading 212 EUR', 'Cash', 19.5, '2026-04-20', true], ['Trading 212 EUR (investments)', 'Investments', 80.5, '2026-04-20', false]]);
  const later = refresh(accountsTab.load().map((a) => ({ ...a, owner: 'robin' })), { balances: [balances[0], { ...balances[1], amountEur: 90 }] });
  assert.deepStrictEqual(later.map((a) => [a.owner, a.balance]), [['robin', 10], ['robin', 90]]);
});

test('accounts: what to do names the export to make and the balance to type, and nothing when all is recent', () => {
  const [late, fresh, off, item] = refresh([
    account({ upTo: '2026-01-31', balance: 5, balanceDate: '2026-01-31' }),
    account({ id: 'testbank-2', upTo: '2026-04-01', balance: 5, balanceDate: '2026-04-15' }),
    account({ id: 'testbank-3', include: false }),
    account({ id: 'manual:house', provider: '', kind: 'Property', frequency: '', tracked: false, balance: 1, balanceDate: '2026-01-01' })
  ]);
  assert.strictEqual(late.todo, 'Export from 2026-01-31 and drop the CSV in the folder; type the balance');
  assert.deepStrictEqual([fresh.todo, off.todo, item.todo], ['', '', 'Type the balance']);
});

test('accounts: a CSV account is complete up to its newest export; a bank account only when it was read', () => {
  const [csv, bank] = refresh([account({ upTo: '2026-01-31' }), account({ id: 'b1', provider: 'enablebanking', frequency: 'daily', upTo: '2026-04-10' })],
    { csvEnds: { 'testbank-1': '2026-03-31' }, transactions: [{ accountId: 'testbank-1', bookingDate: '2026-03-20' }] });
  assert.deepStrictEqual([csv.upTo, bank.upTo], ['2026-03-31', '2026-04-10']);
  assert.match(bank.todo, /^Not read since 2026-04-10/);
});

test('accounts: interest, dividends and trades are not kept; card payments, transfers and unclear movements are', () => {
  const t212 = (o) => ({ provider: 'trading212', accountId: '7', classification: '', description: 'WITHDRAW', ...o });
  const kept = [t212(), t212({ classification: 'card' }), t212({ description: 'INTEREST', classification: 'transfer' }), { provider: 'csv', accountId: 'bil-1' }];
  const dropped = [t212({ description: 'INTEREST_ON_FREE_CASH' }), t212({ classification: 'investment' }), { provider: 'csv', accountId: 'avanza-1' }];
  assert.ok(kept.every(BS.Accounts.keeps));
  assert.ok(!dropped.some(BS.Accounts.keeps));
});

test('overview: one line per category, sums that end where the group ends, saved without one-offs', () => {
  const categories = BS.Categories.DEFAULTS.map(([group, category]) => ({ group, category }));
  const { cells, rows, years } = BS.Overview.build(categories, { firstYear: 2024, thisYear: 2026 });
  assert.ok(cells.every((r) => r.length === BS.Overview.WIDTH));
  assert.deepStrictEqual(years, [2026, 2025, 2024]);
  const labels = cells.map((r) => r[0]);
  categories.filter((c) => c.category !== 'Transfer').forEach((c) => assert.ok(labels.includes(c.category), c.category));
  assert.ok(!labels.includes('Transfer'));
  const essentials = rows.groups.Essentials;
  assert.strictEqual(cells[essentials - 1][1], '=SUM(B' + (essentials + 1) + ':B' + (essentials + 6) + ')');
  assert.strictEqual(cells[rows.saved - 1][1], '=B' + ['Income', 'Essentials', 'Wants', 'Not sorted'].map((g) => rows.groups[g]).join('-B'));
  assert.ok(cells[rows.categories[0] - 1][1].includes('Transactions!$F$2:$F'));
  assert.deepStrictEqual(cells.slice(6, 12).map((r) => r[0]), ['Income', 'Essentials', 'Wants', 'Not sorted', 'Saved', 'One-offs']);
});

test('overview: a group without categories is zero, not an error', () => {
  const { cells, rows } = BS.Overview.build([{ group: 'Income', category: 'Salary' }], { firstYear: 2026, thisYear: 2026 });
  assert.strictEqual(cells[rows.groups.Wants - 1][1], 0);
});

/** An edit of one cell, as Apps Script reports it. */
function edit(sheet, tab, row, column, value, { free = true, exclusive } = {}) {
  const grid = sheet.book.sheets[tab].grid;
  const oldValue = grid[row - 1][column - 1];
  grid[row - 1][column - 1] = value;
  const toasts = [];
  const event = {
    value, oldValue: oldValue === '' ? undefined : oldValue,
    source: Object.assign(sheet.book, { toast: (text) => toasts.push(text) }),
    range: { getSheet: () => ({ getName: () => tab }), getRow: () => row, getColumn: () => column, getNumRows: () => 1, getNumColumns: () => 1,
      setValue: (v) => { grid[row - 1][column - 1] = v; },
      offset: (r, c) => ({ setValue: (v) => { grid[row - 1 + r][column - 1 + c] = v; } }) }
  };
  const container = BS.Container;
  let laidOut = 0;
  globalThis.LockService = { getScriptLock: () => ({ tryLock: () => free, releaseLock: () => {} }) };
  globalThis.SpreadsheetApp = { flush: () => {} };
  BS.Container = { tabs: () => ({ ...fourTabs(sheet.book, exclusive), refreshOverview: () => { laidOut++; } }) };
  try {
    globalThis.onEditForTest(event);
  } finally {
    BS.Container = container;
  }
  return { toasts, laidOut };
}
globalThis.onEditForTest = (e) => BS.Edits.handle(e);

function filled() {
  const sheet = fourTabs();
  sheet.accountsTab.save([account({})]);
  sheet.categoriesTab.save([{ group: 'Wants', category: 'Gifts' }, { group: 'Essentials', category: 'Groceries' }]);
  sheet.store.save([tx({ transactionId: 'a' }), tx({ transactionId: 'b' }), tx({ transactionId: 'c', counterparty: 'Elsewhere' })]);
  return sheet;
}

test('edit: choosing a category fills the merchant\'s other lines and says so', () => {
  const sheet = filled();
  const { toasts } = edit(sheet, 'Transactions', 3, 7, 'Groceries');
  assert.deepStrictEqual(fourTabs(sheet.book).store.load().map((t) => [t.transactionId, t.choice, t.setBy]),
    [['a', 'Groceries', 'auto'], ['b', 'Groceries', 'you'], ['c', '', '']]);
  assert.match(toasts[0], /^Groceries also went to 1 other lines of Corner Market\./);
});

test('edit: other columns change nothing', () => {
  const sheet = filled();
  assert.deepStrictEqual(edit(sheet, 'Transactions', 2, 5, 'note').toasts, []);
  assert.ok(fourTabs(sheet.book).store.load().every((t) => !t.choice));
});

test('edit: renaming a category keeps its lines and lays out Overview again', () => {
  const sheet = filled();
  edit(sheet, 'Transactions', 2, 7, 'Groceries');
  assert.strictEqual(edit(sheet, 'Categories', 3, 2, 'Food').laidOut, 1);
  assert.deepStrictEqual(fourTabs(sheet.book).store.load().map((t) => t.choice), ['Food', 'Food', '']);
});

test('edit: switching an account off takes its lines out of Overview', () => {
  const sheet = filled();
  edit(sheet, 'Accounts', 2, 1, false);
  const grid = sheet.book.sheets.Transactions.grid;
  assert.deepStrictEqual(grid.slice(1).map((r) => r[grid[0].indexOf('counts')]), [false, false, false]);
});

test('edit: switching an account off writes only the counts column', () => {
  const sheet = filled();
  const grid = sheet.book.sheets.Transactions.grid;
  const others = () => JSON.stringify(grid.map((r) => r.filter((_, i) => i !== grid[0].indexOf('counts'))));
  grid[1][grid[0].indexOf('Details')] = 'a note';
  const before = others();
  edit(sheet, 'Accounts', 2, 1, false);
  assert.strictEqual(others(), before);
});

test('edit: when a sync moved the lines just before, no line gets the category and the owner is told', () => {
  const sheet = filled();
  const { toasts } = edit(sheet, 'Transactions', 2, 7, 'Gifts', { exclusive: (action) => {
    sheet.store.save([tx({ transactionId: 'new', counterparty: 'Newcomer' }), ...sheet.store.load().map((t) => ({ ...t, choice: '' }))]);
    return action();
  } });
  assert.deepStrictEqual(fourTabs(sheet.book).store.load().map((t) => [t.transactionId, t.choice]), [['new', ''], ['a', ''], ['b', ''], ['c', '']]);
  assert.match(toasts[0], /choose again/);
});

test('edit: emptying a category or ticking "Only this one" is not taken for a moved line', () => {
  const sheet = filled();
  edit(sheet, 'Transactions', 2, 7, 'Gifts');
  assert.deepStrictEqual(edit(sheet, 'Transactions', 4, 8, 'TRUE').toasts, []);
  const { toasts } = edit(sheet, 'Transactions', 2, 7, '');
  assert.ok(!toasts.some((t) => /choose again/.test(t)));
});

test('edit: during a sync, a change on Accounts or Categories is put back and the owner is told', () => {
  const sheet = filled();
  assert.match(edit(sheet, 'Accounts', 2, 1, false, { free: false }).toasts[0], /not kept/);
  const renamed = edit(sheet, 'Categories', 3, 2, 'Food', { free: false });
  assert.deepStrictEqual([sheet.accountsTab.load()[0].include, sheet.categoriesTab.load()[1].category, renamed.laidOut], [true, 'Groceries', 0]);
});

test('edit: a typed balance gets a date, an emptied one loses it', () => {
  const sheet = filled();
  const at = sheet.accountsTab.position('balance');
  edit(sheet, 'Accounts', 2, at, 12);
  assert.match(sheet.accountsTab.load()[0].balanceDate, /^\d{4}-/);
  edit(sheet, 'Accounts', 2, at, '');
  assert.strictEqual(sheet.accountsTab.load()[0].balanceDate, '');
});
