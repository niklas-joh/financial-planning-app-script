// Categories learned from the owner's own choices. Synthetic people and merchants only.
const test = require('node:test');
const assert = require('node:assert');
const BS = require('./load.js');

const { run, choose, forReading, merchantKey } = BS.Categorise;
const NOBODY = { ibans: [], holders: [] };
let next = 0;
const tx = (o) => ({
  provider: 'csv', accountId: 'a1', transactionId: 't' + next++, bookingDate: '2026-03-10', status: 'booked', amount: -10, amountEur: -10,
  currency: 'EUR', counterparty: 'Corner Market', description: '', category: '', classification: '', counterpartyAccount: '',
  choice: '', onlyThis: false, setBy: '', chosenAt: '', ...o
});
const mine = (o) => tx({ setBy: 'you', chosenAt: '2026-03-11T00:00:00Z', ...o });
const earlier = (o) => tx({ setBy: 'before', ...o });
const choices = (rows) => rows.map((t) => t.choice);

test('merchant key: branches, dates and card numbers do not make another merchant; payment types are not merchants', () => {
  assert.strictEqual(merchantKey(tx({ counterparty: 'CORNER MARKET 0042 NORTH 10/03/2026 18:20 4395990000001234' })), 'CORNER MARKET NORTH');
  assert.strictEqual(merchantKey(tx({ counterparty: 'Café Été' })), 'CAFE ETE');
  assert.strictEqual(merchantKey(tx({ counterparty: '', description: 'WITHDRAW' })), '');
  assert.strictEqual(merchantKey(tx({ counterparty: '', description: 'Monthly rent March 2026' })), 'MONTHLY RENT MARCH');
});

test('run: the owner\'s latest choice for a merchant fills its other lines and wins over older habits', () => {
  const rows = [
    tx({}),
    mine({ choice: 'Shopping', chosenAt: '2026-03-11T00:00:00Z' }),
    mine({ choice: 'Groceries', chosenAt: '2026-03-12T00:00:00Z' }),
    earlier({ choice: 'Gifts' }), earlier({ choice: 'Gifts' })
  ];
  const done = run(rows, NOBODY);
  assert.deepStrictEqual(choices(done.rows), ['Groceries', 'Shopping', 'Groceries', 'Gifts', 'Gifts']);
  assert.deepStrictEqual(done.changed, [0]);
  assert.strictEqual(done.rows[0].setBy, 'auto');
  assert.deepStrictEqual(run(done.rows, NOBODY).changed, [], 'running again changes nothing');
});

test('run: a line ticked "Only this one" teaches nothing', () => {
  assert.deepStrictEqual(choices(run([tx({}), mine({ choice: 'Gifts', onlyThis: true })], NOBODY).rows), ['', 'Gifts']);
});

test('run: earlier lines count by clear majority, then by brand; a split merchant stays to sort', () => {
  const branch = tx({ counterparty: 'Corner Market South' });
  assert.deepStrictEqual(choices(run([branch, earlier({ choice: 'Groceries' })], NOBODY).rows), ['Groceries', 'Groceries']);
  const split = [tx({}), earlier({ choice: 'Groceries' }), earlier({ choice: 'Gifts' })];
  assert.strictEqual(run(split, NOBODY).rows[0].choice, '');
});

test('run: a refund follows what was learned from the purchases; money out never follows money in', () => {
  assert.strictEqual(run([tx({ amount: 5 }), mine({ choice: 'Shopping' })], NOBODY).rows[0].choice, 'Shopping');
  assert.strictEqual(run([tx({}), mine({ amount: 5, choice: 'Salary' })], NOBODY).rows[0].choice, '');
});

test('run: transfers between own accounts are recognised by number, holder name or the matching other side', () => {
  const own = { ibans: ['LU00 0000 0000 0000 0001'], holders: ['Alex Demo Tester'] };
  const rows = [
    tx({ counterparty: 'Somebody', counterpartyAccount: 'LU000000000000000001' }),
    tx({ counterparty: 'TESTER ALEX' }),
    tx({ counterparty: 'Tester Robin' }),
    tx({ counterparty: 'To savings', amount: -250, accountId: 'a1', bookingDate: '2026-03-10' }),
    tx({ counterparty: 'From current', amount: 250, accountId: 'a2', bookingDate: '2026-03-12' }),
    tx({ counterparty: 'Late', amount: 250, accountId: 'a3', bookingDate: '2026-03-20' })
  ];
  assert.deepStrictEqual(choices(run(rows, own).rows), ['Transfer', 'Transfer', '', 'Transfer', 'Transfer', '']);
  const shop = [tx({ amount: -250, classification: 'card' }), tx({ amount: 250, accountId: 'a2', counterparty: 'Other' })];
  assert.deepStrictEqual(choices(run(shop, NOBODY).rows), ['', ''], 'a card payment is never half of a transfer');
});

test('run: card bills and card payments without a merchant are "Not itemised"; bank types fill what is left', () => {
  const rows = [
    tx({ counterparty: '', category: 'MONTHLY_VISA_PAYMENT', description: '4940000000000001 25/02/2026' }),
    tx({ provider: 'trading212', counterparty: '', description: 'WITHDRAW' }),
    tx({ counterparty: 'New Place', category: 'RESTAURANTS' }),
    tx({ counterparty: 'New Shop', category: 'MISCELLANEOUS' })
  ];
  assert.deepStrictEqual(choices(run(rows, NOBODY).rows), ['Not itemised', 'Not itemised', 'Eating out', '']);
});

test('choose: a category goes to the merchant\'s open lines, never over another choice of the owner', () => {
  const rows = [tx({ choice: 'Groceries' }), tx({}), tx({}), mine({ choice: 'Gifts' }), tx({ counterparty: 'Elsewhere' })];
  const done = choose(rows, [0], { now: '2026-04-01T00:00:00Z' }, NOBODY);
  assert.deepStrictEqual(choices(done.rows), ['Groceries', 'Groceries', 'Groceries', 'Gifts', '']);
  assert.strictEqual(done.others, 2);
  assert.deepStrictEqual([done.rows[0].setBy, done.rows[0].chosenAt, done.rows[1].setBy], ['you', '2026-04-01T00:00:00Z', 'auto']);
  assert.deepStrictEqual(done.changed, [0, 1, 2]);
});

test('choose: "Only this one" changes one line', () => {
  const done = choose([tx({ choice: 'Gifts', onlyThis: true }), tx({})], [0], { now: 'x' }, NOBODY);
  assert.deepStrictEqual([choices(done.rows), done.others], [['Gifts', ''], 0]);
});

test('choose: lines from before the upgrade follow only from the replaced category, and choosing it back restores them', () => {
  const rows = [earlier({ choice: 'Shopping' }), earlier({ choice: 'Groceries' }), earlier({ choice: 'Health' })];
  const done = choose(rows, [0], { now: '2026-04-01T00:00:00Z', oldValue: 'Groceries' }, NOBODY);
  assert.deepStrictEqual(choices(done.rows), ['Shopping', 'Shopping', 'Health']);
  const edited = done.rows.map((t, i) => (i === 0 ? { ...t, choice: 'Groceries' } : t));
  assert.deepStrictEqual(choices(choose(edited, [0], { now: '2026-04-02T00:00:00Z', oldValue: 'Shopping' }, NOBODY).rows), ['Groceries', 'Groceries', 'Health']);
});

test('choose: emptying a category lets the sheet decide again', () => {
  const done = choose([tx({ choice: '', setBy: 'you' }), earlier({ choice: 'Groceries' })], [0], { now: 'x', oldValue: 'Gifts' }, NOBODY);
  assert.deepStrictEqual([done.rows[0].choice, done.rows[0].setBy], ['Groceries', 'auto']);
});

test('reading order: open lines first, a merchant together, the largest on top; the rest keeps its order', () => {
  const rows = [
    tx({ transactionId: 'done', choice: 'Gifts' }), tx({ transactionId: 'small', counterparty: 'Small', amountEur: -1 }),
    tx({ transactionId: 'big1', counterparty: 'Big', amountEur: -40 }), tx({ transactionId: 'mid', counterparty: 'Mid', amountEur: -50 }),
    tx({ transactionId: 'big2', counterparty: 'Big', amountEur: -30 })
  ];
  assert.deepStrictEqual(forReading(rows).map((t) => t.transactionId), ['big1', 'big2', 'mid', 'small', 'done']);
});
