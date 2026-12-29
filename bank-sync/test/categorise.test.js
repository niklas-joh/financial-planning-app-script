// Categories learned from the owner's own choices. Synthetic people and merchants only.
const test = require('node:test');
const assert = require('node:assert');
const BS = require('./load.js');

const { run, choose, forReading, merchantKey } = BS.Categorise;
const { TRANSFER, CARD_BILL, CARD_PAYMENT } = BS.Categories;
const [SHOPPING, GROCERIES, GIFTS, HEALTH, SALARY] =
  ['Wants/Pleasure|Shopping|', 'Essentials|Groceries|Market', 'Wants/Pleasure|Gifts|', 'Essentials|Health|', 'Income|Work|Salary'];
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
    mine({ choice: SHOPPING, chosenAt: '2026-03-11T00:00:00Z' }),
    mine({ choice: GROCERIES, chosenAt: '2026-03-12T00:00:00Z' }),
    earlier({ choice: GIFTS }), earlier({ choice: GIFTS })
  ];
  const done = run(rows, NOBODY);
  assert.deepStrictEqual(choices(done.rows), [GROCERIES, SHOPPING, GROCERIES, GIFTS, GIFTS]);
  assert.deepStrictEqual(done.changed, [0]);
  assert.strictEqual(done.rows[0].setBy, 'auto');
  assert.deepStrictEqual(run(done.rows, NOBODY).changed, [], 'running again changes nothing');
});

test('run: a line ticked "Only this one" teaches nothing', () => {
  assert.deepStrictEqual(choices(run([tx({}), mine({ choice: GIFTS, onlyThis: true })], NOBODY).rows), ['', GIFTS]);
});

test('run: earlier lines count by clear majority, then by brand; a split merchant stays to sort', () => {
  const branch = tx({ counterparty: 'Corner Market South' });
  assert.deepStrictEqual(choices(run([branch, earlier({ choice: GROCERIES })], NOBODY).rows), [GROCERIES, GROCERIES]);
  const split = [tx({}), earlier({ choice: GROCERIES }), earlier({ choice: GIFTS })];
  assert.strictEqual(run(split, NOBODY).rows[0].choice, '');
});

test('run: a refund follows what was learned from the purchases; money out never follows money in', () => {
  assert.strictEqual(run([tx({ amount: 5 }), mine({ choice: SHOPPING })], NOBODY).rows[0].choice, SHOPPING);
  assert.strictEqual(run([tx({}), mine({ amount: 5, choice: SALARY })], NOBODY).rows[0].choice, '');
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
  assert.deepStrictEqual(choices(run(rows, own).rows), [TRANSFER, TRANSFER, '', TRANSFER, TRANSFER, '']);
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
  assert.deepStrictEqual(choices(run(rows, NOBODY).rows), [CARD_BILL, CARD_PAYMENT, 'Wants/Pleasure|Eating out|', '']);
});

test('choose: a category goes to the merchant\'s open lines, never over another choice of the owner', () => {
  const rows = [tx({ choice: GROCERIES }), tx({}), tx({}), mine({ choice: GIFTS }), tx({ counterparty: 'Elsewhere' })];
  const done = choose(rows, [0], { now: '2026-04-01T00:00:00Z' }, NOBODY);
  assert.deepStrictEqual(choices(done.rows), [GROCERIES, GROCERIES, GROCERIES, GIFTS, '']);
  assert.strictEqual(done.others, 2);
  assert.deepStrictEqual([done.rows[0].setBy, done.rows[0].chosenAt, done.rows[1].setBy], ['you', '2026-04-01T00:00:00Z', 'auto']);
  assert.deepStrictEqual(done.changed, [0, 1, 2]);
});

test('choose: "Only this one" changes one line', () => {
  const done = choose([tx({ choice: GIFTS, onlyThis: true }), tx({})], [0], { now: 'x' }, NOBODY);
  assert.deepStrictEqual([choices(done.rows), done.others], [[GIFTS, ''], 0]);
});

test('choose: lines from before the upgrade follow only from the replaced category, and choosing it back restores them', () => {
  const rows = [earlier({ choice: SHOPPING }), earlier({ choice: GROCERIES }), earlier({ choice: HEALTH })];
  const done = choose(rows, [0], { now: '2026-04-01T00:00:00Z', replaced: [GROCERIES] }, NOBODY);
  assert.deepStrictEqual(choices(done.rows), [SHOPPING, SHOPPING, HEALTH]);
  const edited = done.rows.map((t, i) => (i === 0 ? { ...t, choice: GROCERIES } : t));
  assert.deepStrictEqual(choices(choose(edited, [0], { now: '2026-04-02T00:00:00Z', replaced: [SHOPPING] }, NOBODY).rows), [GROCERIES, GROCERIES, HEALTH]);
});

test('choose: emptying a category lets the sheet decide again', () => {
  const done = choose([tx({ choice: '', setBy: 'you' }), earlier({ choice: GROCERIES })], [0], { now: 'x', replaced: [GIFTS] }, NOBODY);
  assert.deepStrictEqual([done.rows[0].choice, done.rows[0].setBy], [GROCERIES, 'auto']);
});

test('reading order: open lines first, a merchant together, the largest on top; the rest keeps its order', () => {
  const rows = [
    tx({ transactionId: 'done', choice: GIFTS }), tx({ transactionId: 'small', counterparty: 'Small', amountEur: -1 }),
    tx({ transactionId: 'big1', counterparty: 'Big', amountEur: -40 }), tx({ transactionId: 'mid', counterparty: 'Mid', amountEur: -50 }),
    tx({ transactionId: 'big2', counterparty: 'Big', amountEur: -30 })
  ];
  assert.deepStrictEqual(forReading(rows).map((t) => t.transactionId), ['big1', 'big2', 'mid', 'small', 'done']);
});

test('run: a merchant whose lines differ only by sub-category gets the category; a type alone teaches nothing', () => {
  const rows = [tx({}), earlier({ choice: 'Wants/Pleasure|Eating out|Lunch' }), earlier({ choice: 'Wants/Pleasure|Eating out|Dinner' })];
  assert.strictEqual(run(rows, NOBODY).rows[0].choice, 'Wants/Pleasure|Eating out|');
  assert.strictEqual(run([tx({}), mine({ choice: 'Essentials||' })], NOBODY).rows[0].choice, '');
});

test('run: money out to an own account is savings when earlier payments to it were; the receiving side is a transfer', () => {
  const own = { ibans: [], holders: ['Alex Tester'] };
  const saved = 'Savings|Alex Savings|Broker';
  const rows = [tx({ counterparty: 'Alex Tester' }), earlier({ counterparty: 'Alex Tester', choice: saved }), tx({ counterparty: 'Alex Tester', amount: 10 })];
  assert.deepStrictEqual(choices(run(rows, own).rows), [saved, saved, TRANSFER]);
  assert.deepStrictEqual(choices(run([mine({ counterparty: 'Broker', choice: saved }), tx({ counterparty: 'Broker', amount: 10 })], NOBODY).rows), [saved, '']);
});

test('run: an exchange inside the Trading 212 account and money sent to it are transfers, not spending', () => {
  const t212 = (o) => tx({ provider: 'trading212', counterparty: '', description: o.amount > 0 ? 'DEPOSIT' : 'WITHDRAW', amountEur: o.amount, ...o });
  const rows = [t212({ amount: -5000 }), t212({ amount: 5400, amountEur: 4991, currency: 'USD' }), t212({ amount: 40000 }), t212({ amount: -30 })];
  assert.deepStrictEqual(choices(run(rows, NOBODY).rows), [TRANSFER, TRANSFER, TRANSFER, CARD_PAYMENT]);
});

test('run: the bank\'s payment type only gives labels on the Categories list', () => {
  const list = (sub) => ({ ...NOBODY, categories: [{ type: 'Wants/Pleasure', category: 'Vacation', sub }] });
  const hotel = tx({ counterparty: 'New Hotel', category: 'HOTELS' });
  assert.deepStrictEqual(['Accommodation', 'Food'].map((s) => run([hotel], list(s)).rows[0].choice), ['Wants/Pleasure|Vacation|Accommodation', 'Wants/Pleasure|Vacation|']);
  assert.strictEqual(run([tx({ counterparty: 'New Place', category: 'RESTAURANTS' })], list('Food')).rows[0].choice, '');
});
