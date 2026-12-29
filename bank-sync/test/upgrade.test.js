// The one-time step to types and sub-categories. Synthetic people, merchants and account numbers only.
const test = require('node:test');
const assert = require('node:assert');
const BS = require('./load.js');
const { iso } = require('./four-tabs.js');

const row = (o) => ({
  provider: 'csv', connection: 'csv-alex', account: 'Testbank Main', accountId: 'testbank-1', transactionId: 'a', bookingDate: '2026-03-10', status: 'booked',
  amount: -10, currency: 'EUR', amountEur: -10, counterparty: 'Corner Market', description: '', category: '', classification: '', counterpartyAccount: '',
  onlyThis: false, setBy: 'before', chosenAt: '', category1: 'Groceries', ...o
});
const label = (o) => ({ transactionId: 'a', type: 'Essentials', category: 'Groceries', subCategory: 'Other', updatedAt: '2026-03-11T00:00:00Z', ...o });
const build = (o) => BS.Upgrade.build({ rows: [row()], categorised: [label()], history: [], context: { ibans: [], holders: [] }, ...o }, iso);
const byId = (built) => Object.fromEntries(built.transactions.map((t) => [t.transactionId, [t.choice, t.setBy]]));

test('upgrade: old labels keep their names; only two types and a house purchase change', () => {
  const to = (type, category, subCategory, amount) => BS.Upgrade.labelFor({ type, category, subCategory }, amount || -10);
  assert.deepStrictEqual([to('Wants/Pleasure', 'Eating out ', 'Lunch'), to('Extra', 'Mortgage', 'Cellar'), to('Essentials', 'Mortgage', 'Mortgage', -300000),
    to('Essentials', 'Mortgage', 'Mortgage'), to('Internal Transfer', 'Internal Transfer', 'Internal Transfer'), to('Savings', 'Alex Savings', 'Broker'), to('', '', '')],
  ['Wants/Pleasure|Eating out|Lunch', 'One-offs|House purchase|Cellar', 'One-offs|House purchase|Mortgage', 'Essentials|Mortgage|Mortgage',
    'Transfer|Internal Transfer|', 'Savings|Alex Savings|Broker', '']);
});

test('upgrade: a line gets its old label back; a later own choice wins; filled-in lines are decided again', () => {
  const built = build({
    rows: [row(), row({ transactionId: 'b', setBy: 'auto', category1: 'Gifts' }), row({ transactionId: 'c', setBy: 'you', chosenAt: '2026-04-01', counterparty: 'Toy Demo', category1: 'Gifts' }),
      row({ transactionId: 'd', counterparty: 'Unknown Demo', category1: 'Health' })],
    categorised: [label(), label({ transactionId: 'c' })]
  });
  assert.deepStrictEqual(byId(built), { a: ['Essentials|Groceries|Other', 'before'], b: ['Essentials|Groceries|Other', 'auto'], c: ['Wants/Pleasure|Gifts|', 'you'], d: ['Essentials|Health|', 'before'] });
  assert.ok(built.categories.some((c) => c.category === 'Groceries' && c.sub === 'Other'));
  assert.ok(BS.Categories.onList(built.categories)(BS.Categories.CARD_BILL), 'labels the code gives are on the list');
});

test('upgrade: older transactions find their label by id, or by what they say', () => {
  const old = { Source: 'Closed Alex ', Date: '2024-05-01', Amount: '-1,234.50', Operation: 'Trip', Type: 'Wants/Pleasure', Category: 'Vacation', 'Sub-Category': 'Travel' };
  const id = 'history-' + BS.Hash.fnv1a(['Closed Alex', '2024-05-01', -1234.5, 'Trip', ''].join('|')) + '-1';
  const older = (o) => row({ provider: 'history', account: 'Closed Alex', bookingDate: '2024-05-01', amount: -1234.5, amountEur: -1234.5, counterparty: '', description: 'Trip', category1: 'Travel', ...o });
  ['history-other-1', id].forEach((transactionId) => {
    assert.deepStrictEqual(Object.values(byId(build({ rows: [older({ transactionId })], history: [old] }))), [['Wants/Pleasure|Vacation|Travel', 'before']]);
  });
});

test('planning tabs: every reference to an old tab is replaced, inputs and own formulas stay', () => {
  const at = (columns, tab) => BS.Overview.ranges(columns, tab);
  const translate = BS.PlanningTabs.translator(at(BS.TransactionsTab.COLUMNS, 'Transactions'), at(BS.SmallTabs.ACCOUNT_COLUMNS, 'Accounts'));
  const old = ['dash_calc', 'spend_history', 'manual_balances'];
  [
    '=AVERAGE(dash_calc!$AM$2:$AM$13)', '=AVERAGE(dash_calc!$AO$2:$AO$13)', '=dash_calc!$N$7', '=ROUND(dash_calc!$AQ$15,-2)',
    '="Balances as of "&TEXT(DATEVALUE(dash_calc!E2),"d mmm yyyy")', '="Last "&dash_calc!$AL$16&" complete months · "&dash_calc!$AL$15',
    '=SUMIFS(dash_calc!$D$2:$D$19,dash_calc!$A$2:$A$19,$B28,dash_calc!$C$2:$C$19,"Cash")',
    '=IFERROR(TEXT(DATEVALUE(INDEX(dash_calc!$E$2:$E$19,MATCH($B28,dash_calc!$A$2:$A$19,0))),"d mmm"),"–")',
    '=AVERAGE(dash_calc!$AN$2:$AN$13)-SUM(D25:D32)',
    '=IFERROR(SUM(FILTER(spend_history!$R$2:$R,spend_history!$P$2:$P=$C16,spend_history!$Q$2:$Q=$B16,ISNUMBER(MATCH(spend_history!$N$2:$N,dash_calc!$AK$2:$AK$13,0)))),0)/dash_calc!$AL$16'
  ].forEach((f) => {
    const now = translate(f);
    assert.ok(BS.PlanningTabs.reads(f, old) && !BS.PlanningTabs.reads(now, old), now);
    assert.ok(/Transactions!|Accounts!/.test(now) && now.split('(').length === now.split(')').length, now);
  });
  assert.ok(translate('=AVERAGE(dash_calc!$AN$2:$AN$13)-SUM(D25:D32)').endsWith('-SUM(D25:D32)'));
  ['=N($C16)*$D16', 1000, true, 'Why', ''].forEach((v) => assert.strictEqual(translate(v), v));
});
