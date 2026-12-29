const test = require('node:test');
const assert = require('node:assert');
const BS = require('./load');
const { withMasking } = require('./masking');
const { fourTabs } = require('./four-tabs');

const NOW = Date.parse('2026-04-01T12:00:00Z');
const memProps = () => {
  const m = {};
  return { getProperty: (k) => (k in m ? m[k] : null), setProperty: (k, v) => { m[k] = v; }, deleteProperty: (k) => { delete m[k]; } };
};
const acct = (o) => ({
  provider: 'enablebanking', accountId: 'a1', bank: 'Revolut', connection: 'revolut-niklas',
  holderName: 'Holder X', accountName: 'Main', currency: 'EUR', ibanMasked: '****1111', accountType: 'CACC', product: '', ...o
});
const txn = (o) => ({
  provider: 'enablebanking', bank: '', connection: '', holderName: '', accountName: '', ibanMasked: '', accountId: 'a1',
  transactionId: 't1', bookingDate: '2026-03-30', valueDate: '', status: 'booked', amount: -1, currency: 'EUR',
  amountEur: null, fxRate: null, fxRateDate: '', counterparty: '', description: '', ...o
});

test('connections: key is bank plus holder, cleaned; empty holder is rejected', () => {
  const c = BS.Connections.build({ bankName: 'Danske Bank', country: 'se', holder: ' Niklas J. ' });
  assert.deepStrictEqual(c, { key: 'danske-bank-niklas-j', holder: 'niklas-j', bank: { aspspName: 'Danske Bank', country: 'SE' } });
  assert.strictEqual(BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'niklas' }).key, 'revolut-niklas');
  assert.strictEqual(BS.Connections.label(c), 'Danske Bank (niklas-j)');
  assert.throws(() => BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: '  ' }), { name: 'InputError' });
});

test('connections: store adds, replaces and lists in key order, per bank and holder', () => {
  const store = BS.Connections.create(memProps());
  store.save(BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'partner' }));
  store.save(BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'niklas' }));
  store.save(BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'niklas' }));
  assert.deepStrictEqual(store.all().map((c) => c.key), ['revolut-niklas', 'revolut-partner']);
  assert.strictEqual(store.find('revolut-partner').holder, 'partner');
  assert.strictEqual(store.find('nope'), null);
});

test('bank picker: exact name wins, one partial match resolves, several are listed, none is empty', () => {
  const names = ['Revolut', 'Revolut Business', 'Danske Bank', 'BGL BNP Paribas'];
  assert.strictEqual(BS.Connections.matchBanks(names, 'revolut').bank, 'Revolut');
  assert.strictEqual(BS.Connections.matchBanks(names, 'danske').bank, 'Danske Bank');
  const several = BS.Connections.matchBanks(names, 'rev');
  assert.strictEqual(several.bank, null);
  assert.deepStrictEqual(several.matches, ['Revolut', 'Revolut Business']);
  assert.deepStrictEqual(BS.Connections.matchBanks(names, 'zzz'), { bank: null, matches: [] });
  assert.deepStrictEqual(BS.Connections.matchBanks(names, '  '), { bank: null, matches: [] });
});

test('not-enabled errors are explained, other errors are not', () => {
  assert.match(BS.Connections.explainNotEnabled(BS.Errors.http(403, 'x', 'NO_ACCOUNTS_ADDED')), /Control Panel/);
  assert.match(BS.Connections.explainNotEnabled(BS.Errors.http(403, 'x', 'ACCESS_DENIED')), /Control Panel/);
  assert.strictEqual(BS.Connections.explainNotEnabled(BS.Errors.http(500, 'x', 'ASPSP_ERROR')), null);
  assert.strictEqual(BS.Connections.explainNotEnabled(new Error('x')), null);
});

test('http errors carry the API error code', () => {
  const http = BS.Http.create({
    fetch: () => ({ getResponseCode: () => 422, getContentText: () => JSON.stringify({ message: 'm', error: 'NO_ACCOUNTS_ADDED' }) }),
    sleep() {}, maxRetries: 0 });
  assert.throws(() => http.request({ method: 'GET', url: 'x' }), { name: 'HttpError', apiCode: 'NO_ACCOUNTS_ADDED' });
});

test('flatten: nested objects and arrays become dotted keys, IBANs are masked, null is empty', () => withMasking(BS, true, () => {
  const f = BS.Flatten.flat({ a: { b: 1 }, c: [{ d: 'x' }, 'GB82WEST12345698765432'], e: null, f: true, g: {}, h: [] });
  assert.deepStrictEqual(f, { 'a.b': 1, 'c[0].d': 'x', 'c[1]': '****5432', e: '', f: true });
}));

test('labels: account name falls back to the product, unknown accounts are left untouched', () => {
  const labelsFor = BS.AccountLabels.lookup([acct({}), acct({ accountId: 'a2', accountName: '', product: 'Savings' })]);
  assert.strictEqual(labelsFor('a2').accountName, 'Savings');
  assert.strictEqual(labelsFor('zzz'), null);
  const row = { accountId: 'zzz', bank: 'Other' };
  assert.strictEqual(BS.AccountLabels.stamp(row, labelsFor), row);
  assert.strictEqual(BS.AccountLabels.stamp({ accountId: 'a1' }, labelsFor).connection, 'revolut-niklas');
});

test('session store: migrateKey moves a legacy session once and never overwrites', () => {
  const store = BS.EbSessionStore.create(memProps(), () => NOW);
  store.saveSession('revolut', { sessionId: 'old' });
  assert.strictEqual(store.migrateKey('revolut', 'revolut-niklas'), true);
  assert.strictEqual(store.loadSession('revolut'), null);
  assert.strictEqual(store.loadSession('revolut-niklas').sessionId, 'old');
  assert.strictEqual(store.migrateKey('revolut', 'revolut-niklas'), false);
  store.saveSession('revolut', { sessionId: 'newer' });
  assert.strictEqual(store.migrateKey('revolut', 'revolut-niklas'), false);
  assert.strictEqual(store.loadSession('revolut-niklas').sessionId, 'old');
});

test('two people at one bank keep separate sessions and pending states', () => {
  const store = BS.EbSessionStore.create(memProps(), () => NOW);
  store.saveSession('revolut-niklas', { sessionId: 'n', accounts: [] });
  store.saveSession('revolut-partner', { sessionId: 'p', accounts: [] });
  assert.strictEqual(store.loadSession('revolut-niklas').sessionId, 'n');
  assert.strictEqual(store.loadSession('revolut-partner').sessionId, 'p');
});

function staleSetup(over) {
  const store = BS.EbSessionStore.create(memProps(), () => NOW);
  const connection = BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'niklas' });
  const saved = { sessionId: 's', accessValidUntil: '2027-01-01T00:00:00Z', accounts: [acct({ accountName: '', detailsAt: '' })] };
  store.saveSession(connection.key, saved);
  const asked = [];
  const client = { getAccountDetails: (uid) => { asked.push(uid); return { uid, currency: 'EUR', name: 'Holder X', details: 'Holiday pot', postal_address: { country: 'LU' } }; }, ...over };
  const auth = BS.EbAuth.create({ client, store, connections: BS.Connections.create(memProps()), nowMs: () => NOW, uuid: () => 's', getRedirectUrl: () => 'x' });
  return { store, connection, asked, auth };
}

test('auth.refreshStale reads details for accounts never read, stores API fields apart from the session', () => {
  const { store, connection, asked, auth } = staleSetup();
  const accounts = auth.refreshStale(connection);
  assert.deepStrictEqual(asked, ['a1']);
  assert.strictEqual(accounts[0].accountName, 'Holiday pot');
  assert.ok(accounts[0].detailsAt);
  const saved = store.loadSession(connection.key);
  assert.strictEqual(saved.accounts[0].accountName, 'Holiday pot');
  assert.strictEqual(saved.accounts[0].apiFields, undefined);
  assert.strictEqual(store.loadApiFields('a1')['postal_address.country'], 'LU');
});

test('auth.refreshStale does nothing while details are fresh, and again after the max age', () => {
  const { store, connection, asked, auth } = staleSetup();
  auth.refreshStale(connection);
  asked.length = 0;
  auth.refreshStale(connection);
  assert.deepStrictEqual(asked, []);
  const old = store.loadSession(connection.key);
  old.accounts[0].detailsAt = new Date(NOW - (BS.Config.TRANSACTIONS.DETAILS_MAX_AGE_DAYS + 1) * 86400000).toISOString();
  store.saveSession(connection.key, old);
  auth.refreshStale(connection);
  assert.deepStrictEqual(asked, ['a1']);
});

test('auth.refreshStale keeps the old account when the bank call fails, and needs a session', () => {
  const { store, connection, auth } = staleSetup({ getAccountDetails: () => { throw BS.Errors.http(500, 'down'); } });
  const accounts = auth.refreshStale(connection);
  assert.strictEqual(accounts[0].accountName, '');
  assert.strictEqual(store.loadSession(connection.key).accounts[0].detailsAt, '');
  assert.throws(() => auth.refreshStale({ key: 'nobody' }), { name: 'AuthError' });
});

test('auth.complete stores the connection only when the bank granted accounts', () => {
  const store = BS.EbSessionStore.create(memProps(), () => NOW);
  const connections = BS.Connections.create(memProps());
  const connection = BS.Connections.build({ bankName: 'Danske Bank', country: 'SE', holder: 'niklas' });
  const grant = (accounts) => BS.EbAuth.create({ client: { createSession: () => ({ session_id: 's', accounts }) },
    store, connections, nowMs: () => NOW, uuid: () => 's', getRedirectUrl: () => 'x' });
  store.savePending('empty', { connection, validUntil: '2027-01-01T00:00:00Z' });
  assert.throws(() => grant([]).complete('code', 'empty'), { name: 'AuthError', apiCode: 'NO_ACCOUNTS_ADDED' });
  assert.deepStrictEqual(connections.all(), []);
  assert.strictEqual(store.loadSession(connection.key), null);
  store.savePending('ok', { connection, validUntil: '2027-01-01T00:00:00Z' });
  grant([{ uid: 'd1', currency: 'SEK', name: 'Holder X', details: 'Everyday' }]).complete('code', 'ok');
  assert.deepStrictEqual(connections.all().map((c) => c.key), ['danske-bank-niklas']);
  assert.strictEqual(store.loadSession('danske-bank-niklas').accounts[0].accountName, 'Everyday');
  assert.strictEqual(store.loadApiFields('d1').details, 'Everyday');
});

test('session store: each connection has its own property, and the old single map still reads', () => {
  const props = memProps();
  props.setProperty('EB_SESSIONS', JSON.stringify({ revolut: { sessionId: 'legacy' } }));
  const store = BS.EbSessionStore.create(props, () => NOW);
  assert.strictEqual(store.loadSession('revolut').sessionId, 'legacy');
  assert.strictEqual(store.migrateKey('revolut', 'revolut-niklas'), true);
  assert.strictEqual(store.loadSession('revolut-niklas').sessionId, 'legacy');
  assert.strictEqual(store.loadSession('revolut'), null);
  store.saveSession('danske-bank-niklas', { sessionId: 'd' });
  assert.ok(props.getProperty('EB_SESSION_danske-bank-niklas'));
  assert.strictEqual(JSON.parse(props.getProperty('EB_SESSIONS')).revolut, undefined);
});

function runAll(over) {
  const connections = [
    { key: 'revolut-niklas', holder: 'niklas', bank: { aspspName: 'Revolut' } },
    { key: 'revolut-partner', holder: 'partner', bank: { aspspName: 'Revolut' } },
    { key: 'other-niklas', holder: 'niklas', bank: { aspspName: 'Other' } }
  ];
  let rows = [];
  const sheet = fourTabs();
  const clock = { now: NOW };
  const deps = {
    connections,
    isConnected: (c) => c.key !== 'other-niklas',
    providerFor: (c) => ({
      listAccounts: () => {
        if (c.key === 'revolut-partner') throw BS.Errors.auth('Consent has expired; re-authorize');
        return [acct({ accountId: 'a-' + c.key, connection: c.key })];
      },
      getBalances: (id) => [{ accountId: id, amount: 1 }],
      getTransactions: (id) => [txn({ accountId: id, transactionId: 'x-' + id })]
    }),
    store: { load: () => rows, save: (r) => { rows = r; return r.length; } },
    accounts: sheet.accounts,
    csvEnds: () => ({}),
    nowMs: () => clock.now,
    todayIso: () => '2026-04-01',
    ...over
  };
  return { deps, rows: () => rows, accounts: () => sheet.accountsTab.load(), clock };
}

test('sync all: one lapsed connection does not stop the others; statuses are reported', () => {
  const { deps, rows, accounts } = runAll();
  const outcome = BS.SyncAll.run(deps);
  assert.deepStrictEqual(outcome.results.map((r) => [r.connection, r.status]),
    [['revolut-niklas', 'ok'], ['revolut-partner', 'error'], ['other-niklas', 'not connected']]);
  assert.match(outcome.results[1].error, /expired/);
  assert.deepStrictEqual(rows().map((t) => t.connection), ['revolut-niklas']);
  assert.match(rows()[0].account, /Main$/);
  assert.deepStrictEqual(accounts().map((a) => [a.connection, a.owner, a.upTo]), [['revolut-niklas', 'niklas', '2026-04-01']]);
});

test('sync all: rows of a connection that is not synced keep their labels', () => {
  const { deps, rows } = runAll();
  const earlier = txn({ accountId: 'a-other', transactionId: 'old', account: 'Other Pot', connection: 'other-niklas' });
  deps.store.save([earlier]);
  BS.SyncAll.run(deps);
  const kept = rows().find((t) => t.transactionId === 'old');
  assert.deepStrictEqual([kept.account, kept.connection], ['Other Pot', 'other-niklas']);
});

test('sync all: skips connections once the shared time budget is nearly spent', () => {
  const { deps, accounts } = runAll();
  const real = deps.nowMs;
  // The first call (run start) sees the real time; every later call sees an almost spent budget.
  let first = true;
  deps.nowMs = () => { if (first) { first = false; return real(); } return real() + BS.Config.TRANSACTIONS.TIME_BUDGET_MS - 1000; };
  const outcome = BS.SyncAll.run(deps);
  assert.ok(outcome.results.filter((r) => r.status !== 'not connected').every((r) => r.status === 'skipped: time budget'));
  assert.deepStrictEqual(accounts(), []);
});

test('sync all: the summary has counts per connection and no row content', () => {
  const { deps } = runAll();
  const view = BS.SyncAll.view(BS.SyncAll.run(deps));
  assert.deepStrictEqual([view.table.rows[0].name, view.table.rows[0].counts], ['revolut-niklas', [1, 0]]);
  assert.match(view.table.rows[1].error, /AuthError: Consent has expired/);
  assert.strictEqual(view.table.rows[2].error, 'not connected');
  assert.ok(!JSON.stringify(view).includes('x-a-'));
});

test('auth.complete rejects a pending state saved before connections existed', () => {
  const store = BS.EbSessionStore.create(memProps(), () => NOW);
  store.savePending('old', { bankKey: 'revolut', validUntil: '2026-06-01T00:00:00Z' });
  const auth = BS.EbAuth.create({ client: { createSession: () => assert.fail('must not reach the bank') },
    store, nowMs: () => NOW, uuid: () => 's', getRedirectUrl: () => 'x' });
  assert.throws(() => auth.complete('code', 'old'), /started before an update/);
  assert.strictEqual(store.loadSession('undefined'), null);
});

test('connections.choose accepts listed numbers only', () => {
  const list = [{ key: 'a' }, { key: 'b' }];
  assert.strictEqual(BS.Connections.choose(list, ' 2 ').key, 'b');
  ['0', '3', '', 'x', '1.5', '-1'].forEach((bad) => assert.throws(() => BS.Connections.choose(list, bad), { name: 'InputError' }));
});

test('flatten: account and card numbers are masked by key, the holder name is kept', () => withMasking(BS, true, () => {
  const f = BS.Flatten.flat({
    name: 'Jane Holder', account_id: { other: { identification: '12-34-56 98765432', scheme_name: 'BBAN' } },
    all_account_ids: [{ identification: '12345678' }], card_number: '5500000000000004', sort_code: '123456'
  });
  assert.strictEqual(f.name, 'Jane Holder');
  assert.strictEqual(f['account_id.other.identification'], '****5432');
  assert.strictEqual(f['all_account_ids[0].identification'], '****5678');
  assert.strictEqual(f.card_number, '****0004');
  assert.strictEqual(f.sort_code, '****3456');
  assert.strictEqual(f['account_id.other.scheme_name'], 'BBAN');
  assert.ok(!JSON.stringify(f).includes('98765432'));
}));

test('slug: accents are dropped so names like Asa still work', () => {
  assert.strictEqual(BS.Connections.slug('Åsa Öberg'), 'asa-oberg');
  assert.strictEqual(BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'Åsa' }).key, 'revolut-asa');
});

test('a freshly connected login has its details read on the first sync (detailsAt starts empty)', () => {
  const store = BS.EbSessionStore.create(memProps(), () => NOW);
  const connections = BS.Connections.create(memProps());
  const connection = BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'niklas' });
  const asked = [];
  const client = {
    createSession: () => ({ session_id: 's', accounts: [{ uid: 'n1', currency: 'EUR' }] }),
    getAccountDetails: (uid) => { asked.push(uid); return { uid, currency: 'EUR', details: 'Main' }; }
  };
  const auth = BS.EbAuth.create({ client, store, connections, nowMs: () => NOW, uuid: () => 's', getRedirectUrl: () => 'x' });
  store.savePending('p', { connection, validUntil: '2027-01-01T00:00:00Z' });
  auth.complete('code', 'p');
  assert.strictEqual(store.loadSession(connection.key).accounts[0].detailsAt, '');
  assert.strictEqual(auth.refreshStale(connection)[0].accountName, 'Main');
  assert.deepStrictEqual(asked, ['n1']);
});

test('refreshStale re-throws consent problems (401/403) but tolerates transient errors', () => {
  [401, 403].forEach((status) => {
    const { connection, auth } = staleSetup({ getAccountDetails: () => { throw BS.Errors.http(status, 'no'); } });
    assert.throws(() => auth.refreshStale(connection), { name: 'HttpError', status });
  });
  [429, 500].forEach((status) => {
    const { connection, auth } = staleSetup({ getAccountDetails: () => { throw BS.Errors.http(status, 'later'); } });
    assert.doesNotThrow(() => auth.refreshStale(connection));
  });
});

test('API fields too large for one property are skipped without failing', () => {
  const store = BS.EbSessionStore.create(memProps(), () => NOW);
  assert.strictEqual(store.saveApiFields('a1', { k: 'x'.repeat(9000) }), false);
  assert.deepStrictEqual(store.loadApiFields('a1'), {});
  assert.strictEqual(store.saveApiFields('a1', { k: 'small' }), true);
  assert.strictEqual(store.loadApiFields('a1').k, 'small');
});

test('account name falls back to the readable type and currency when the bank sends no name', () => {
  const labelsFor = BS.AccountLabels.lookup([
    acct({ accountId: 'x', accountName: '', product: '', accountType: 'CACC', currency: 'SEK' }),
    acct({ accountId: 'y', accountName: '', product: '', accountType: 'ZZZZ', currency: 'EUR' }),
    acct({ accountId: 'z', accountName: 'Mine', product: 'P', accountType: 'CACC' })]);
  assert.strictEqual(labelsFor('x').accountName, 'Current account SEK');
  assert.strictEqual(labelsFor('y').accountName, 'ZZZZ EUR');
  assert.strictEqual(labelsFor('z').accountName, 'Mine');
});

test('transactions keep every API field (account numbers masked) for the raw tab', () => withMasking(BS, true, () => {
  const { transactions } = BS.EbNormalize.normalizeTransactions([{
    entry_reference: 'e1', status: 'BOOK', booking_date: '2026-03-01', credit_debit_indicator: 'DBIT',
    transaction_amount: { amount: '5.00', currency: 'EUR' }, creditor: { name: 'Shop' },
    creditor_account: { iban: 'GB82WEST12345698765432' }, bank_transaction_code: { code: 'PMNT' }, merchant_category_code: '5411'
  }], 'a1');
  const f = transactions[0].apiFields;
  assert.strictEqual(f['creditor.name'], 'Shop');
  assert.strictEqual(f['creditor_account.iban'], '****5432');
  assert.strictEqual(f['bank_transaction_code.code'], 'PMNT');
  assert.strictEqual(f.merchant_category_code, '5411');
  assert.ok(!JSON.stringify(f).includes('GB82'));
}));

function migrationSetup(session) {
  const props = memProps();
  if (session) props.setProperty('EB_SESSION_revolut', JSON.stringify(session));
  const store = BS.EbSessionStore.create(props, () => NOW);
  const connections = BS.Connections.create(memProps());
  return { props, store, connections };
}

test('legacy migration moves the session, records the connection once, and is a no-op after the flag', () => {
  const { props, store, connections } = migrationSetup({ sessionId: 'old', accounts: [] });
  BS.LegacyMigration.run(props, store, connections);
  assert.strictEqual(store.loadSession('revolut-niklas').sessionId, 'old');
  assert.strictEqual(store.loadSession('revolut'), null);
  assert.deepStrictEqual(connections.all().map((c) => c.key), ['revolut-niklas']);
  assert.ok(props.getProperty('EB_MIGRATED'));
  props.setProperty('EB_SESSION_revolut', JSON.stringify({ sessionId: 'newer' }));
  BS.LegacyMigration.run(props, store, connections);
  assert.strictEqual(store.loadSession('revolut').sessionId, 'newer', 'flag set: nothing is touched again');
});

test('legacy migration repairs a run that stopped after moving the session but before saving the connection', () => {
  const { props, store, connections } = migrationSetup(null);
  store.saveSession('revolut-niklas', { sessionId: 'moved', accounts: [] });
  BS.LegacyMigration.run(props, store, connections);
  assert.deepStrictEqual(connections.all().map((c) => c.key), ['revolut-niklas']);
});

test('legacy migration converges when two callers run it one after the other', () => {
  const { props, store, connections } = migrationSetup({ sessionId: 'old', accounts: [] });
  const second = memProps();
  BS.LegacyMigration.run(props, store, connections);
  BS.LegacyMigration.run(second, store, connections);
  assert.deepStrictEqual(connections.all().map((c) => c.key), ['revolut-niklas']);
  assert.strictEqual(store.loadSession('revolut-niklas').sessionId, 'old');
});

test('legacy migration with no old session records no connection', () => {
  const { props, store, connections } = migrationSetup(null);
  BS.LegacyMigration.run(props, store, connections);
  assert.deepStrictEqual(connections.all(), []);
  assert.ok(props.getProperty('EB_MIGRATED'));
});

test('a full Script Properties quota gives a clear error for the session and is tolerated for API fields', () => {
  const full = { getProperty: () => null, setProperty: () => { throw new Error('Exceeded storage quota'); }, deleteProperty() {} };
  const store = BS.EbSessionStore.create(full, () => NOW);
  assert.throws(() => store.saveSession('revolut-niklas', { sessionId: 's' }), /Script Properties may be full/);
  assert.strictEqual(store.saveApiFields('a1', { k: 'v' }), false);
});

test('a connect that cannot store API fields still completes', () => {
  const props = memProps();
  const real = props.setProperty;
  props.setProperty = (k, v) => { if (k.startsWith('EB_API_')) throw new Error('quota'); real(k, v); };
  const store = BS.EbSessionStore.create(props, () => NOW);
  const connections = BS.Connections.create(memProps());
  const connection = BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'niklas' });
  const auth = BS.EbAuth.create({ client: { createSession: () => ({ session_id: 's', accounts: [{ uid: 'a1', currency: 'EUR' }] }) },
    store, connections, nowMs: () => NOW, uuid: () => 's', getRedirectUrl: () => 'x' });
  store.savePending('p', { connection, validUntil: '2027-01-01T00:00:00Z' });
  assert.strictEqual(auth.complete('code', 'p').accountCount, 1);
  assert.strictEqual(connections.all().length, 1);
});

test('refreshStale stops reading details once the time budget is spent and leaves the rest for next time', () => {
  const store = BS.EbSessionStore.create(memProps(), () => NOW);
  const connection = BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'niklas' });
  store.saveSession(connection.key, { sessionId: 's', accessValidUntil: '2027-01-01T00:00:00Z',
    accounts: [acct({ accountId: 'a1', detailsAt: '' }), acct({ accountId: 'a2', detailsAt: '' }), acct({ accountId: 'a3', detailsAt: '' })] });
  const asked = [];
  const client = { getAccountDetails: (uid) => { asked.push(uid); return { uid, currency: 'EUR', details: 'N-' + uid }; } };
  const auth = BS.EbAuth.create({ client, store, connections: BS.Connections.create(memProps()), nowMs: () => NOW, uuid: () => 's', getRedirectUrl: () => 'x' });
  const accounts = auth.refreshStale(connection, () => asked.length >= 1);
  assert.deepStrictEqual(asked, ['a1']);
  assert.deepStrictEqual(accounts.map((a) => a.detailsAt !== ''), [true, false, false]);
  asked.length = 0;
  auth.refreshStale(connection);
  assert.deepStrictEqual(asked, ['a2', 'a3'], 'the next sync picks up the rest');
});

test('sync all hands the shared time check to listAccounts', () => {
  const { deps } = runAll({ isConnected: () => true });
  let received;
  deps.connections = deps.connections.slice(0, 1);
  deps.providerFor = () => ({
    listAccounts: (options) => { received = options; return [acct({})]; },
    getBalances: () => [], getTransactions: () => []
  });
  BS.SyncAll.run(deps);
  assert.strictEqual(typeof received.outOfTime, 'function');
  assert.strictEqual(received.outOfTime(), false);
});

test('a failing details call does not block reading accounts, balances or transactions', () => {
  const store = BS.EbSessionStore.create(memProps(), () => NOW);
  const connection = BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'niklas' });
  store.saveSession(connection.key, { sessionId: 's', accessValidUntil: '2027-01-01T00:00:00Z', accounts: [acct({ detailsAt: '' })] });
  const client = {
    getSession: () => ({ status: 'AUTHORIZED' }),
    getAccountDetails: () => { throw BS.Errors.http(500, 'down'); },
    getBalances: () => ({ balances: [{ name: 'b', balance_type: 'ITAV', balance_amount: { amount: '5', currency: 'EUR' } }] }),
    getTransactions: () => ({ transactions: [], continuation_key: null })
  };
  const auth = BS.EbAuth.create({ client, store, connections: BS.Connections.create(memProps()), nowMs: () => NOW, uuid: () => 's', getRedirectUrl: () => 'x' });
  const provider = BS.EnableBankingProvider.create({ connection, client, store, auth, nowMs: () => NOW });
  const accounts = provider.listAccounts();
  assert.strictEqual(accounts.length, 1);
  assert.strictEqual(provider.getBalances('a1')[0].amount, 5);
  assert.deepStrictEqual(provider.getTransactions('a1', { dateFrom: '2026-01-01', dateTo: '2026-01-31' }), []);
});

test('holders that differ only in punctuation map to the same connection, so they replace rather than duplicate', () => {
  const a = BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'A B' });
  const b = BS.Connections.build({ bankName: 'Revolut', country: 'LU', holder: 'A-B' });
  assert.strictEqual(a.key, b.key);
  const store = BS.Connections.create(memProps());
  store.save(a);
  store.save(b);
  assert.strictEqual(store.all().length, 1, 'one connection and one session key, never two that fight');
});
