// The summary window: Sync all's outcome as a view (headline, connections table, steps, accounts to update)
// and its HTML. Synthetic names only.
const test = require('node:test');
const assert = require('node:assert');
const BS = require('./load.js');

const ok = (connection, added, extra) => ({
  connection, status: 'ok', transactions: Object.assign({ added, updated: 0, removed: 0, complete: true }, extra)
});
const fx = (extra) => Object.assign({ changed: 1, missing: 0, waiting: 1, balancesMissing: 0, failed: [] }, extra);
const due = (n) => Array.from({ length: n }, (_, i) => ({ name: 'Testbank Account ' + i, action: 'export 2026-08-31 to today' }));

test('sync view: a clean run is green and says how many lines there are to sort', () => {
  const view = BS.SyncAll.view({ results: [ok('testbank-alex', 0), ok('csv-alex', 2)], details: null, fx: fx(), toSort: 5, accounts: { due: [] } });
  assert.deepStrictEqual(view.headline, { tone: 'ok', text: 'Up to date: 2 new transactions' });
  assert.deepStrictEqual(view.table.rows.map((r) => [r.name, r.counts]), [['testbank-alex', [0, 0]], ['csv-alex', [2, 0]]]);
  assert.deepStrictEqual(view.lines.map((l) => l.text), ['Lines to sort: 5']);
  assert.strictEqual(view.list, null);
});

test('sync view: accounts that need something become a list and turn the headline yellow', () => {
  const view = BS.SyncAll.view({ results: [ok('testbank-alex', 1)], details: null, fx: null, toSort: 0, accounts: { due: due(3) } });
  assert.strictEqual(view.headline.tone, 'warn');
  assert.deepStrictEqual([view.list.title, view.list.items.length], ['To do on Accounts', 3]);
});

test('sync view: failures are red (connection, step); an unfinished connection asks to run again', () => {
  const failed = BS.SyncAll.view({
    results: [ok('testbank-alex', 1), { connection: 'otherbank-alex', status: 'error', error: 'HttpError: 500' }],
    details: null, fx: fx({ failed: ['SEK (HttpError: 503)'] }), toSort: 0, accounts: { due: [], error: 'Error: boom' }
  });
  assert.deepStrictEqual(failed.headline, { tone: 'error', text: 'Finished with problems: 1 new transaction' });
  assert.deepStrictEqual(failed.table.rows[1], { name: 'otherbank-alex', error: 'error (HttpError: 500)' });
  assert.deepStrictEqual(failed.lines.filter((l) => l.error).map((l) => l.text), [
    'Rates unavailable for SEK (HttpError: 503)', 'Accounts could not be updated (Error: boom)']);
  const unfinished = BS.SyncAll.view({ results: [ok('testbank-alex', 3, { complete: false })], details: null, fx: null, toSort: 0, accounts: { due: [] } });
  assert.strictEqual(unfinished.headline.text, 'Not finished, run it again to continue: 3 new transactions');
  assert.strictEqual(unfinished.table.rows[0].note, 'run again to continue');
});

test('summary html: everything is escaped; labels and values are cells; zero rows are greyed; errors are red', () => {
  const page = BS.SummaryView.render({
    headline: { tone: 'error', text: 'Bad <run>' },
    table: { title: 'Connections', columns: ['Connection', 'Added'], rows: [
      { name: 'a<b', counts: [0], note: '' }, { name: 'c', counts: [4], note: 'note & more' }, { name: 'd', error: 'error (<x>)' }] },
    lines: [{ text: 'Raw tabs: 3 accounts.' }, { text: 'EUR conversion failed (<y>)', error: true }],
    list: { title: '1 account needs an update', items: [{ name: 'Bank "A"', action: 'no data yet' }], more: 3 },
    extra: ['', '- row | with: colon', 'Still masked: none. Every stored row holds full account numbers.']
  });
  const html = page.html;
  assert.ok(!/<run>|<b|<x>|<y>|"A"/.test(html.replace(/<\/?(div|table|tr|td)[^>]*>/g, '')), 'no raw text reaches the page');
  assert.match(html, /background:#fce8e6[^>]*>Bad &lt;run&gt;</);
  assert.match(html, /color:#80868b"><td[^>]*>a&lt;b</);
  assert.match(html, /font-weight:bold[^>]*>4</);
  assert.match(html, /note &amp; more/);
  assert.match(html, /color:#c5221f"><td[^>]*>d<\/td><td colspan="1"[^>]*>error \(&lt;x&gt;\)</);
  assert.match(html, />Raw tabs<\/td><td[^>]*>3 accounts</);
  assert.match(html, /color:#c5221f;">EUR conversion failed \(&lt;y&gt;\)</);
  assert.match(html, />Bank &quot;A&quot;<\/td><td[^>]*>no data yet</);
  assert.match(html, />and 3 more</);
  assert.match(html, /colspan="2"[^>]*>- row \| with: colon</);
  assert.match(html, />Still masked<\/td><td[^>]*>none\. Every stored row holds full account numbers\.</);
  assert.strictEqual(page.width, 560);
});

test('summary html: the window grows with the content up to a cap', () => {
  const small = BS.SummaryView.render(BS.SummaryView.fromText('one\ntwo'));
  const big = BS.SummaryView.render(BS.SummaryView.fromText(Array.from({ length: 80 }, (_, i) => 'line ' + i).join('\n')));
  assert.ok(small.height < 120 && small.height > 60);
  assert.strictEqual(big.height, 560);
});
