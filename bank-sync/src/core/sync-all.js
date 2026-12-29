/**
 * @fileoverview One sync: reads every connection in turn (balances, then transactions), adds the details some sources
 * give for other sources' rows (card merchants from a CSV report), converts to EUR, fills the categories and brings
 * `Accounts` up to date. One connection failing (e.g. a lapsed consent) never stops the others, and the time budget is
 * shared.
 */
(function (ns) {
  /**
   * @typedef {Object} SyncAllDeps
   * @property {Array<import('./config.js').ConnectionConfig>} connections - What to sync.
   * @property {function(import('./config.js').ConnectionConfig): boolean} isConnected - Whether a session exists.
   * @property {function(import('./config.js').ConnectionConfig): import('../providers/bank-provider.js').BankProvider} providerFor
   * @property {{load: function(): Array<Object>, save: function(Array<Object>): number}} store - The `Transactions` tab.
   * @property {Object} accounts - The accounts for this run (`Accounts.create`).
   * @property {function(): Array<{type: string, category: string, sub: string}>} [categories] - The `Categories` list.
   * @property {{save: function(import('../sheets/investments.js').Reading): void}} [investments] - The `Investments` tab.
   * @property {function(): Object<string, string>} csvEnds - End of the newest export per CSV account id.
   * @property {function(): number} nowMs - Clock.
   * @property {function(): string} todayIso - Today's date in the configured time zone.
   * @property {{convertTransactions: function(Array<Object>): Object, convertBalances: function(Array<Object>): Object}} [fx]
   *   FX service for this run; without it the EUR columns are left as they are.
   */

  /**
   * @typedef {Object} FxOutcome
   * @property {number} changed - Transactions whose EUR columns were set or corrected.
   * @property {number} missing - Transactions still without a rate.
   * @property {number} waiting - Transactions dated today whose rate is not published yet.
   * @property {number} balancesMissing - Fresh balances without a rate.
   * @property {Array<string>} failed - Redacted per-currency fetch errors.
   * @property {string} [error] - Redacted message if the FX step itself failed.
   */

  /**
   * @typedef {Object} ConnectionResult
   * @property {string} connection - Connection key.
   * @property {string} status - 'ok', 'not connected', 'skipped: time budget' or 'error'.
   * @property {string} [error] - Redacted message when status is 'error'.
   * @property {import('./txn-sync.js').TxnSyncResult} [transactions] - Counts when status is 'ok'.
   */

  /**
   * Syncs one connection.
   * @param {import('./config.js').ConnectionConfig} connection - Connection.
   * @param {SyncAllDeps} deps - Services.
   * @param {number} budgetMs - Time left for it.
   * @param {number} startedAt - When the whole run started (epoch ms).
   * @returns {{accounts: Array<Object>, balances: Array<Object>, transactions: Object, holdings: ?Array<Object>,
   *   enrichments: Array<import('./txn-merge.js').Enrichment>}} What was read and the counts.
   * @throws {Error} Any provider error; TimeBudget when the time is up before every balance was read.
   */
  function syncOne(connection, deps, budgetMs, startedAt) {
    const provider = deps.providerFor(connection);
    const outOfTime = function () { return deps.nowMs() - startedAt > ns.Config.TRANSACTIONS.TIME_BUDGET_MS; };
    const accounts = deps.accounts.assign(provider.listAccounts({ outOfTime: outOfTime }), connection);
    const balances = accounts.reduce(function (all, account) {
      if (outOfTime()) throw ns.Errors.create('TimeBudget', 'Time budget reached while reading balances');
      return all.concat(provider.getBalances(account.accountId));
    }, []);
    const transactions = ns.TxnSync.run({
      provider: provider, accounts: accounts, store: deps.store, nowMs: deps.nowMs, todayIso: deps.todayIso, budgetMs: budgetMs
    });
    const enrichments = typeof provider.getEnrichments === 'function' ? provider.getEnrichments() : [];
    // Read last: a source without holdings, or no time left, must not cost the transactions.
    const holdings = typeof provider.getHoldings === 'function' && deps.investments && !outOfTime()
      ? accounts.reduce(function (all, account) { return all.concat(provider.getHoldings(account.accountId)); }, []) : null;
    return { accounts: accounts, balances: balances, transactions: transactions, holdings: holdings, enrichments: enrichments };
  }

  /**
   * Writes the holdings and today's value to `Investments`. Skipped when an investment account was not read completely,
   * so its history never shows a drop that did not happen. A failure is reported, never thrown.
   * @param {Array<Object>} holdings - Open positions of every account.
   * @param {Array<Object>} balances - Converted balances.
   * @param {SyncAllDeps} deps - Services.
   * @returns {?{error: string}} The failure, if any.
   */
  function keepInvestments(holdings, balances, deps) {
    try {
      const converted = deps.fx ? deps.fx.convertBalances(holdings).rows : holdings;
      const value = function (kind) {
        return balances.filter(function (b) { return b.valueKind === kind; }).reduce(function (sum, b) { return sum + b.amountEur; }, 0);
      };
      if (converted.concat(balances.filter(function (b) { return b.valueKind; })).some(function (x) { return typeof x.amountEur !== 'number'; })) return null;
      deps.investments.save({ holdings: converted, today: deps.todayIso(), total: value('total'), investments: value('investments') });
      return null;
    } catch (e) {
      return { error: ns.Redact.text(e.name + ': ' + e.message) };
    }
  }

  /**
   * Applies the details read in this run to the stored rows (after every connection, so rows fetched
   * in the same run are there). A failure is reported, never thrown: the rest of the run still lands.
   * @param {Array<import('./txn-merge.js').Enrichment>} details - Details from all providers.
   * @param {SyncAllDeps} deps - Services.
   * @returns {?{read: number, enriched: number, error: (string|undefined)}} Counts, or null if none were read.
   */
  function applyEnrichments(details, deps) {
    if (!details.length) return null;
    const outcome = { read: details.length, enriched: 0 };
    try {
      const done = ns.TxnMerge.enrich(deps.store.load(), details);
      if (done.enriched) deps.store.save(done.rows);
      outcome.enriched = done.enriched;
    } catch (e) {
      outcome.error = ns.Redact.text(e.name + ': ' + e.message);
    }
    return outcome;
  }

  /**
   * Fills the categories and puts the lines in reading order, as one last write.
   * @param {SyncAllDeps} deps - Services.
   * @returns {{toSort: number}} How many lines have no category.
   */
  function sortOut(deps) {
    const rows = deps.store.load().filter(ns.Accounts.keeps);
    const done = ns.Categorise.run(ns.TxnMerge.sortRows(rows), Object.assign({ categories: deps.categories && deps.categories() },
      ns.Accounts.context(deps.accounts.rows())));
    deps.store.save(ns.Categorise.forReading(done.rows));
    return { toSort: done.rows.filter(function (t) { return !ns.Categories.isSorted(t.choice); }).length };
  }

  /**
   * Runs the sync for all connections.
   * @param {SyncAllDeps} deps - Injected services.
   * @returns {{results: Array<ConnectionResult>, details: ?Object, fx: ?FxOutcome, toSort: number,
   *   accounts: {due: Array<{name: string, action: string}>, error: (string|undefined)}, investments: ?{error: string}}} Per-connection outcome, the
   *   details applied (null if none were read), the EUR conversion counts (null without `deps.fx`), the lines without
   *   a category, and the accounts that need something. No transaction content.
   */
  function run(deps) {
    const cfg = ns.Config.TRANSACTIONS;
    const startedAt = deps.nowMs();
    let balances = [];
    let enrichments = [];
    let readIds = [];
    let holdings = null;
    let missed = false;

    const results = deps.connections.map(function (connection) {
      const result = { connection: connection.key, status: 'ok' };
      const left = cfg.TIME_BUDGET_MS - (deps.nowMs() - startedAt);
      if (!deps.isConnected(connection)) {
        result.status = 'not connected';
      } else if (left < cfg.MIN_CONNECTION_BUDGET_MS) {
        result.status = 'skipped: time budget';
      } else {
        try {
          const done = syncOne(connection, deps, left, startedAt);
          balances = balances.concat(done.balances);
          enrichments = enrichments.concat(done.enrichments);
          result.transactions = done.transactions;
          if (done.holdings) holdings = (holdings || []).concat(done.holdings);
          if (done.transactions.complete) readIds = readIds.concat(done.accounts.map(function (a) { return a.accountId; }));
        } catch (e) {
          if (e.name === 'TimeBudget') {
            result.status = 'skipped: time budget';
          } else {
            result.status = 'error';
            result.error = ns.Redact.text(e.name + ': ' + e.message);
          }
        }
      }
      if (result.status !== 'ok' && connection.provider === ns.Config.TRADING212.PROVIDER_ID) missed = true;
      return result;
    });

    const details = applyEnrichments(enrichments, deps);
    const fx = deps.fx ? { changed: 0, missing: 0, waiting: 0, balancesMissing: 0, failed: [] } : null;
    if (fx) {
      guardFx(fx, function () {
        const converted = deps.fx.convertBalances(balances);
        balances = converted.rows;
        fx.balancesMissing = converted.missing;
        const rows = deps.fx.convertTransactions(deps.store.load());
        if (rows.changed) deps.store.save(rows.rows);
        fx.changed = rows.changed;
        fx.missing = rows.missing;
        fx.waiting = rows.waiting;
        fx.failed = rows.failed;
      });
    }
    const sorted = sortOut(deps);
    const accounts = deps.accounts.update({
      balances: balances, readIds: readIds, csvEnds: deps.csvEnds(), transactions: deps.store.load(), today: deps.todayIso()
    });
    const investments = holdings && !missed ? keepInvestments(holdings, balances, deps) : null;
    return { results: results, details: details, fx: fx, toSort: sorted.toSort, accounts: accounts, investments: investments };
  }

  /**
   * Runs the FX step so that a failure is reported instead of stopping the sync; the EUR columns are then left as
   * they were.
   * @param {FxOutcome} fx - Outcome to record the error on.
   * @param {function(): void} step - The step.
   */
  function guardFx(fx, step) {
    try {
      step();
    } catch (e) {
      fx.error = ns.Redact.text(e.name + ': ' + e.message);
    }
  }

  /**
   * @typedef {Object} SummaryLine
   * @property {string} text - The line.
   * @property {boolean} [error] - True when it reports a failure.
   */

  /**
   * What to say after the connections: only what the owner can act on, and failures.
   * @param {Object} outcome - From `run`.
   * @returns {Array<SummaryLine>} Lines (counts and account names only).
   */
  function stepLines(outcome) {
    const lines = [{ text: 'Lines to sort: ' + (outcome.toSort || 'none') }];
    if (outcome.details && outcome.details.error) lines.push({ text: 'Card details could not be added (' + outcome.details.error + ')', error: true });
    const fx = outcome.fx;
    if (fx) {
      if (fx.missing) lines.push({ text: 'Without an exchange rate: ' + fx.missing + ' transactions' });
      fx.failed.forEach(function (f) { lines.push({ text: 'Rates unavailable for ' + f, error: true }); });
      if (fx.error) lines.push({ text: 'EUR conversion failed (' + fx.error + ')', error: true });
    }
    if (outcome.accounts && outcome.accounts.error) lines.push({ text: 'Accounts could not be updated (' + outcome.accounts.error + ')', error: true });
    if (outcome.investments) lines.push({ text: 'Investments could not be updated (' + outcome.investments.error + ')', error: true });
    return lines;
  }

  /**
   * The run as a view for the summary window (`SummaryView.render`).
   * @param {Object} outcome - From `run`.
   * @returns {import('./summary-view.js').View} View (counts and account names only).
   */
  function view(outcome) {
    const ok = outcome.results.filter(function (r) { return r.status === 'ok'; });
    const failed = outcome.results.length - ok.length;
    const lines = stepLines(outcome);
    const unfinished = ok.some(function (r) { return !r.transactions.complete; });
    const added = ok.reduce(function (sum, r) { return sum + r.transactions.added; }, 0);
    const problems = failed || lines.some(function (l) { return l.error; });
    const due = (outcome.accounts && outcome.accounts.due) || [];
    return {
      headline: {
        tone: problems ? 'error' : unfinished || due.length ? 'warn' : 'ok',
        text: (problems ? 'Finished with problems' : unfinished ? 'Not finished, run it again to continue' : 'Up to date') + ': ' +
          added + (added === 1 ? ' new transaction' : ' new transactions')
      },
      table: {
        title: 'What was read', columns: ['Source', 'New', 'Changed'],
        rows: outcome.results.map(function (r) {
          if (r.status !== 'ok') return { name: r.connection, error: r.status + (r.error ? ' (' + r.error + ')' : '') };
          return { name: r.connection, counts: [r.transactions.added, r.transactions.updated], note: r.transactions.complete ? undefined : 'run again to continue' };
        })
      },
      lines: lines,
      list: due.length ? { title: 'To do on Accounts', items: due, more: 0 } : null
    };
  }

  ns.SyncAll = { run: run, view: view };
})(globalThis.BankSync);
