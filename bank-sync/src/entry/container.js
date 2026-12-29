/**
 * @fileoverview Composition root: wires Apps Script services into the modules.
 */
(function (ns) {
  /**
   * Builds the shared object graph (Enable Banking client, sessions and connections, Script Properties, clock).
   * @returns {{store: Object, auth: Object, client: Object, props: Object, connections: Object,
   *   nowMs: function(): number}} Wired services.
   */
  function services() {
    const props = ns.Gas.props();
    const nowMs = function () { return Date.now(); };
    const token = ns.EbToken.create({
      props: props,
      cache: ns.Gas.cache(),
      nowSeconds: function () { return Math.floor(nowMs() / 1000); },
      jwtDeps: ns.Gas.jwtDeps()
    });
    const client = ns.EbClient.create(ns.Gas.http(), token.getToken);
    const store = ns.EbSessionStore.create(props, nowMs);
    const connections = ns.Connections.create(props);
    ns.LegacyMigration.run(props, store, connections);
    const auth = ns.EbAuth.create({
      client: client,
      store: store,
      connections: connections,
      getRedirectUrl: function () { return props.getProperty(ns.Config.PROPERTY_KEYS.EB_REDIRECT_URL); },
      nowMs: nowMs,
      uuid: function () { return Utilities.getUuid(); }
    });
    return { store: store, auth: auth, client: client, props: props, connections: connections, nowMs: nowMs };
  }

  /**
   * Apps Script helpers a provider may need (Trading 212: HTTP with its rate-limit hook, Base64, local dates;
   * CSV import: its Drive folder).
   * @param {function(): number} [msLeft] - Time left in the current sync run.
   * @returns {import('../core/provider-registry.js').ProviderEnv} Helpers.
   */
  function providerEnv(msLeft) {
    const formatDate = ns.Gas.dateFormatter(ns.Config.TIMEZONE);
    return {
      http: ns.Gas.http,
      base64: ns.Gas.base64,
      toLocalDate: function (iso) { return formatDate(new Date(iso)); },
      msLeft: msLeft,
      driveFolder: ns.Gas.driveFolder
    };
  }

  /**
   * Builds a provider for one connection.
   * @param {import('../core/config.js').ConnectionConfig} connection - Login or API key to serve.
   * @param {Object} [wired] - Services from `services()`, to avoid wiring twice.
   * @param {import('../core/provider-registry.js').ProviderEnv} [env] - Helpers; built when omitted.
   * @returns {import('../providers/bank-provider.js').BankProvider} Provider.
   */
  function providerFor(connection, wired, env) {
    return ns.ProviderRegistry.create(connection, wired || services(), env || providerEnv());
  }

  /**
   * Builds the FX service for one run: ECB rates from Frankfurter, kept in the script cache. Each transaction stores
   * the rate it was converted at, so there is nothing to keep on a tab.
   * @param {function(): string} todayIso - Today's date.
   * @returns {Object} FxService.
   */
  function fxService(todayIso) {
    return ns.FxService.create({
      fetchRates: ns.Frankfurter.create(ns.Gas.http()).fetchRates,
      rates: { load: function () { return {}; }, save: function () { return 0; } },
      cache: ns.Gas.cache(),
      todayIso: todayIso
    });
  }

  /**
   * Runs an action while no sync or edit writes `Transactions`. The flushes make it read what the last holder wrote,
   * and write its own changes before the next one reads.
   * @param {function(): *} action - Work to run.
   * @returns {*} What the action returns.
   */
  function exclusive(action) {
    return ns.Lock.hold(LockService.getDocumentLock(), ns.Config.TRANSACTIONS.LOCK_WAIT_MS, function () {
      SpreadsheetApp.flush();
      const result = action();
      SpreadsheetApp.flush();
      return result;
    });
  }

  /**
   * The tabs of the spreadsheet.
   * @param {Object} spreadsheet - Spreadsheet.
   * @returns {{accountsTab: Object, categoriesTab: Object, accounts: Object, store: Object, investments: Object, ready: function(): boolean,
   *   refresh: function(): void, refreshDropdowns: function(Array<Object>, Array<number>, Array<Object>): void}} The tables,
   *   the accounts of this run, whether the tabs are there in their current form, a way to lay out `Overview` and every
   *   dropdown after the category list or the lines changed, and one to set the dropdowns of some lines.
   */
  function tabs(spreadsheet) {
    const formatDate = ns.Gas.dateFormatter(ns.Config.TIMEZONE);
    const accountsTab = ns.SmallTabs.accounts(spreadsheet, formatDate);
    const categoriesTab = ns.SmallTabs.categories(spreadsheet);
    const accounts = ns.Accounts.create(accountsTab);
    const store = ns.TransactionsTab.create(spreadsheet, formatDate, function () { return ns.Accounts.counts(accounts.rows()); }, exclusive);
    return {
      accountsTab: accountsTab, categoriesTab: categoriesTab, accounts: accounts, store: store,
      // `Transactions` alone proves nothing: Sheets ignores case, so it also finds the old `transactions`.
      ready: function () { return accountsTab.complete() && categoriesTab.complete() && store.complete(); },
      investments: ns.Investments.create(spreadsheet, formatDate, accountsTab.position),
      refreshDropdowns: function (rows, positions, list) {
        ns.Look.dropdowns(spreadsheet, store.position, ns.Categories.tree(list, []), rows, positions);
      },
      refresh: function () {
        const rows = store.load();
        const list = categoriesTab.load();
        const used = rows.map(function (t) { return t.choice; });
        ns.Look.dropdowns(spreadsheet, store.position, ns.Categories.tree(list, []), rows);
        const dates = rows.map(function (t) { return t.bookingDate; }).filter(Boolean).sort();
        const thisYear = Number(formatDate(new Date()).slice(0, 4));
        ns.Look.overview(spreadsheet, ns.Categories.tree(list, used), {
          firstYear: Number((dates[0] || String(thisYear)).slice(0, 4)), thisYear: thisYear,
          transactionsAt: store.position, accountsAt: accountsTab.position
        });
      }
    };
  }

  /**
   * Runs one sync and lays out `Overview` again. Used by the menu and by the daily trigger, so both do the same.
   * @param {Object} wired - Services from `services()`.
   * @returns {Object} Outcome of `SyncAll.run`.
   * @throws {Error} ConfigError before the upgrade to types and sub-categories.
   */
  function sync(wired) {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = tabs(spreadsheet);
    if (!sheet.ready()) throw ns.Errors.config('Run "Upgrade > 1. Add types and sub-categories" in the Bank Sync menu first');
    const formatDate = ns.Gas.dateFormatter(ns.Config.TIMEZONE);
    const todayIso = function () { return formatDate(new Date()); };
    const startedAt = wired.nowMs();
    const env = providerEnv(function () { return startedAt + ns.Config.TRANSACTIONS.TIME_BUDGET_MS - wired.nowMs(); });
    const outcome = ns.SyncAll.run({
      connections: ns.ProviderRegistry.connections(wired),
      isConnected: function (c) { return ns.ProviderRegistry.isConnected(c, wired); },
      providerFor: function (c) { return providerFor(c, wired, env); },
      store: sheet.store,
      accounts: sheet.accounts,
      categories: sheet.categoriesTab.load,
      investments: sheet.investments,
      csvEnds: function () { return ns.CsvFolders.exportEnds(wired.props); },
      nowMs: wired.nowMs,
      todayIso: todayIso,
      fx: fxService(todayIso)
    });
    ns.Look.transactions(spreadsheet, sheet.store.position);
    ns.Look.smallTabs(spreadsheet);
    sheet.refresh();
    ns.Look.investments(spreadsheet);
    return outcome;
  }

  /**
   * Builds the daily-sync services. Sync all runs under the script lock.
   * @returns {import('../core/auto-sync.js').AutoSyncDeps} Dependencies for `AutoSync.runTriggered`.
   */
  function autoSyncDeps() {
    const wired = services();
    const nowLabel = ns.Gas.dateTimeFormatter(ns.Config.TIMEZONE);
    return {
      triggers: ns.Gas.triggers(),
      lastRun: ns.LastRun.create(wired.props),
      sync: function () {
        return ns.Lock.run(LockService, ns.Config.TRANSACTIONS.LOCK_WAIT_MS, function () { return sync(wired); });
      },
      consents: function () { return ns.ProviderRegistry.consents(wired); },
      send: ns.Gas.mailOwner(),
      props: wired.props,
      nowMs: wired.nowMs,
      nowLabel: function () { return nowLabel(new Date()); }
    };
  }

  /**
   * Builds the Trading 212 report export services: one API client per key with its secret, the exports
   * folders, the triggers and the script lock (the same one Sync all takes, so a request, a check and a
   * sync never interleave their Script Property writes).
   * @returns {import('../providers/trading212/t212-export.js').ExportDeps} Dependencies for `T212Export`.
   */
  function exportDeps() {
    const wired = services();
    const formatDate = ns.Gas.dateFormatter(ns.Config.TIMEZONE);
    const startedAt = wired.nowMs();
    const msLeft = function () { return startedAt + ns.Config.TRADING212.EXPORT_BUDGET_MS - wired.nowMs(); };
    let rows = null;
    /** Oldest stored booking date of a connection's rows (read once per run), or ''. */
    const firstDate = function (c) {
      if (!rows) rows = tabs(SpreadsheetApp.getActiveSpreadsheet()).store.load();
      return ns.T212Export.oldestDate(rows, c.key);
    };
    return {
      connections: ns.T212Credentials.connections(wired.props).filter(function (c) { return ns.T212Credentials.isComplete(wired.props, c); }),
      clientFor: function (c) {
        const http = ns.Gas.http({ retryDelayMs: ns.T212RateLimit.hook(wired.nowMs, msLeft) });
        return ns.T212Client.create(http, ns.T212Credentials.credentials(wired.props, c), ns.Gas.base64);
      },
      props: wired.props,
      folder: ns.Gas.driveFolder,
      triggers: ns.Gas.triggers(),
      withLock: function (action) { return ns.Lock.run(LockService, ns.Config.TRANSACTIONS.LOCK_WAIT_MS, action); },
      nowMs: wired.nowMs,
      todayIso: function () { return formatDate(new Date()); },
      firstDate: firstDate
    };
  }

  /**
   * Builds the Pluxee sign-in service for the Connect Pluxee / Finish Pluxee connection menu steps.
   * @returns {{start: function(string): {holder: string, url: string}, finish: function(string): {holder: string}}}
   */
  function pluxeeConnect() {
    const props = ns.Gas.props();
    return ns.PluxeeConnect.create({
      http: ns.Gas.http(),
      tokenHttp: ns.Gas.http({ maxRetries: 0 }),
      cache: ns.Gas.cache(),
      uuid: function () { return Utilities.getUuid(); },
      sha256: ns.Gas.sha256Base64Url,
      saveToken: function (holder, token) { ns.PluxeeCredentials.saveToken(props, holder, token); }
    });
  }

  ns.Container = {
    services: services, providerFor: providerFor, fxService: fxService, tabs: tabs, sync: sync,
    autoSyncDeps: autoSyncDeps, exportDeps: exportDeps, pluxeeConnect: pluxeeConnect
  };
})(globalThis.BankSync);
