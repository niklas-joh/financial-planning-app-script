/**
 * @fileoverview The Apps Script side of the one-time upgrade: copies the file, reads the old tabs, writes the new ones
 * (`Upgrade.build` decides what goes in them) and, as a separate step, deletes the old tabs. Remove with `core/upgrade.js`.
 */
(function (ns) {
  /** Tab with the transactions from before the sync, in the old sheet the owner names. Only read. */
  const HISTORY_TAB = 'All Transactions';
  const OLD_TRANSACTIONS = 'transactions';
  /** `transactions` and `Transactions` are the same name to Sheets, so the old tab is renamed first. */
  const RENAMED = 'old transactions';
  const OLD_TABS = Object.freeze([
    'Dashboard', 'Emergency Fund', 'Cash Flow Scenarios', 'data_coverage', RENAMED, 'investment_transactions',
    'unclassified_transactions', 'holdings', 'daily_values', 'raw_accounts', 'raw_balances', 'raw_transactions', 'rates',
    'account_owners', 'categorised', 'categoriser_issues', 'categoriser_taxonomy', 'categoriser_rules', 'categoriser_review',
    'manual_balances', 'derived_balances', 'dash_calc', 'history_monthly', 'history_categories', 'tx_cat', 'spend_history', 'Data Sources'
  ]);

  /**
   * @param {Object} spreadsheet - Spreadsheet.
   * @param {string} name - Exact tab name (case counts).
   * @returns {?Object} The sheet, or null.
   */
  function exactly(spreadsheet, name) {
    return spreadsheet.getSheets().filter(function (s) { return s.getName() === name; })[0] || null;
  }

  /**
   * @param {?Object} sheet - Sheet, or null.
   * @returns {Array<Object>} Its rows by header.
   */
  function rowsOf(sheet) {
    return sheet && sheet.getLastRow() > 1 ? ns.Upgrade.objects(sheet.getDataRange().getValues()) : [];
  }

  /**
   * @param {string} link - Link of the old sheet, or '' to leave the older transactions out.
   * @returns {Array<Object>} Its transactions.
   * @throws {Error} When it is not a sheet link or has no transactions tab.
   */
  function historyFrom(link) {
    if (!link) return [];
    const id = (/\/d\/([\w-]{20,})/.exec(link) || [])[1];
    const sheet = id && SpreadsheetApp.openById(id).getSheetByName(HISTORY_TAB);
    if (!sheet) throw ns.Errors.config('That is not the link of a Google Sheet with the tab "' + HISTORY_TAB + '". Nothing was changed');
    return rowsOf(sheet);
  }

  /**
   * Copies the file and builds the new tabs. Nothing is written to the file before the check in `Upgrade.build` passed.
   * @param {string} historyLink - Link of the old sheet with older transactions, or ''.
   * @returns {Array<string>} What to tell the owner.
   * @throws {Error} When the new tabs are there already, the old ones are missing, or the totals differ.
   */
  function run(historyLink) {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const formatDate = ns.Gas.dateFormatter(ns.Config.TIMEZONE);
    const tabs = ns.Config.TABS;
    const fresh = [tabs.OVERVIEW, tabs.TRANSACTIONS, tabs.ACCOUNTS, tabs.CATEGORIES];
    const there = fresh.filter(function (name) { return exactly(spreadsheet, name); });
    if (there.length) {
      throw ns.Errors.config('These new tabs exist already: ' + there.join(', ') + '. To run the upgrade again, delete them first');
    }
    const source = exactly(spreadsheet, OLD_TRANSACTIONS) || exactly(spreadsheet, RENAMED);
    if (!source) throw ns.Errors.config('The old tab ' + OLD_TRANSACTIONS + ' is not in this file');

    const today = formatDate(new Date());
    const old = function (name) { return rowsOf(exactly(spreadsheet, name)); };
    const manual = ns.Container.fxService(function () { return today; }).convertBalances(old('manual_balances').map(function (m) {
      return Object.assign({}, m, { amount: ns.Upgrade.number(m.amount) || 0, empty: ns.Upgrade.number(m.amount) === null });
    }));
    if (manual.failed.length) throw ns.Errors.create('DataError', 'No exchange rate for the typed balances (' + manual.failed.join('; ') + '); try again later');
    const built = ns.Upgrade.build({
      transactions: rowsOf(source), unclassified: old('unclassified_transactions'), categorised: old('categorised'),
      owners: old('account_owners'), coverage: old('data_coverage'), balances: old('raw_balances'),
      manual: manual.rows.map(function (m) { return m.empty ? Object.assign({}, m, { amountEur: null }) : m; }),
      history: historyFrom(historyLink)
    }, today, formatDate);

    const copyName = spreadsheet.getName() + ' (before 4 tabs, ' + today + ')';
    ns.Gas.copyFile(spreadsheet.getId(), copyName);
    if (source.getName() !== RENAMED) source.setName(RENAMED);
    const sheet = ns.Container.tabs(spreadsheet);
    try {
      sheet.categoriesTab.save(built.categories);
      sheet.accountsTab.save(built.accounts);
      sheet.store.save(built.transactions);
      ns.Look.transactions(spreadsheet);
      ns.Look.smallTabs(spreadsheet);
      sheet.refreshOverview();
    } catch (e) {
      throw ns.Errors.create('UpgradeError', 'The upgrade stopped half-way (' + e.message + '). Your old tabs are unchanged. Delete the ' +
        'tabs ' + fresh.join(', ') + ' that are there, then run the upgrade again');
    }
    fresh.forEach(function (name, i) {
      spreadsheet.setActiveSheet(spreadsheet.getSheetByName(name));
      spreadsheet.moveActiveSheet(i + 1);
    });
    spreadsheet.setActiveSheet(spreadsheet.getSheetByName(tabs.OVERVIEW));
    return ['Copy of the file in your Drive: ' + copyName].concat(built.report,
      ['', 'Look at Overview and Transactions. When they are right, run Upgrade > 2. Delete the old tabs.']);
  }

  /** @returns {Array<string>} The old tabs still in the file. Empty until the new tabs exist. */
  function oldTabs() {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!ns.Container.tabs(spreadsheet).ready()) throw ns.Errors.config('Run "Upgrade to 4 tabs" first');
    return OLD_TABS.filter(function (name) { return exactly(spreadsheet, name); });
  }

  /**
   * @param {Array<string>} names - From `oldTabs`.
   */
  function deleteOldTabs(names) {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    names.forEach(function (name) {
      const sheet = OLD_TABS.indexOf(name) !== -1 && exactly(spreadsheet, name);
      if (sheet) spreadsheet.deleteSheet(sheet);
    });
  }

  ns.UpgradeSheet = { run: run, oldTabs: oldTabs, deleteOldTabs: deleteOldTabs };
})(globalThis.BankSync);
