/**
 * @fileoverview The Apps Script side of the one-time step to types and sub-categories: copies the file, splits the
 * Category column, builds `Investments`, connects the owner's planning tabs to the new ones and, as a separate step,
 * deletes the old tabs. Remove with `core/upgrade.js`.
 */
(function (ns) {
  const HISTORY_TAB = 'All Transactions';
  /** The owner's own tabs; kept, but some of their formulas read old tabs. */
  const PLANNING = Object.freeze([ns.Config.TABS.EMERGENCY_FUND, ns.Config.TABS.SCENARIOS]);
  const OLD_TABS = Object.freeze([
    'Dashboard', 'data_coverage', 'old transactions', 'investment_transactions', 'unclassified_transactions', 'holdings', 'daily_values',
    'raw_accounts', 'raw_balances', 'raw_transactions', 'rates', 'account_owners', 'categorised', 'categoriser_issues',
    'categoriser_taxonomy', 'categoriser_rules', 'categoriser_review', 'manual_balances', 'derived_balances', 'dash_calc',
    'history_monthly', 'history_categories', 'tx_cat', 'spend_history', 'Data Sources'
  ]);

  /**
   * @param {?Object} sheet - Sheet, or null.
   * @returns {Array<Object>} Its rows by header.
   */
  function rowsOf(sheet) {
    return sheet && sheet.getLastRow() > 1 ? ns.Upgrade.objects(sheet.getDataRange().getValues()) : [];
  }

  /**
   * @param {string} link - Link of the old sheet, or '' to go on without it.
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
   * @param {Object} sheet - `Transactions` with its one Category column.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @returns {Array<Object>} Its transactions; `category1` is that category.
   */
  function oneColumnRows(sheet, formatDate) {
    const columns = ns.TransactionsTab.COLUMNS.filter(function (c) { return !c.shown; });
    return rowsOf(sheet).filter(function (o) { return o.transactionId !== ''; }).map(function (o) {
      const t = { category1: String(o.Category || '') };
      columns.forEach(function (c) {
        if (['type', 'cat', 'sub', 'was'].indexOf(c.key) !== -1) return;
        const v = o[c.header];
        t[c.key] = c.type === 'number' ? ns.Upgrade.number(v) : c.type === 'flag' ? v === true : v instanceof Date ? formatDate(v) : String(v === undefined ? '' : v);
      });
      return t;
    });
  }

  /**
   * Makes room for the new columns: Type before Category, Sub-category after it, and the hidden one at the end.
   * @param {Object} sheet - `Transactions`.
   */
  function addColumns(sheet) {
    const at = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].indexOf('Category') + 1;
    sheet.insertColumnAfter(at);
    sheet.getRange(1, at + 1).setValue('Sub-category');
    sheet.insertColumnBefore(at);
    sheet.getRange(1, at).setValue('Type');
    const last = sheet.getLastColumn();
    if (sheet.getMaxColumns() === last) sheet.insertColumnAfter(last);
    sheet.getRange(1, last + 1).setValue('was');
  }

  /**
   * Fills `Investments` from the last holdings and the value history the earlier version kept.
   * @param {Object} spreadsheet - Spreadsheet.
   * @param {Object} tab - From `Investments.create`.
   * @param {function(Date): string} formatDate - Date to ISO date.
   */
  function bringInvestments(spreadsheet, tab, formatDate) {
    const n = ns.Upgrade.number;
    const byDate = {};
    rowsOf(spreadsheet.getSheetByName('daily_values')).forEach(function (d) {
      const date = ns.Upgrade.isoDate(d.date, formatDate);
      if (!date || n(d.totalEur) === null) return;
      const line = byDate[date] || (byDate[date] = [date, 0, 0, 0]);
      [d.cashEur, d.investmentsEur, d.totalEur].forEach(function (v, i) { line[i + 1] += n(v) || 0; });
    });
    const days = Object.keys(byDate).sort().map(function (d) { return byDate[d]; });
    if (!days.length) return;
    const last = days[days.length - 1];
    const holdings = rowsOf(spreadsheet.getSheetByName('holdings')).filter(function (h) { return n(h.amountEur) !== null; }).map(function (h) {
      return { name: String(h.name || ''), ticker: String(h.ticker || ''), amount: n(h.amount), amountEur: n(h.amountEur), totalCost: n(h.totalCost) };
    });
    tab.save({ holdings: holdings, today: last[0], total: last[3], investments: last[2] }, days);
  }

  /**
   * Points the formulas of the planning tabs at the new tabs. Everything else on them stays.
   * @param {Object} spreadsheet - Spreadsheet.
   * @param {Object} sheet - From `Container.tabs`.
   */
  function connectPlanning(spreadsheet, sheet) {
    const tabs = ns.Config.TABS;
    const translate = ns.PlanningTabs.translator(
      ns.Overview.ranges(ns.TransactionsTab.COLUMNS, tabs.TRANSACTIONS, sheet.store.position),
      ns.Overview.ranges(ns.SmallTabs.ACCOUNT_COLUMNS, tabs.ACCOUNTS, sheet.accountsTab.position));
    PLANNING.forEach(function (name) {
      const s = spreadsheet.getSheetByName(name);
      if (!s) return;
      const range = s.getDataRange();
      const formulas = range.getFormulas();
      range.getValues().forEach(function (row, r) {
        row.forEach(function (value, c) {
          const now = formulas[r][c] || value;
          const next = translate(now);
          if (next === now) return;
          const cell = s.getRange(r + 1, c + 1);
          if (formulas[r][c]) cell.setFormula(next); else cell.setValue(next);
        });
      });
    });
  }

  /**
   * Runs the step. Nothing is written before the copy is made.
   * @param {string} historyLink - Link of the old sheet with older transactions, or ''.
   * @returns {Array<string>} What to tell the owner.
   * @throws {Error} When it was done already or the transactions are not there.
   */
  function run(historyLink) {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const formatDate = ns.Gas.dateFormatter(ns.Config.TIMEZONE);
    const sheet = ns.Container.tabs(spreadsheet);
    if (sheet.store.complete()) throw ns.Errors.config('This step is done already');
    const transactions = spreadsheet.getSheetByName(ns.Config.TABS.TRANSACTIONS);
    if (!transactions || !sheet.accountsTab.complete()) throw ns.Errors.config('The tabs Transactions and Accounts are not in this file');
    const built = ns.Upgrade.build({
      rows: oneColumnRows(transactions, formatDate), categorised: rowsOf(spreadsheet.getSheetByName('categorised')),
      history: historyFrom(historyLink), context: ns.Accounts.context(sheet.accounts.rows())
    }, formatDate);

    const copyName = spreadsheet.getName() + ' (before sub-categories, ' + formatDate(new Date()) + ')';
    ns.Gas.copyFile(spreadsheet.getId(), copyName);
    try {
      bringInvestments(spreadsheet, sheet.investments, formatDate);
      spreadsheet.getSheetByName(ns.Config.TABS.CATEGORIES).clear().getDataRange().clearDataValidations();
      sheet.categoriesTab.save(built.categories);
      addColumns(transactions);
      sheet.store.save(built.transactions);
      connectPlanning(spreadsheet, sheet);
      ns.Look.transactions(spreadsheet, sheet.store.position);
      ns.Look.smallTabs(spreadsheet);
      sheet.refresh();
      ns.Look.investments(spreadsheet);
    } catch (e) {
      throw ns.Errors.create('UpgradeError', 'The upgrade stopped half-way (' + e.message + '). The file as it was is in your Drive: ' + copyName);
    }
    const tabs = ns.Config.TABS;
    [tabs.OVERVIEW, tabs.TRANSACTIONS, tabs.ACCOUNTS, tabs.CATEGORIES, tabs.INVESTMENTS].concat(PLANNING).filter(function (name) {
      return spreadsheet.getSheetByName(name);
    }).forEach(function (name, i) {
      spreadsheet.setActiveSheet(spreadsheet.getSheetByName(name));
      spreadsheet.moveActiveSheet(i + 1);
    });
    spreadsheet.setActiveSheet(spreadsheet.getSheetByName(tabs.OVERVIEW));
    return ['Copy of the file in your Drive: ' + copyName].concat(built.report, stillReading(spreadsheet).map(function (cell) {
      return 'Still reads an old tab: ' + cell;
    }), ['', 'Look at the tabs. When they are right, run Upgrade > 2. Delete the old tabs.']);
  }

  /**
   * @param {Object} spreadsheet - Spreadsheet.
   * @returns {Array<string>} Cells on kept tabs whose formula reads an old tab.
   */
  function stillReading(spreadsheet) {
    const out = [];
    spreadsheet.getSheets().filter(function (s) { return OLD_TABS.indexOf(s.getName()) === -1; }).forEach(function (s) {
      s.getDataRange().getFormulas().forEach(function (row, r) {
        row.forEach(function (f, c) {
          if (f && ns.PlanningTabs.reads(f, OLD_TABS)) out.push(s.getName() + ' ' + s.getRange(r + 1, c + 1).getA1Notation());
        });
      });
    });
    return out;
  }

  /**
   * @returns {Array<string>} The old tabs still in the file.
   * @throws {Error} Before the first step, or while a kept tab still reads one of them.
   */
  function oldTabs() {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!ns.Container.tabs(spreadsheet).ready()) throw ns.Errors.config('Run "1. Add types and sub-categories" first');
    const reading = stillReading(spreadsheet);
    if (reading.length) throw ns.Errors.config('Nothing was deleted: these cells still read an old tab: ' + reading.slice(0, 10).join(', '));
    return OLD_TABS.filter(function (name) { return spreadsheet.getSheetByName(name); });
  }

  /**
   * @param {Array<string>} names - From `oldTabs`.
   */
  function deleteOldTabs(names) {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    names.forEach(function (name) {
      const sheet = OLD_TABS.indexOf(name) !== -1 && spreadsheet.getSheetByName(name);
      if (sheet) spreadsheet.deleteSheet(sheet);
    });
  }

  ns.UpgradeSheet = { run: run, oldTabs: oldTabs, deleteOldTabs: deleteOldTabs };
})(globalThis.BankSync);
