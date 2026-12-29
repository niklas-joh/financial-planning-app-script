/**
 * @fileoverview How the tabs look: widths, colours, dropdowns, hidden columns and the chart. Only presentation; the
 * values come from the table modules and `Overview.build`.
 */
(function (ns) {
  const INK = '#202124';
  const MUTED = '#5f6368';
  const LINE = '#dadce0';
  const HEAD = '#f1f3f4';
  const TO_SORT = '#fef7e0';
  const TEAL = '#2a6b61';
  const AMBER = '#e0a458';
  const GREY = '#9aa0a6';
  const EURO = '€#,##0;-€#,##0;"–"';
  const EURO_CENTS = '€#,##0.00;-€#,##0.00';
  const VISIBLE = 10;
  const SUB_CATEGORY_HELP = 'Add sub-categories on the Categories tab';
  /** Background of a type on `Transactions`. */
  const TYPE_COLOURS = Object.freeze({ INCOME: '#e6f4ea', ESSENTIALS: '#e8f0fe', WANTS: '#fef0dc', SAVINGS: '#dff3f0', ONE_OFFS: '#f3e8fd' });

  /**
   * Header, font and the hidden columns of a list tab.
   * @param {Object} sheet - Sheet.
   * @param {Array<number>} widths - Width of each column the owner sees; the ones after them are hidden.
   */
  function list(sheet, widths) {
    const columns = sheet.getLastColumn();
    sheet.getRange(1, 1, sheet.getMaxRows(), columns).setFontFamily('Arial').setFontSize(10).setFontColor(INK).setVerticalAlignment('middle');
    sheet.getRange(1, 1, 1, columns).setFontWeight('bold').setBackground(HEAD);
    widths.forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
    sheet.showColumns(1, widths.length);
    if (columns > widths.length) sheet.hideColumns(widths.length + 1, columns - widths.length);
    sheet.setFrozenRows(1);
  }

  /**
   * @param {Object} sheet - Sheet.
   * @param {number} spare - Empty lines to include, for lines the owner adds.
   * @returns {number} How many lines get tick boxes and dropdowns (column B always has a value).
   */
  function lines(sheet, spare) {
    const used = sheet.getRange(2, 2, sheet.getMaxRows() - 1, 1).getValues().filter(function (r) { return r[0] !== ''; }).length;
    return Math.max(1, Math.min(sheet.getMaxRows() - 1, used + spare));
  }

  /** @returns {Object} A tick box. */
  function tick() {
    return SpreadsheetApp.newDataValidation().requireCheckbox().build();
  }

  /**
   * @param {Array<string>} values - Choices.
   * @returns {Object} A dropdown that takes nothing else.
   */
  function pick(values) {
    return SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(false).build();
  }

  /**
   * Formats `Transactions`. Columns keep their place, so this may run again.
   * @param {Object} spreadsheet - Spreadsheet.
   * @param {function(string): number} at - Where a column sits.
   */
  function transactions(spreadsheet, at) {
    const C = ns.Categories;
    const sheet = spreadsheet.getSheetByName(ns.Config.TABS.TRANSACTIONS);
    list(sheet, [90, 170, 90, 220, 260, 95, 120, 150, 150, 100]);
    const height = sheet.getMaxRows() - 1;
    sheet.getRange(2, at('amountEur'), height, 1).setNumberFormat(EURO_CENTS);
    const count = lines(sheet, 0);
    sheet.getRange(2, at('type'), count, 1).setDataValidation(pick(C.TYPE_LIST.slice()));
    sheet.getRange(2, at('onlyThis'), count, 1).setDataValidation(tick());
    const type = sheet.getRange(2, at('type'), height, 1);
    sheet.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($A2<>"",INDEX($A2:$Z2,1,' + at('cat') + ')="")').setBackground(TO_SORT).setRanges([sheet.getRange(2, 1, height, VISIBLE)]).build()]
      .concat(Object.keys(TYPE_COLOURS).map(function (k) {
        return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(C.TYPES[k]).setBackground(TYPE_COLOURS[k]).setRanges([type]).build();
      })));
    const filter = sheet.getFilter();
    if (filter && filter.getRange().getNumColumns() === VISIBLE) return;
    if (filter) filter.remove();
    sheet.getRange(1, 1, sheet.getMaxRows(), VISIBLE).createFilter();
  }

  /**
   * Gives lines their Category and Sub-category dropdowns, with only what fits the cell before: the categories of the
   * line's type (all of them without one), and the sub-categories of its category.
   * @param {Object} spreadsheet - Spreadsheet.
   * @param {function(string): number} at - Where a column sits.
   * @param {Array<{type: string, category: string, subs: Array<string>}>} tree - From `Categories.tree`.
   * @param {Array<Object>} rows - Every transaction, in the order of the tab.
   * @param {Array<number>} [positions] - Only from the first to the last of these.
   */
  function dropdowns(spreadsheet, at, tree, rows, positions) {
    const first = positions && positions.length ? Math.min.apply(null, positions) : 0;
    const last = positions && positions.length ? Math.max.apply(null, positions) : rows.length - 1;
    if (last < first) return;
    const made = {};
    const once = function (key, make) { return made[key] || (made[key] = make()); };
    const unique = function (values) { return values.filter(function (v, i) { return values.indexOf(v) === i; }); };
    const none = function () {
      return SpreadsheetApp.newDataValidation().requireFormulaSatisfied('=FALSE').setAllowInvalid(false).setHelpText(SUB_CATEGORY_HELP).build();
    };
    const slice = rows.slice(first, last + 1).map(function (t) { return ns.Categories.parts(t.choice); });
    const categories = slice.map(function (x) {
      return [once(x.type, function () {
        const names = unique(tree.filter(function (c) { return !x.type || c.type === x.type; }).map(function (c) { return c.category; }));
        return names.length ? pick(names) : none();
      })];
    });
    const subs = slice.map(function (x) {
      return [once('sub ' + x.type + '|' + x.category, function () {
        const c = tree.filter(function (y) { return y.type === x.type && y.category === x.category; })[0];
        return c && c.subs.length ? pick(c.subs) : none();
      })];
    });
    const sheet = spreadsheet.getSheetByName(ns.Config.TABS.TRANSACTIONS);
    sheet.getRange(first + 2, at('cat'), slice.length, 1).setDataValidations(categories);
    sheet.getRange(first + 2, at('sub'), slice.length, 1).setDataValidations(subs);
  }

  /**
   * Formats `Accounts` and `Categories`.
   * @param {Object} spreadsheet - Spreadsheet.
   */
  function smallTabs(spreadsheet) {
    const accounts = spreadsheet.getSheetByName(ns.Config.TABS.ACCOUNTS);
    list(accounts, [65, 250, 95, 110, 110, 100, 135, 380]);
    accounts.getRange(2, 5, accounts.getMaxRows() - 1, 1).setNumberFormat(EURO);
    accounts.getRange(2, 6, accounts.getMaxRows() - 1, 2).setNumberFormat('d mmm yyyy');
    const count = lines(accounts, 10);
    accounts.getRange(2, 1, count, 1).setDataValidation(tick());
    accounts.getRange(2, 4, count, 1).setDataValidation(pick(ns.Accounts.KINDS.slice()));
    const categories = spreadsheet.getSheetByName(ns.Config.TABS.CATEGORIES);
    list(categories, [130, 200, 200]);
    categories.getRange(2, 1, categories.getMaxRows() - 1, 1).setDataValidation(pick(ns.Categories.TYPE_LIST.slice()));
  }

  /**
   * Writes and formats `Overview`; the year, the month and Show or Hide stay as the owner chose them.
   * @param {Object} spreadsheet - Spreadsheet.
   * @param {Array<{type: string, category: string, subs: Array<string>, loose: boolean}>} categories - From `Categories.tree`.
   * @param {{firstYear: number, thisYear: number, transactionsAt: function(string): number, accountsAt: function(string): number}} options -
   *   Years to choose from and where the columns sit.
   */
  function overview(spreadsheet, categories, options) {
    const tab = ns.Config.TABS.OVERVIEW;
    const existing = spreadsheet.getSheetByName(tab);
    const sheet = existing || spreadsheet.insertSheet(tab, 0);
    const kept = existing ? { year: Number(existing.getRange('B3').getValue()) || undefined, month: String(existing.getRange('D3').getValue() || '') || undefined,
      subs: String(existing.getRange(ns.Overview.SUBS).getValue() || '') || undefined } : {};
    const grid = ns.Overview.build(categories, Object.assign({}, options, kept));
    const rows = grid.rows;
    const bottom = rows.last;
    // The rows move when a category is added, so formats and the chart are laid again on a clean tab.
    sheet.getCharts().forEach(function (c) { sheet.removeChart(c); });
    sheet.showRows(1, sheet.getMaxRows());
    if (sheet.getMaxRows() < bottom) sheet.insertRowsAfter(sheet.getMaxRows(), bottom - sheet.getMaxRows());
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).clear().clearDataValidations();
    sheet.setHiddenGridlines(true);
    sheet.getRange(1, 1, bottom, ns.Overview.EVER).setValues(grid.cells).setFontFamily('Arial').setFontSize(10).setFontColor(INK);

    sheet.hideColumns(ns.Overview.EVER);
    sheet.getRange(rows.header - 1, 1).setFontColor(MUTED);
    sheet.setColumnWidth(1, 210);
    sheet.setColumnWidths(2, ns.Overview.WIDTH - 1, 78);
    sheet.getRange('A1').setFontSize(18).setFontWeight('bold');
    sheet.getRange('A2').setFontColor(MUTED);
    sheet.getRange('A4').setFontColor(MUTED);
    sheet.getRange('B3').setNumberFormat('0').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(grid.years.map(String), true).build());
    sheet.getRange('D3').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(grid.months, true).build());
    sheet.getRange(ns.Overview.SUBS).setDataValidation(pick([ns.Overview.SHOW, ns.Overview.HIDE]));
    sheet.getRangeList(['B3', 'D3', ns.Overview.SUBS]).setFontWeight('bold').setBackground(TO_SORT).setHorizontalAlignment('center');

    sheet.getRange('B6:D6').setFontColor(MUTED).setHorizontalAlignment('right');
    sheet.getRange('A7:D13').setFontSize(12).setBorder(true, null, null, null, null, true, LINE, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange('B7:C13').setNumberFormat(EURO);
    sheet.getRange('D7:D13').setNumberFormat('0%').setFontColor(MUTED);
    sheet.getRange('A11:D11').setFontWeight('bold').setFontColor(TEAL);
    sheet.getRange('A12:D13').setFontColor(MUTED);

    sheet.getRange(rows.wealth.header, 1).setFontWeight('bold');
    sheet.getRange(rows.wealth.first, 2, rows.wealth.child - rows.wealth.first + 1, 1).setNumberFormat(EURO);
    sheet.getRange(rows.wealth.total, 1, 1, 2).setFontWeight('bold').setBorder(true, null, null, null, null, null, LINE, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(rows.wealth.child, 1, 1, 2).setFontColor(MUTED);

    const table = sheet.getRange(rows.header, 1, bottom - rows.header + 1, ns.Overview.WIDTH);
    table.setBorder(null, null, null, null, null, true, HEAD, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(rows.header, 1, 1, ns.Overview.WIDTH).setFontWeight('bold').setBackground(HEAD);
    sheet.getRange(rows.header, 2, 1, ns.Overview.WIDTH - 1).setHorizontalAlignment('right');
    sheet.getRange(rows.complete + 1, 2, bottom - rows.complete, ns.Overview.WIDTH - 1).setNumberFormat(EURO);
    Object.keys(rows.groups).forEach(function (g) { sheet.getRange(rows.groups[g], 1, 1, ns.Overview.WIDTH).setFontWeight('bold'); });
    sheet.getRange(rows.left, 1, 1, ns.Overview.WIDTH).setFontWeight('bold').setFontColor(TEAL);
    if (rows.subs.length) sheet.getRangeList(rows.subs.map(function (r) { return 'A' + r + ':O' + r; })).setFontColor(MUTED);
    tableRows(spreadsheet);
    sheet.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=B$' + rows.complete + '=0').setFontColor('#bdc1c6')
      .setRanges([sheet.getRange(rows.header, 2, bottom - rows.header + 1, 12)]).build()]);

    const G = ns.Categories.TYPES;
    const line = function (row) { return sheet.getRange(row, 1, 1, 13); };
    sheet.insertChart(sheet.newChart().asComboChart()
      .addRange(line(rows.header)).addRange(line(rows.groups[G.ESSENTIALS])).addRange(line(rows.groups[G.WANTS]))
      .addRange(line(rows.groups[ns.Overview.NOT_SORTED])).addRange(line(rows.groups[G.INCOME]))
      .setTransposeRowsAndColumns(true).setNumHeaders(1).setOption('isStacked', true)
      .setOption('title', 'Income and spending').setOption('legend', { position: 'bottom' })
      .setOption('series', {
        0: { type: 'bars', color: TEAL }, 1: { type: 'bars', color: AMBER }, 2: { type: 'bars', color: GREY }, 3: { type: 'line', color: INK }
      })
      .setOption('width', 780).setOption('height', 370).setPosition(5, 6, 0, 0).build());
  }

  /**
   * Shows the rows of `Overview` that say something: not a category or sub-category without any amount in the chosen
   * year, unless it never had a transaction (so a new one shows at once), and no sub-categories when the owner chose Hide.
   * @param {Object} spreadsheet - Spreadsheet.
   */
  function tableRows(spreadsheet) {
    const O = ns.Overview;
    const sheet = spreadsheet.getSheetByName(ns.Config.TABS.OVERVIEW);
    const first = O.TABLE_TOP + 3;
    const count = sheet.getLastRow() - first + 1;
    if (count < 1) return;
    SpreadsheetApp.flush();
    const withoutSubs = sheet.getRange(O.SUBS).getValue() === O.HIDE;
    const hidden = sheet.getRange(first, 1, count, O.EVER).getValues().map(function (r) {
      const isSub = String(r[0]).indexOf(O.SUB_INDENT) === 0;
      const empty = r.slice(1, 13).every(function (v) { return !v; });
      return (isSub && withoutSubs) || (Number(r[O.EVER - 1]) > 0 && empty);
    });
    sheet.showRows(first, count);
    sheet.hideRows(O.TABLE_TOP + 1, 2);
    let from = -1;
    hidden.concat([false]).forEach(function (is, i) {
      if (is && from === -1) from = i;
      if (is || from === -1) return;
      sheet.hideRows(first + from, i - from);
      from = -1;
    });
  }

  /**
   * Formats `Investments`.
   * @param {Object} spreadsheet - Spreadsheet.
   */
  function investments(spreadsheet) {
    const sheet = spreadsheet.getSheetByName(ns.Config.TABS.INVESTMENTS);
    if (!sheet) return;
    const AT = ns.Investments.AT;
    const width = ns.Investments.HISTORY_HEAD.length;
    const height = sheet.getMaxRows();
    sheet.setHiddenGridlines(true);
    sheet.getRange(1, 1, height, AT.HISTORY_COLUMN + width - 1).setFontFamily('Arial').setFontSize(10).setFontColor(INK);
    sheet.getRange('A1').setFontSize(18).setFontWeight('bold');
    sheet.getRange('A2').setFontColor(MUTED);
    [280, 100, 100, 100, 75, 75, 30, 100, 100, 100, 100].forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
    sheet.getRangeList(['A' + AT.ACCOUNTS + ':C' + AT.ACCOUNTS, 'A' + AT.HOLDINGS + ':F' + AT.HOLDINGS]).setFontWeight('bold').setBackground(HEAD);
    sheet.getRange(AT.HISTORY, AT.HISTORY_COLUMN, 1, width).setFontWeight('bold').setBackground(HEAD);
    sheet.getRangeList(['A' + AT.ACCOUNTS_TOTAL + ':C' + AT.ACCOUNTS_TOTAL, 'A' + (AT.HOLDINGS + 1) + ':F' + (AT.HOLDINGS + 1)]).setFontWeight('bold');
    sheet.getRange(AT.ACCOUNTS + 1, 2, AT.ACCOUNTS_TOTAL - AT.ACCOUNTS, 1).setNumberFormat(EURO);
    sheet.getRange(AT.ACCOUNTS + 1, 3, AT.ACCOUNTS_TOTAL - AT.ACCOUNTS, 1).setNumberFormat('d mmm yyyy');
    sheet.getRange(AT.HOLDINGS + 1, 2, height - AT.HOLDINGS, 3).setNumberFormat(EURO);
    sheet.getRange(AT.HOLDINGS + 1, 5, height - AT.HOLDINGS, 2).setNumberFormat('0%');
    sheet.getRange(AT.HISTORY + 1, AT.HISTORY_COLUMN, height - AT.HISTORY, 1).setNumberFormat('d mmm yyyy');
    sheet.getRange(AT.HISTORY + 1, AT.HISTORY_COLUMN + 1, height - AT.HISTORY, width - 1).setNumberFormat(EURO);
    sheet.getCharts().forEach(function (c) { sheet.removeChart(c); });
    sheet.insertChart(sheet.newChart().asLineChart()
      .addRange(sheet.getRange(AT.HISTORY, AT.HISTORY_COLUMN, height - AT.HISTORY + 1, 1))
      .addRange(sheet.getRange(AT.HISTORY, AT.HISTORY_COLUMN + 2, height - AT.HISTORY + 1, 1))
      .setNumHeaders(1).setOption('title', 'Trading 212, value of what is held').setOption('legend', { position: 'none' })
      .setOption('colors', [TEAL]).setOption('width', 350).setOption('height', 250).setPosition(AT.ACCOUNTS, 4, 5, 0).build());
  }

  ns.Look = {
    transactions: transactions, dropdowns: dropdowns, smallTabs: smallTabs, overview: overview, tableRows: tableRows,
    investments: investments
  };
})(globalThis.BankSync);
