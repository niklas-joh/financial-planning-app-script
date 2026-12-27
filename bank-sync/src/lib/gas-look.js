/**
 * @fileoverview How the four tabs look: widths, colours, dropdowns, hidden columns and the chart. Only presentation; the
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
   * Formats `Transactions`. Columns keep their place, so this may run again.
   * @param {Object} spreadsheet - Spreadsheet.
   */
  function transactions(spreadsheet) {
    const tabs = ns.Config.TABS;
    const sheet = spreadsheet.getSheetByName(tabs.TRANSACTIONS);
    list(sheet, [90, 170, 90, 220, 260, 95, 150, 100]);
    sheet.getRange(2, 6, sheet.getMaxRows() - 1, 1).setNumberFormat(EURO_CENTS);
    const count = lines(sheet, 0);
    sheet.getRange(2, 7, count, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInRange(spreadsheet.getSheetByName(tabs.CATEGORIES).getRange('B2:B'), true).setAllowInvalid(false).build());
    sheet.getRange(2, 8, count, 1).setDataValidation(tick());
    sheet.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($A2<>"",$G2="")').setBackground(TO_SORT).setRanges([sheet.getRange(2, 1, sheet.getMaxRows() - 1, 8)]).build()]);
    if (!sheet.getFilter()) sheet.getRange(1, 1, sheet.getMaxRows(), 8).createFilter();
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
    accounts.getRange(2, 4, count, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ns.Accounts.KINDS.slice(), true).setAllowInvalid(false).build());
    list(spreadsheet.getSheetByName(ns.Config.TABS.CATEGORIES), [130, 200]);
  }

  /**
   * Writes and formats `Overview`; the year and month the owner chose stay.
   * @param {Object} spreadsheet - Spreadsheet.
   * @param {Array<{group: string, category: string}>} categories - Category list.
   * @param {{firstYear: number, thisYear: number, transactionsAt: function(string): number, accountsAt: function(string): number}} options -
   *   Years to choose from and where the columns sit.
   */
  function overview(spreadsheet, categories, options) {
    const tab = ns.Config.TABS.OVERVIEW;
    const existing = spreadsheet.getSheetByName(tab);
    const sheet = existing || spreadsheet.insertSheet(tab, 0);
    const kept = existing ? { year: Number(existing.getRange('B3').getValue()) || undefined, month: String(existing.getRange('D3').getValue() || '') || undefined } : {};
    const grid = ns.Overview.build(categories, Object.assign({}, options, kept));
    const rows = grid.rows;
    const bottom = rows.last;
    // The rows move when a category is added, so formats and the chart are laid again on a clean tab.
    sheet.getCharts().forEach(function (c) { sheet.removeChart(c); });
    sheet.showRows(1, sheet.getMaxRows());
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).clear().clearDataValidations();
    sheet.setHiddenGridlines(true);
    sheet.getRange(1, 1, bottom, ns.Overview.WIDTH).setValues(grid.cells).setFontFamily('Arial').setFontSize(10).setFontColor(INK);

    sheet.setColumnWidth(1, 190);
    sheet.setColumnWidths(2, ns.Overview.WIDTH - 1, 78);
    sheet.getRange('A1').setFontSize(18).setFontWeight('bold');
    sheet.getRange('A2').setFontColor(MUTED);
    sheet.getRange('A4').setFontColor(MUTED);
    sheet.getRange('B3').setNumberFormat('0').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(grid.years.map(String), true).build());
    sheet.getRange('D3').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(grid.months, true).build());
    sheet.getRangeList(['B3', 'D3']).setFontWeight('bold').setBackground(TO_SORT).setHorizontalAlignment('center');

    sheet.getRange('B6:D6').setFontColor(MUTED).setHorizontalAlignment('right');
    sheet.getRange('A7:D12').setFontSize(12).setBorder(true, null, null, null, null, true, LINE, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange('B7:C12').setNumberFormat(EURO);
    sheet.getRange('D7:D12').setNumberFormat('0%').setFontColor(MUTED);
    sheet.getRange('A11:D11').setFontWeight('bold').setFontColor(TEAL);
    sheet.getRange('A12:D12').setFontColor(MUTED);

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
    sheet.getRange(rows.saved, 1, 1, ns.Overview.WIDTH).setFontWeight('bold').setFontColor(TEAL);
    sheet.getRangeList(rows.categories.map(function (r) { return 'A' + r + ':O' + r; })).setFontColor(MUTED);
    sheet.hideRows(rows.keys, 2);
    sheet.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=B$' + rows.complete + '=0').setFontColor('#bdc1c6')
      .setRanges([sheet.getRange(rows.header, 2, bottom - rows.header + 1, 12)]).build()]);

    const G = ns.Categories.GROUPS;
    const line = function (row) { return sheet.getRange(row, 1, 1, 13); };
    sheet.insertChart(sheet.newChart().asComboChart()
      .addRange(line(rows.header)).addRange(line(rows.groups[G.ESSENTIALS])).addRange(line(rows.groups[G.WANTS]))
      .addRange(line(rows.groups[G.NOT_SORTED])).addRange(line(rows.groups[G.INCOME]))
      .setTransposeRowsAndColumns(true).setNumHeaders(1).setOption('isStacked', true)
      .setOption('title', 'Income and spending').setOption('legend', { position: 'bottom' })
      .setOption('series', {
        0: { type: 'bars', color: TEAL }, 1: { type: 'bars', color: AMBER }, 2: { type: 'bars', color: GREY }, 3: { type: 'line', color: INK }
      })
      .setOption('width', 780).setOption('height', 370).setPosition(5, 6, 0, 0).build());
  }

  ns.Look = { transactions: transactions, smallTabs: smallTabs, overview: overview };
})(globalThis.BankSync);
