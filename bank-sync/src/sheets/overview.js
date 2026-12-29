/**
 * @fileoverview The `Overview` tab as a grid of formulas over `Transactions`, `Accounts` and `Categories`. Pure: it only
 * says what goes in which cell; `Look` writes and formats it. The rows follow the category list, so a new category gets
 * its row. Rules: left over = income minus spending, with one-offs (a house) shown apart; transfers never count, and
 * money put into savings is shown but is not spending; an unsorted payment counts as spending and an unsorted receipt
 * not at all; a month counts in totals and averages once every account's transactions reach its end. Property and loans
 * are not in the total: that money cannot be used.
 */
(function (ns) {
  const G = ns.Categories.TYPES;
  const NOT_SORTED = 'Not sorted';
  const LEFT = 'Left over';
  const NO_CATEGORY = 'No category yet';
  const NO_SUB = 'No sub-category';
  const TABLE_TOP = 24;
  const INDENT = '   ';
  const SUB_INDENT = '         ';
  const MONTHS = Object.freeze(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']);
  const ALL = 'All';
  const WIDTH = 15;
  /** Hidden column after the table: how many transactions a row ever had, so `Look` can tell a new category from an unused one. */
  const EVER = 16;
  /** Cells the owner changes. */
  const YEAR = '$B$3';
  const MONTH = '$D$3';
  const SUBS = 'G3';
  const SHOW = 'Show';
  const HIDE = 'Hide';
  const SPENDING = Object.freeze([G.ESSENTIALS, G.WANTS, NOT_SORTED]);
  /** Groups of the month table; the ones up to "Left over" add up to it. */
  const BEFORE_LEFT = Object.freeze([G.INCOME].concat(SPENDING));
  /** Kinds in "Money today", with their label. */
  const WEALTH = Object.freeze([['Cash', 'Cash'], ['Investments', 'Investments'], ['Pension', 'Pension']]);

  /**
   * @param {number} n - Column, from 1.
   * @returns {string} Its letter (up to Z, or AA to AZ).
   */
  function letter(n) {
    return n > 26 ? 'A' + String.fromCharCode(38 + n) : String.fromCharCode(64 + n);
  }

  /**
   * @param {Array<import('./table.js').Column>} columns - A tab's columns.
   * @param {string} tab - Tab.
   * @param {function(string): number} [positionOf] - Where a column sits now; its default place otherwise.
   * @returns {function(string): string} Open range of a column by key, e.g. `Transactions!$F$2:$F`.
   */
  function ranges(columns, tab, positionOf) {
    return function (key) {
      const place = (positionOf && positionOf(key)) || columns.map(function (c) { return c.key; }).indexOf(key) + 1;
      return tab + '!$' + letter(place) + '$2:$' + letter(place);
    };
  }

  /**
   * @param {Array<{type: string, category: string, subs: Array<string>, loose: boolean}>} categories - From `Categories.tree`.
   * @param {{firstYear: number, thisYear: number, year: (number|undefined), month: (string|undefined), subs: (string|undefined),
   *   transactionsAt: (function(string): number|undefined), accountsAt: (function(string): number|undefined)}} options -
   *   Years to choose from, the choice to keep, and where the columns sit.
   * @returns {{cells: Array<Array<string|number>>, years: Array<number>, months: Array<string>, rows: Object}} The grid
   *   (every row `EVER` wide) and where its parts are (row numbers from 1), for formatting.
   */
  function build(categories, options) {
    const T = ranges(ns.TransactionsTab.COLUMNS, ns.Config.TABS.TRANSACTIONS, options.transactionsAt);
    const A = ranges(ns.SmallTabs.ACCOUNT_COLUMNS, ns.Config.TABS.ACCOUNTS, options.accountsAt);
    const cells = [];
    const put = function (row, column, value) {
      while (cells.length < row) cells.push(new Array(EVER).fill(''));
      cells[row - 1][column - 1] = value;
    };
    const inGroup = function (group) {
      const type = group === NOT_SORTED ? G.NOT_ITEMISED : group;
      return categories.filter(function (c) { return c.type === type; });
    };
    const quoted = function (text) { return '"' + text.replace(/"/g, '""') + '"'; };
    /** A name as an exact criterion: `*`, `?` and `~` in it are plain characters. */
    const named = function (text) { return quoted(text.replace(/[~*?]/g, '~$&')); };
    const rows = { summary: {}, wealth: {}, groups: {}, categories: [], subs: [] };

    // The month table, below the summary; its place is needed by the formulas above it.
    rows.header = TABLE_TOP;
    rows.keys = TABLE_TOP + 1;
    rows.complete = TABLE_TOP + 2;
    let at = TABLE_TOP + 3;
    const keyOf = function (m) { return letter(m + 2) + '$' + rows.keys; };
    const total = function (row) {
      put(row, 14, '=SUMPRODUCT($B' + row + ':$M' + row + ',$B$' + rows.complete + ':$M$' + rows.complete + ')');
      put(row, 15, '=IF($N$' + rows.complete + '=0,0,$N' + row + '/$N$' + rows.complete + ')');
    };

    put(rows.header - 1, 1, 'Categories without an amount in the chosen year are hidden.');
    put(rows.header, 1, 'By month');
    MONTHS.forEach(function (name, m) { put(rows.header, m + 2, name); });
    put(rows.header, 14, 'Total');
    put(rows.header, 15, 'Per month');
    put(rows.keys, 1, 'month');
    put(rows.complete, 1, 'complete');
    const upTo = 'MINIFS(' + A('upTo') + ',' + A('include') + ',TRUE,' + A('tracked') + ',TRUE)';
    MONTHS.forEach(function (name, m) {
      put(rows.keys, m + 2, '=' + YEAR + '*100+' + (m + 1));
      put(rows.complete, m + 2, '=IF(EOMONTH(DATE(' + YEAR + ',' + (m + 1) + ',1),0)<=' + upTo + ',1,0)');
    });
    put(rows.complete, 14, '=SUM($B' + rows.complete + ':$M' + rows.complete + ')');

    /** Puts one formula per month, made for that month's column. */
    const months = function (row, formula) {
      MONTHS.forEach(function (name, m) { put(row, m + 2, formula(letter(m + 2), keyOf(m))); });
      total(row);
    };
    const sum = function (type, key, category, sub) {
      return (type === G.INCOME ? '' : '-') + 'SUMIFS(' + T('amountEur') + ',' + T('type') + ',' + named(type) + ',' + T('month') + ',' + key + ',' +
        T('counts') + ',TRUE,' + T('cat') + ',' + (category ? named(category) : '"<>"') + (sub ? ',' + T('sub') + ',' + named(sub) : '') + ')';
    };

    const ever = function (type, category, sub) {
      return '=COUNTIFS(' + T('type') + ',' + named(type) + ',' + T('cat') + ',' + named(category) + (sub ? ',' + T('sub') + ',' + named(sub) : '') + ')';
    };

    const addGroup = function (group) {
      const type = group === NOT_SORTED ? G.NOT_ITEMISED : group;
      const groupRow = at++;
      let extra = 0;
      inGroup(group).forEach(function (c) {
        const row = at++;
        put(row, 1, INDENT + c.category);
        months(row, function (column, key) { return '=' + sum(type, key, c.category, ''); });
        put(row, EVER, ever(type, c.category, ''));
        rows.categories.push(row);
        if (!c.subs.length) return;
        const first = at;
        c.subs.forEach(function (name) {
          const subRow = at++;
          put(subRow, 1, SUB_INDENT + name);
          months(subRow, function (column, key) { return '=' + sum(type, key, c.category, name); });
          put(subRow, EVER, ever(type, c.category, name));
          rows.subs.push(subRow);
        });
        if (!c.loose) return;
        const rest = at++;
        put(rest, 1, SUB_INDENT + NO_SUB);
        months(rest, function (column) { return '=ROUND(' + column + row + '-SUM(' + column + first + ':' + column + (rest - 1) + '),2)'; });
        put(rest, EVER, 1);
        rows.subs.push(rest);
      });
      if (group === NOT_SORTED) {
        extra = at++;
        put(extra, 1, INDENT + NO_CATEGORY);
        months(extra, function (column, key) {
          return '=-SUMPRODUCT((' + T('cat') + '="")*(' + T('month') + '=' + key + ')*(' + T('counts') + '=TRUE)*(' + T('amountEur') + '<0)*' + T('amountEur') + ')';
        });
        rows.categories.push(extra);
      }
      put(groupRow, 1, group);
      months(groupRow, function (column, key) { return '=' + sum(type, key, '', '') + (extra ? '+' + column + extra : ''); });
      rows.groups[group] = groupRow;
    };
    BEFORE_LEFT.forEach(addGroup);
    rows.left = at++;
    put(rows.left, 1, LEFT);
    months(rows.left, function (column) {
      return '=' + column + rows.groups[G.INCOME] + SPENDING.map(function (g) { return '-' + column + rows.groups[g]; }).join('');
    });
    addGroup(G.SAVINGS);
    addGroup(G.ONE_OFFS);
    rows.last = at - 1;

    // Title, choice of period and summary.
    put(1, 1, 'Overview');
    put(2, 1, '="Complete up to "&TEXT(' + upTo + ',"d mmm yyyy")&". Lines to sort: "&SUMPRODUCT((' + T('cat') + '="")*(' + T('month') + '>0)*(' +
      T('counts') + '=TRUE))');
    put(3, 1, 'Year');
    put(3, 2, options.year || options.thisYear);
    put(3, 3, 'Month');
    put(3, 4, options.month || ALL);
    put(3, 5, 'Sub-categories');
    put(3, 7, options.subs === HIDE ? HIDE : SHOW);
    const complete = '$B$' + rows.complete + ':$M$' + rows.complete;
    put(4, 1, '=IF(' + MONTH + '<>"' + ALL + '",IF(INDEX(' + complete + ',MATCH(' + MONTH + ',$B$' + rows.header + ':$M$' + rows.header +
      ',0))=1,' + MONTH + '&" "&' + YEAR + ',' + MONTH + '&" "&' + YEAR + '&", not complete yet"),$N$' + rows.complete + '&" complete months of "&' + YEAR + ')');
    ['', 'Total', 'Per month', '% of income'].forEach(function (text, i) { put(6, i + 1, text); });
    const summaryRow = function (row, label, source) {
      put(row, 1, label);
      put(row, 2, '=IF(' + MONTH + '="' + ALL + '",$N$' + source + ',INDEX($B$' + source + ':$M$' + source + ',MATCH(' + MONTH + ',$B$' + rows.header + ':$M$' + rows.header + ',0)))');
      put(row, 3, '=IF(' + MONTH + '="' + ALL + '",$O$' + source + ',$B' + row + ')');
      put(row, 4, '=IF($B$7=0,0,$B' + row + '/$B$7)');
      rows.summary[label] = row;
    };
    BEFORE_LEFT.forEach(function (group, i) { summaryRow(7 + i, group, rows.groups[group]); });
    summaryRow(11, LEFT, rows.left);
    summaryRow(12, G.SAVINGS, rows.groups[G.SAVINGS]);
    put(12, 1, 'Put into savings');
    summaryRow(13, G.ONE_OFFS, rows.groups[G.ONE_OFFS]);

    // Money today, from Accounts.
    put(15, 1, 'Money today');
    WEALTH.forEach(function (w, i) {
      put(16 + i, 1, w[1]);
      put(16 + i, 2, '=SUMIFS(' + A('balance') + ',' + A('kind') + ',' + quoted(w[0]) + ',' + A('include') + ',TRUE)');
    });
    put(19, 1, 'Total');
    put(19, 2, '=SUM(B16:B18)');
    put(20, 1, 'Child savings, not in the total');
    put(20, 2, '=SUMIFS(' + A('balance') + ',' + A('kind') + ',"Child savings",' + A('include') + ',TRUE)');
    rows.wealth = { header: 15, first: 16, total: 19, child: 20 };

    const years = [];
    for (let y = options.thisYear; y >= options.firstYear; y--) years.push(y);
    return { cells: cells, years: years, months: [ALL].concat(MONTHS), rows: rows };
  }

  ns.Overview = { build: build, ranges: ranges, WIDTH: WIDTH, EVER: EVER, YEAR: 'B3', SUBS: SUBS, SHOW: SHOW, HIDE: HIDE, NOT_SORTED: NOT_SORTED,
    TABLE_TOP: TABLE_TOP, SUB_INDENT: SUB_INDENT };
})(globalThis.BankSync);
