/**
 * @fileoverview The `Overview` tab as a grid of formulas over `Transactions`, `Accounts` and `Categories`. Pure: it only
 * says what goes in which cell; `Look` writes and formats it. Every number is a formula, so an edited category shows
 * at once. Rules: saved = income minus spending, with one-offs (a house) shown apart; transfers never count; an unsorted payment counts as spending and an
 * unsorted receipt not at all; a month counts in totals and averages once every account's transactions reach its end.
 */
(function (ns) {
  const G = ns.Categories.GROUPS;
  const MONTHS = Object.freeze(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']);
  const ALL = 'All';
  const WIDTH = 15;
  /** Cells the owner changes. */
  const YEAR = '$B$3';
  const MONTH = '$D$3';
  const SPENDING = Object.freeze([G.ESSENTIALS, G.WANTS, G.NOT_SORTED]);
  /** Groups of the month table; the ones up to "Saved" add up to it. */
  const BEFORE_SAVED = Object.freeze([G.INCOME].concat(SPENDING));
  /** Kinds in "Money today", with their label. */
  const WEALTH = Object.freeze([['Cash', 'Cash'], ['Investments', 'Investments'], ['Pension', 'Pension'], ['Property', 'Property'], ['Loan', 'Loans']]);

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
   * @param {Array<{group: string, category: string}>} categories - From `Categories`.
   * @param {{firstYear: number, thisYear: number, year: (number|undefined), month: (string|undefined),
   *   transactionsAt: (function(string): number|undefined), accountsAt: (function(string): number|undefined)}} options -
   *   Years to choose from, the choice to keep, and where the columns sit.
   * @returns {{cells: Array<Array<string|number>>, years: Array<number>, months: Array<string>, rows: Object}} The grid
   *   (every row `WIDTH` wide) and where its parts are (row numbers from 1), for formatting.
   */
  function build(categories, options) {
    const T = ranges(ns.TransactionsTab.COLUMNS, ns.Config.TABS.TRANSACTIONS, options.transactionsAt);
    const A = ranges(ns.SmallTabs.ACCOUNT_COLUMNS, ns.Config.TABS.ACCOUNTS, options.accountsAt);
    const cells = [];
    const put = function (row, column, value) {
      while (cells.length < row) cells.push(new Array(WIDTH).fill(''));
      cells[row - 1][column - 1] = value;
    };
    const inGroup = function (group) { return categories.filter(function (c) { return c.group === group; }); };
    const quoted = function (text) { return '"' + text.replace(/"/g, '""') + '"'; };
    const rows = { summary: {}, wealth: {}, groups: {}, categories: [], notSorted: [] };

    // The month table, below the summary; its place is needed by the formulas above it.
    const tableTop = 24;
    rows.header = tableTop;
    rows.keys = tableTop + 1;
    rows.complete = tableTop + 2;
    let at = tableTop + 3;
    const keyOf = function (m) { return letter(m + 2) + '$' + rows.keys; };
    const total = function (row) {
      put(row, 14, '=SUMPRODUCT($B' + row + ':$M' + row + ',$B$' + rows.complete + ':$M$' + rows.complete + ')');
      put(row, 15, '=IF($N$' + rows.complete + '=0,0,$N' + row + '/$N$' + rows.complete + ')');
    };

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

    const addGroup = function (group) {
      const groupRow = at++;
      const sign = group === G.INCOME ? '' : '-';
      const lines = inGroup(group).map(function (c) {
        const row = at++;
        put(row, 1, c.category);
        MONTHS.forEach(function (name, m) {
          put(row, m + 2, '=' + sign + 'SUMIFS(' + T('amountEur') + ',' + T('month') + ',' + keyOf(m) + ',' + T('choice') + ',$A' + row + ',' + T('counts') + ',TRUE)');
        });
        total(row);
        rows.categories.push(row);
        return row;
      });
      if (group === G.NOT_SORTED) {
        const row = at++;
        put(row, 1, 'No category yet');
        MONTHS.forEach(function (name, m) {
          put(row, m + 2, '=-SUMPRODUCT((' + T('choice') + '="")*(' + T('month') + '=' + keyOf(m) + ')*(' + T('counts') + '=TRUE)*(' + T('amountEur') + '<0)*' + T('amountEur') + ')');
        });
        total(row);
        rows.categories.push(row);
        lines.push(row);
      }
      put(groupRow, 1, group);
      MONTHS.forEach(function (name, m) {
        const column = letter(m + 2);
        put(groupRow, m + 2, lines.length ? '=SUM(' + column + lines[0] + ':' + column + lines[lines.length - 1] + ')' : 0);
      });
      total(groupRow);
      rows.groups[group] = groupRow;
    };
    BEFORE_SAVED.forEach(addGroup);
    rows.saved = at++;
    put(rows.saved, 1, 'Saved');
    MONTHS.forEach(function (name, m) {
      const column = letter(m + 2);
      put(rows.saved, m + 2, '=' + column + rows.groups[G.INCOME] + SPENDING.map(function (g) { return '-' + column + rows.groups[g]; }).join(''));
    });
    total(rows.saved);
    addGroup(G.ONE_OFFS);
    rows.last = at - 1;

    // Title, choice of period and summary.
    put(1, 1, 'Overview');
    put(2, 1, '="Complete up to "&TEXT(' + upTo + ',"d mmm yyyy")&". Lines to sort: "&SUMPRODUCT((' + T('choice') + '="")*(' + T('month') + '>0)*(' +
      T('counts') + '=TRUE))');
    put(3, 1, 'Year');
    put(3, 2, options.year || options.thisYear);
    put(3, 3, 'Month');
    put(3, 4, options.month || ALL);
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
    BEFORE_SAVED.forEach(function (group, i) { summaryRow(7 + i, group, rows.groups[group]); });
    summaryRow(11, 'Saved', rows.saved);
    summaryRow(12, G.ONE_OFFS, rows.groups[G.ONE_OFFS]);

    // Money today, from Accounts.
    put(14, 1, 'Money today');
    WEALTH.forEach(function (w, i) {
      put(15 + i, 1, w[1]);
      put(15 + i, 2, '=SUMIFS(' + A('balance') + ',' + A('kind') + ',' + quoted(w[0]) + ',' + A('include') + ',TRUE)');
    });
    put(20, 1, 'Net worth');
    put(20, 2, '=SUM(B15:B19)');
    put(21, 1, 'Child savings, not in the total');
    put(21, 2, '=SUMIFS(' + A('balance') + ',' + A('kind') + ',"Child savings",' + A('include') + ',TRUE)');
    rows.wealth = { header: 14, first: 15, total: 20, child: 21 };

    const years = [];
    for (let y = options.thisYear; y >= options.firstYear; y--) years.push(y);
    return { cells: cells, years: years, months: [ALL].concat(MONTHS), rows: rows };
  }

  ns.Overview = { build: build, WIDTH: WIDTH };
})(globalThis.BankSync);
