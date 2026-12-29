/**
 * @fileoverview The `Investments` tab, apart from the running totals: the value of every investment and pension account
 * (live, from `Accounts`), what is held at Trading 212, and its value day by day. A sync writes the holdings again and
 * adds one line per day to the history, which is only kept here.
 */
(function (ns) {
  /** Places on the tab, from 1. */
  const AT = Object.freeze({ ACCOUNTS: 4, ACCOUNTS_TOTAL: 15, HOLDINGS: 18, HISTORY: 4, HISTORY_COLUMN: 8 });
  const HOLDING_HEAD = Object.freeze(['Trading 212 holdings', 'Value', 'Paid', 'Gain', 'Gain %', 'Share']);
  const HISTORY_HEAD = Object.freeze(['Date', 'Cash', 'Investments', 'Total']);

  /**
   * @typedef {Object} Reading
   * @property {Array<{name: string, ticker: string, amount: number, amountEur: number, totalCost: ?number}>} holdings - Open positions.
   * @property {string} today - ISO date.
   * @property {number} total - Value of the accounts, cash included, in euros.
   * @property {number} investments - Value of what is held, in euros.
   */

  /**
   * @param {Array<Object>} holdings - From a `Reading`.
   * @returns {Array<Array<string|number>>} One line per holding, largest first: name, value, paid, gain, gain %, share.
   */
  function holdingLines(holdings) {
    const byName = {};
    holdings.forEach(function (h) {
      const name = h.name || h.ticker;
      const at = byName[name] || (byName[name] = { value: 0, paid: 0, known: true });
      at.value += h.amountEur;
      if (typeof h.totalCost === 'number') at.paid += h.amount ? h.totalCost * h.amountEur / h.amount : h.totalCost;
      else at.known = false;
    });
    const all = Object.keys(byName).reduce(function (sum, n) { return sum + byName[n].value; }, 0);
    return Object.keys(byName).sort(function (a, b) { return byName[b].value - byName[a].value; }).map(function (name) {
      const h = byName[name];
      const gain = h.value - h.paid;
      return [name, h.value, h.known ? h.paid : '', h.known ? gain : '', h.known && h.paid ? gain / h.paid : '', all ? h.value / all : ''];
    });
  }

  /**
   * @param {Array<Array<*>>} history - Lines so far: ISO date, cash, investments, total.
   * @param {Array<Array<*>>} fresh - Lines to add; a date already there is replaced.
   * @returns {Array<Array<*>>} Newest first.
   */
  function withDays(history, fresh) {
    const byDate = {};
    history.concat(fresh).forEach(function (line) { if (line[0]) byDate[line[0]] = line; });
    return Object.keys(byDate).sort().reverse().map(function (d) { return byDate[d]; });
  }

  /**
   * @param {function(string): string} A - Open range of an `Accounts` column by key.
   * @param {string} asOf - ISO date of the holdings.
   * @returns {Array<{row: number, cells: Array<string>}>} Title, the accounts block and the holdings header and total.
   */
  function frame(A, asOf) {
    const kinds = '((' + A('kind') + '="Investments")+(' + A('kind') + '="Pension"))*(' + A('include') + '=TRUE)';
    const first = AT.HOLDINGS + 2;
    const sum = function (c) { return '=SUM(' + c + first + ':' + c + ')'; };
    const total = AT.HOLDINGS + 1;
    return [
      { row: 1, cells: ['Investments'] },
      { row: 2, cells: ['Trading 212 as of ' + asOf + '. Other accounts: the balances you type on Accounts.'] },
      { row: AT.ACCOUNTS, cells: ['Accounts', 'Value', 'Updated'] },
      { row: AT.ACCOUNTS + 1, cells: ['=IFERROR(SORT(FILTER({' + A('name') + ',' + A('balance') + ',' + A('balanceDate') + '},' + kinds + '),2,FALSE),"")'] },
      { row: AT.ACCOUNTS_TOTAL, cells: ['Total', '=SUMPRODUCT(' + kinds + '*' + A('balance') + ')'] },
      { row: AT.HOLDINGS, cells: HOLDING_HEAD.slice() },
      { row: total, cells: ['Total', sum('B'), sum('C'), sum('D'), '=IF(C' + total + '=0,"",D' + total + '/C' + total + ')', sum('F')] }
    ];
  }

  /**
   * @param {Object} spreadsheet - Spreadsheet-like.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @param {function(string): number} accountsAt - Where an `Accounts` column sits.
   * @returns {{save: function(Reading, Array<Array<*>>=): void}} The tab. `save` also takes history lines to bring along.
   */
  function create(spreadsheet, formatDate, accountsAt) {
    const tab = ns.Config.TABS.INVESTMENTS;

    /** @returns {Array<Array<*>>} The history on the tab. */
    function history(sheet) {
      const last = sheet.getLastRow();
      if (last <= AT.HISTORY) return [];
      return sheet.getRange(AT.HISTORY + 1, AT.HISTORY_COLUMN, last - AT.HISTORY, HISTORY_HEAD.length).getValues()
        .filter(function (r) { return r[0]; })
        .map(function (r) { return [r[0] instanceof Date ? formatDate(r[0]) : String(r[0])].concat(r.slice(1)); });
    }

    return {
      save: function (reading, earlier) {
        const sheet = spreadsheet.getSheetByName(tab) || spreadsheet.insertSheet(tab);
        const lines = holdingLines(reading.holdings);
        const cents = function (n) { return Math.round(n * 100) / 100; };
        const today = [reading.today, cents(reading.total - reading.investments), cents(reading.investments), cents(reading.total)];
        const days = withDays((earlier || []).concat(history(sheet)), [today]);
        const need = Math.max(AT.HOLDINGS + 1 + lines.length, AT.HISTORY + days.length);
        if (sheet.getMaxRows() < need) sheet.insertRowsAfter(sheet.getMaxRows(), need - sheet.getMaxRows());
        const A = ns.Overview.ranges(ns.SmallTabs.ACCOUNT_COLUMNS, ns.Config.TABS.ACCOUNTS, accountsAt);
        frame(A, reading.today).forEach(function (f) { sheet.getRange(f.row, 1, 1, f.cells.length).setValues([f.cells]); });
        const start = AT.HOLDINGS + 2;
        const old = sheet.getLastRow() - start + 1;
        if (old > lines.length) sheet.getRange(start + lines.length, 1, old - lines.length, HOLDING_HEAD.length).clearContent();
        if (lines.length) sheet.getRange(start, 1, lines.length, HOLDING_HEAD.length).setValues(lines);
        sheet.getRange(AT.HISTORY, AT.HISTORY_COLUMN, 1, HISTORY_HEAD.length).setValues([HISTORY_HEAD.slice()]);
        sheet.getRange(AT.HISTORY + 1, AT.HISTORY_COLUMN, days.length, HISTORY_HEAD.length).setValues(days.map(function (d) {
          const p = d[0].split('-').map(Number);
          return [new Date(p[0], p[1] - 1, p[2])].concat(d.slice(1));
        }));
      }
    };
  }

  ns.Investments = { create: create, holdingLines: holdingLines, withDays: withDays, AT: AT, HISTORY_HEAD: HISTORY_HEAD };
})(globalThis.BankSync);
