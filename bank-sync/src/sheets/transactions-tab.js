/**
 * @fileoverview The `Transactions` tab: one line per transaction. The first columns are for the owner, who only ever
 * changes Type, Category, Sub-category and "Only this one"; the columns after them are what the sync needs, and are
 * hidden. In code the three are one label, `choice` (see `Categories`).
 */
(function (ns) {
  /** What the owner decides on a line. A sync never replaces these with older values. */
  const CHOICE_KEYS = Object.freeze(['choice', 'onlyThis', 'setBy', 'chosenAt', 'was']);
  /** The same, as columns. */
  const CHOICE_CELLS = Object.freeze(['type', 'cat', 'sub', 'onlyThis', 'setBy', 'chosenAt', 'was']);
  const LABEL_CELLS = Object.freeze(['type', 'cat', 'sub']);

  /** @type {Array<import('./table.js').Column>} */
  const COLUMNS = Object.freeze([
    { key: 'bookingDate', header: 'Date', type: 'text' },
    { key: 'account', header: 'Account', type: 'text' },
    { key: 'owner', header: 'Owner', type: 'text' },
    { key: 'merchant', header: 'Merchant', type: 'text', shown: true },
    { key: 'details', header: 'Details', type: 'text', shown: true },
    { key: 'amountEur', header: 'Amount €', type: 'number' },
    { key: 'type', header: 'Type', type: 'text' },
    { key: 'cat', header: 'Category', type: 'text' },
    { key: 'sub', header: 'Sub-category', type: 'text' },
    { key: 'onlyThis', header: 'Only this one', type: 'flag' },
    { key: 'setBy', header: 'setBy', type: 'text' },
    { key: 'chosenAt', header: 'chosenAt', type: 'text' },
    { key: 'month', header: 'month', type: 'number', shown: true },
    { key: 'counts', header: 'counts', type: 'flag', shown: true },
    { key: 'provider', header: 'provider', type: 'text' },
    { key: 'connection', header: 'connection', type: 'text' },
    { key: 'accountId', header: 'accountId', type: 'text' },
    { key: 'transactionId', header: 'transactionId', type: 'text' },
    { key: 'status', header: 'status', type: 'text' },
    { key: 'valueDate', header: 'valueDate', type: 'text' },
    { key: 'amount', header: 'amount', type: 'number' },
    { key: 'currency', header: 'currency', type: 'text' },
    { key: 'fxRate', header: 'fxRate', type: 'number' },
    { key: 'fxRateDate', header: 'fxRateDate', type: 'text' },
    { key: 'counterparty', header: 'counterparty', type: 'text' },
    { key: 'description', header: 'description', type: 'text' },
    { key: 'category', header: 'bankType', type: 'text' },
    { key: 'classification', header: 'classification', type: 'text' },
    { key: 'counterpartyAccount', header: 'counterpartyAccount', type: 'text' },
    { key: 'reference', header: 'reference', type: 'text' },
    // The label a line had before the owner picked a new Type, until its Category is picked too.
    { key: 'was', header: 'was', type: 'text' }
  ]);
  const STORED = COLUMNS.filter(function (c) { return !c.shown && CHOICE_CELLS.indexOf(c.key) === -1; });

  /**
   * @param {Object} cells - Row as on the tab.
   * @returns {Object} Transaction, with its label as one `choice`.
   */
  function fromCells(cells) {
    const t = Object.assign({}, cells, { choice: ns.Categories.path(cells.type, cells.cat, cells.sub) });
    LABEL_CELLS.forEach(function (k) { delete t[k]; });
    return t;
  }

  /**
   * @param {Object} t - Transaction.
   * @returns {Object} Row as on the tab.
   */
  function toCells(t) {
    const label = ns.Categories.parts(t.choice);
    return Object.assign({}, t, { type: label.type, cat: label.category, sub: label.sub });
  }

  /**
   * @param {Object} t - Transaction from a provider, with its account's labels.
   * @returns {Object} Only what the tab keeps, so a row read again compares equal to the stored one.
   */
  function stored(t) {
    const out = {};
    STORED.forEach(function (c) {
      const empty = c.type === 'number' ? null : '';
      out[c.key] = t[c.key] === undefined || t[c.key] === null ? empty : t[c.key];
    });
    if (t.accountName || t.bank) out.account = ns.Accounts.nameOf(t.bank, t.accountName);
    return out;
  }

  /**
   * @param {string} text - Merchant text as the bank sends it.
   * @returns {string} Without the card number, date and time some banks add at the end.
   */
  function tidy(text) {
    return String(text || '').replace(/\s*\b\d{4}[\dX*]{8,}\d{2,4}\b/g, '').replace(/\s*\d{2}\/\d{2}\/\d{4}(\s+\d{2}:\d{2})?/g, '')
      .replace(/\s+/g, ' ').trim();
  }

  /**
   * @param {Object} t - Transaction.
   * @returns {{merchant: string, details: string}} What the owner reads: who was paid, and the rest of the text.
   */
  function shownText(t) {
    const description = tidy(t.description);
    if (t.category === 'MONTHLY_VISA_PAYMENT') return { merchant: 'VISA bill', details: t.description };
    if (t.category === 'SPENDING_CASHBACK') return { merchant: 'Cashback', details: '' };
    if (t.provider === ns.Config.TRADING212.PROVIDER_ID && !t.classification && !t.counterparty) {
      return { merchant: t.amount < 0 ? 'Card payment' : 'Money in', details: 'The merchant comes with the monthly Trading 212 report' };
    }
    const merchant = tidy(t.counterparty) || description;
    return { merchant: merchant, details: description === merchant || /^(WITHDRAW|DEPOSIT)$/.test(description) ? '' : description };
  }

  /**
   * @param {Object} t - Transaction.
   * @returns {?number} Its month as a number, e.g. 202608, which no spreadsheet mistakes for a date.
   */
  function monthOf(t) {
    const date = String(t.bookingDate || t.valueDate || '');
    return date ? Number(date.slice(0, 4) + date.slice(5, 7)) : null;
  }

  /**
   * @param {Object} spreadsheet - Spreadsheet-like.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @param {function(): (function(Object): boolean)} countsFor - Gives the test for a transaction that counts on Overview.
   * @param {function(function(): *): *} exclusive - Runs an action while nothing else writes this tab.
   * @returns {{exists: function(): boolean, complete: function(): boolean, load: function({blanks: boolean}=): Array<Object>, save: function(Array<Object>): number,
   *   labelAt: function(number): {type: string, cat: string, sub: string}, exclusive: function(function(): *): *, saveChoices: function(Array<Object>, Array<number>): void,
   *   saveCounts: function(): void, renameChoice: function(string, string): number, position: function(string): number}} Store.
   *   `labelAt` gives a row's three label cells as last loaded, also when they do not make a label yet (no Type).
   *   `saveChoices` writes by position, so load the rows and call it inside one `exclusive`.
   */
  function create(spreadsheet, formatDate, countsFor, exclusive) {
    const tab = ns.Config.TABS.TRANSACTIONS;
    const table = ns.Table.create(spreadsheet, tab, COLUMNS, formatDate);
    let written = '';
    let cells = [];
    const load = function (options) { cells = table.load(options); return cells.map(fromCells); };

    /**
     * Keeps a choice the owner made on the sheet after these rows were read (a sync can run for minutes).
     * @param {Array<Object>} rows - Rows about to be written.
     * @returns {Array<Object>} Rows with the newer choices.
     */
    function withNewerChoices(rows) {
      const onSheet = {};
      load().forEach(function (t) { if (t.chosenAt) onSheet[ns.TxnMerge.rowKey(t)] = t; });
      return rows.map(function (t) {
        const live = onSheet[ns.TxnMerge.rowKey(t)];
        if (!live || live.chosenAt <= (t.chosenAt || '')) return t;
        const next = Object.assign({}, t);
        CHOICE_KEYS.forEach(function (k) { next[k] = live[k]; });
        return next;
      });
    }

    /**
     * Writes some columns of neighbouring rows, leaving the rest of the tab alone.
     * @param {number} first - Position of the first row.
     * @param {Array<Object>} rows - Rows as on the tab; one without a transaction gets empty cells.
     * @param {Array<string>} keys - Columns.
     */
    function writeColumns(first, rows, keys) {
      const sheet = spreadsheet.getSheetByName(tab);
      keys.forEach(function (key) {
        const flag = COLUMNS.filter(function (c) { return c.key === key; })[0].type === 'flag';
        sheet.getRange(first + 2, table.position(key), rows.length, 1)
          .setValues(rows.map(function (t) { return [!t.transactionId ? '' : flag ? t[key] === true : t[key] || '']; }));
      });
    }

    return {
      exists: table.exists,
      complete: table.complete,
      exclusive: exclusive,
      load: load,
      labelAt: function (position) { const c = cells[position]; return { type: c.type, cat: c.cat, sub: c.sub }; },
      position: table.position,
      save: function (rows) {
        const counts = countsFor();
        exclusive(function () {
          const full = withNewerChoices(rows).map(function (t) {
            return Object.assign(toCells(t), shownText(t), { month: monthOf(t), counts: counts(t) });
          });
          const print = JSON.stringify(full);
          if (print !== written) table.save(full);
          written = print;
        });
        return rows.length;
      },
      saveCounts: function () {
        const counts = countsFor();
        exclusive(function () {
          const rows = load({ blanks: true });
          if (rows.length) writeColumns(0, rows.map(function (t) { return Object.assign({}, t, { counts: counts(t) }); }), ['counts']);
        });
      },
      renameChoice: function (from, to) {
        return exclusive(function () {
          const rows = load({ blanks: true });
          const renamed = rows.filter(function (t) { return t.choice === from; }).length;
          if (renamed) writeColumns(0, rows.map(function (t) { return toCells(t.choice === from ? Object.assign({}, t, { choice: to }) : t); }), LABEL_CELLS.slice());
          return renamed;
        });
      },
      saveChoices: function (rows, changed) {
        const sorted = changed.slice().sort(function (a, b) { return a - b; });
        if (!sorted.length) return;
        const first = sorted[0];
        writeColumns(first, rows.slice(first, sorted[sorted.length - 1] + 1).map(toCells), CHOICE_CELLS.slice());
      }
    };
  }

  ns.TransactionsTab = { COLUMNS: COLUMNS, stored: stored, shownText: shownText, create: create };
})(globalThis.BankSync);
