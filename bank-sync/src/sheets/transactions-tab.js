/**
 * @fileoverview The `Transactions` tab: one line per transaction. The first columns are for the owner, who only ever
 * changes Category and "Only this one"; the columns after them are what the sync needs, and are hidden.
 */
(function (ns) {
  /** What the owner decides on a line. A sync never replaces these with older values. */
  const CHOICE_KEYS = Object.freeze(['choice', 'onlyThis', 'setBy', 'chosenAt']);

  /** @type {Array<import('./table.js').Column>} */
  const COLUMNS = Object.freeze([
    { key: 'bookingDate', header: 'Date', type: 'text' },
    { key: 'account', header: 'Account', type: 'text' },
    { key: 'owner', header: 'Owner', type: 'text' },
    { key: 'merchant', header: 'Merchant', type: 'text', shown: true },
    { key: 'details', header: 'Details', type: 'text', shown: true },
    { key: 'amountEur', header: 'Amount €', type: 'number' },
    { key: 'choice', header: 'Category', type: 'text' },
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
    { key: 'reference', header: 'reference', type: 'text' }
  ]);
  const STORED = COLUMNS.filter(function (c) { return !c.shown && CHOICE_KEYS.indexOf(c.key) === -1; });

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
   * @returns {{exists: function(): boolean, load: function({blanks: boolean}=): Array<Object>, save: function(Array<Object>): number,
   *   exclusive: function(function(): *): *, saveChoices: function(Array<Object>, Array<number>): void,
   *   saveCounts: function(): void, renameChoice: function(string, string): void, position: function(string): number}} Store.
   *   `saveChoices` writes by position, so load the rows and call it inside one `exclusive`.
   */
  function create(spreadsheet, formatDate, countsFor, exclusive) {
    const tab = ns.Config.TABS.TRANSACTIONS;
    const table = ns.Table.create(spreadsheet, tab, COLUMNS, formatDate);
    let written = '';

    /**
     * Keeps a choice the owner made on the sheet after these rows were read (a sync can run for minutes).
     * @param {Array<Object>} rows - Rows about to be written.
     * @returns {Array<Object>} Rows with the newer choices.
     */
    function withNewerChoices(rows) {
      const onSheet = {};
      table.load().forEach(function (t) { if (t.chosenAt) onSheet[ns.TxnMerge.rowKey(t)] = t; });
      return rows.map(function (t) {
        const live = onSheet[ns.TxnMerge.rowKey(t)];
        if (!live || live.chosenAt <= (t.chosenAt || '')) return t;
        const next = Object.assign({}, t);
        CHOICE_KEYS.forEach(function (k) { next[k] = live[k]; });
        return next;
      });
    }

    /**
     * Writes one column again, leaving the rest of the tab alone.
     * @param {string} key - Column.
     * @param {function(Object): *} valueOf - Its cell for a row.
     */
    function saveColumn(key, valueOf) {
      exclusive(function () {
        const rows = table.load({ blanks: true });
        if (!rows.length) return;
        spreadsheet.getSheetByName(tab).getRange(2, table.position(key), rows.length, 1)
          .setValues(rows.map(function (t) { return [t.transactionId ? valueOf(t) : '']; }));
      });
    }

    return {
      exists: table.exists,
      exclusive: exclusive,
      load: table.load,
      position: table.position,
      save: function (rows) {
        const counts = countsFor();
        exclusive(function () {
          const full = withNewerChoices(rows).map(function (t) {
            return Object.assign({}, t, shownText(t), { month: monthOf(t), counts: counts(t) });
          });
          const print = JSON.stringify(full);
          if (print !== written) table.save(full);
          written = print;
        });
        return rows.length;
      },
      saveCounts: function () { saveColumn('counts', countsFor()); },
      renameChoice: function (from, to) { saveColumn('choice', function (t) { return t.choice === from ? to : t.choice; }); },
      saveChoices: function (rows, changed) {
        const sheet = spreadsheet.getSheetByName(tab);
        const sorted = changed.slice().sort(function (a, b) { return a - b; });
        if (!sorted.length) return;
        const first = sorted[0];
        const slice = rows.slice(first, sorted[sorted.length - 1] + 1);
        CHOICE_KEYS.forEach(function (key) {
          sheet.getRange(first + 2, table.position(key), slice.length, 1)
            .setValues(slice.map(function (t) { return [key === 'onlyThis' ? t[key] === true : t[key] || '']; }));
        });
      }
    };
  }

  ns.TransactionsTab = { COLUMNS: COLUMNS, CHOICE_KEYS: CHOICE_KEYS, stored: stored, shownText: shownText, create: create };
})(globalThis.BankSync);
