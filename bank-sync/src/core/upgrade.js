/**
 * @fileoverview One-time move from the 27 old tabs to the four new ones. Pure: it takes the old tabs' rows and returns
 * the new ones, with a check that nothing was lost. The old tabs are only deleted by a separate step the owner confirms.
 * Remove this file (and its menu items) once the upgrade is done.
 */
(function (ns) {
  const C = ns.Categories;
  const HOUSE = 'House purchase';
  /** A payment this large under Mortgage was the purchase itself, not a monthly payment. */
  const HOUSE_FROM = 20000;
  /** An old source whose rows are mostly in the live data already is a copy of a live account. */
  const COPY_SHARE = 0.6;
  const HISTORY = 'history';

  /** Old category to new, per old type; '*' is any other category of the type. */
  const FROM_OLD = Object.freeze({
    Income: { 'Child Support': 'Benefits', '*': 'Other income' },
    Essentials: {
      Children: 'Children', Groceries: 'Groceries', Health: 'Health', Taxes: 'Taxes', Mortgage: 'Housing', Rent: 'Housing',
      '*': 'Home and bills'
    },
    'Wants/Pleasure': {
      Car: 'Car and transport', Transportation: 'Car and transport', Children: "Kids' activities", 'Eating out': 'Eating out',
      Gifts: 'Gifts', Shopping: 'Shopping', Subscription: 'Subscriptions', Subscriptions: 'Subscriptions', Vacation: 'Travel',
      '*': 'Other wants'
    },
    Extra: { Mortgage: HOUSE, '*': 'Large one-offs' },
    Savings: { '*': C.TRANSFER },
    'Internal Transfer': { '*': C.TRANSFER }
  });
  /** Old sub-categories that say more than their category. */
  const BY_SUB = Object.freeze({
    Salary: 'Salary', Bonus: 'Salary', CAE: 'Benefits', 'Creche subsidy': 'Benefits', 'Meal Vouchers': 'Benefits', 'AI models': 'Subscriptions'
  });

  /**
   * @param {{type: string, category: string, subCategory: string, amount: number}} old - Old label.
   * @returns {string} New category, or '' without a usable label.
   */
  function categoryFor(old) {
    const type = String(old.type || '').trim();
    const category = String(old.category || '').trim();
    const sub = String(old.subCategory || '').trim();
    const table = FROM_OLD[type];
    if (!table) return '';
    if (category === 'Mortgage' && (sub === 'Notary' || Math.abs(old.amount) >= HOUSE_FROM)) return HOUSE;
    if ((type === 'Income' || type === 'Wants/Pleasure') && BY_SUB[sub]) return BY_SUB[sub];
    return table[category] || table['*'];
  }

  /**
   * @param {*} value - Date cell, ISO text or day/month/year text.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @returns {string} ISO date, or ''.
   */
  function isoDate(value, formatDate) {
    if (value instanceof Date) return formatDate(value);
    const text = String(value || '').trim();
    if (/^\d{4}-\d{2}-\d{2}/.test(text)) return text.slice(0, 10);
    const m = text.match(/^(\d{1,2})[/.](\d{1,2})[/.](\d{4})/);
    return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : '';
  }

  /**
   * @param {*} value - Number cell, or text with thousands commas.
   * @returns {?number} The number, or null.
   */
  function number(value) {
    if (typeof value === 'number') return value;
    const text = String(value === undefined || value === null ? '' : value).replace(/[^\d.-]/g, '');
    return text === '' || isNaN(Number(text)) ? null : Number(text);
  }

  /**
   * @param {Array<Array<*>>} cells - A tab, header first.
   * @returns {Array<Object>} Its rows by (trimmed) header; the first of two equal headers counts.
   */
  function objects(cells) {
    const header = (cells[0] || []).map(function (h) { return String(h).trim(); });
    return cells.slice(1).map(function (row) {
      const out = {};
      header.forEach(function (h, i) { if (h && !(h in out)) out[h] = row[i]; });
      return out;
    });
  }

  /**
   * @param {Array<Object>} old - Rows of the old transaction tabs.
   * @param {Array<Object>} labels - Rows of the old `categorised` tab.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @returns {Array<Object>} Transactions with the category they had.
   */
  function liveRows(old, labels, formatDate) {
    const byId = {};
    labels.forEach(function (l) { if (l.type && !byId[l.transactionId]) byId[l.transactionId] = l; });
    return old.filter(function (o) { return o.transactionId; }).map(function (o) {
      const t = ns.TransactionsTab.stored(Object.assign({}, o, {
        amount: number(o.amount), amountEur: number(o.amountEur), fxRate: number(o.fxRate),
        bookingDate: isoDate(o.bookingDate, formatDate), valueDate: isoDate(o.valueDate, formatDate),
        fxRateDate: isoDate(o.fxRateDate, formatDate), transactionId: String(o.transactionId), accountId: String(o.accountId)
      }));
      const label = byId[t.transactionId];
      let choice = label ? categoryFor({ type: label.type, category: label.category, subCategory: label.subCategory, amount: t.amountEur || 0 }) : '';
      // An old rule filed card payments as savings, and a card bill was filed as a transfer: decide both again.
      if (choice === C.TRANSFER && (t.classification === 'card' || t.category === 'MONTHLY_VISA_PAYMENT')) choice = '';
      const mine = Boolean(choice) && label.reviewed === true || Boolean(choice) && String(label.reviewed).toUpperCase() === 'TRUE';
      return Object.assign(t, {
        choice: choice, onlyThis: false, setBy: choice ? (mine ? ns.Categorise.SET_BY.YOU : ns.Categorise.SET_BY.BEFORE) : '',
        chosenAt: mine ? String(label.updatedAt || '') : ''
      });
    });
  }

  /**
   * Transactions of the older sheet that no live account has (closed accounts, and years before the sync).
   * @param {Array<Object>} old - Its rows by header.
   * @param {Array<Object>} live - Transactions already there.
   * @param {Array<string>} owners - Known owners, to recognise one in a source's name.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @returns {{rows: Array<Object>, skipped: Array<string>, unreadable: number}} Rows, the sources that are copies of
   *   live accounts, and rows without a date or an amount.
   */
  function historyRows(old, live, owners, formatDate) {
    const id = function (date, amount) { return date + '|' + Number(amount).toFixed(2); };
    const known = {};
    live.forEach(function (t) { known[id(t.bookingDate, t.amountEur)] = true; });
    let unreadable = 0;
    const bySource = {};
    old.forEach(function (o) {
      const date = isoDate(o.Date, formatDate);
      const amount = number(o.Amount);
      if (!date || amount === null) {
        if (o.Date || o.Amount) unreadable++;
        return;
      }
      const source = String(o.Source || '').trim() || 'Other';
      (bySource[source] = bySource[source] || []).push({ o: o, date: date, amount: amount });
    });
    const skipped = [];
    const rows = [];
    const used = {};
    Object.keys(bySource).forEach(function (source) {
      const list = bySource[source];
      const shared = list.filter(function (r) { return known[id(r.date, r.amount)]; }).length;
      if (list.length > 5 && shared / list.length >= COPY_SHARE) {
        skipped.push(source);
        return;
      }
      const slug = ns.Connections.slug(source);
      const owner = owners.filter(function (o) { return o && slug.indexOf(ns.Connections.slug(o)) !== -1; })[0] || '';
      list.forEach(function (r) {
        const text = String(r.o.Communication || r.o.Operation || '').replace(/\s+/g, ' ').trim();
        const base = HISTORY + '-' + ns.Hash.fnv1a([source, r.date, r.amount, String(r.o.Operation || ''), String(r.o.Reference || '')].join('|'));
        used[base] = (used[base] || 0) + 1;
        const choice = categoryFor({ type: r.o.Type, category: r.o.Category, subCategory: r.o['Sub-Category'], amount: r.amount });
        rows.push(Object.assign(ns.TransactionsTab.stored({
          bookingDate: r.date, valueDate: isoDate(r.o['Value Date'], formatDate), account: source, owner: owner, amountEur: r.amount,
          provider: HISTORY, accountId: HISTORY + '-' + slug, transactionId: base + '-' + used[base], status: 'booked',
          amount: r.amount, currency: 'EUR', fxRate: 1, fxRateDate: r.date, counterparty: String(r.o['Beneficiary Name'] || '').trim(), description: text
        }), { choice: choice, onlyThis: false, setBy: choice ? ns.Categorise.SET_BY.BEFORE : '', chosenAt: '' }));
      });
    });
    return { rows: rows, skipped: skipped, unreadable: unreadable };
  }

  /**
   * @param {Object} old - `owners` (old `account_owners`), `coverage` (old `data_coverage`), `manual` (old
   *   `manual_balances`, with `amountEur`) and `balances` (old `raw_balances`), all by header.
   * @param {Array<Object>} transactions - Live transactions.
   * @param {string} today - ISO date.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @returns {Array<import('./accounts.js').AccountRow>} The new `Accounts` lines.
   */
  function accountRows(old, transactions, today, formatDate) {
    const upTo = {};
    old.coverage.forEach(function (c) { if (c.accountId) upTo[String(c.accountId)] = isoDate(c.upTo, formatDate); });
    const holders = {};
    old.balances.forEach(function (b) { if (b.holderName) holders[String(b.accountId)] = b.holderName; });
    const shared = { save: function () {}, load: function () { return []; } };
    const accounts = ns.Accounts.create(shared);
    old.owners.filter(function (o) { return o.accountId; }).forEach(function (o) {
      accounts.assign([{
        provider: String(o.provider), accountId: String(o.accountId), bank: String(o.bank || ''), accountName: String(o.accountName || ''),
        connection: String(o.connection || ''), holderName: holders[String(o.accountId)] || '', ibanMasked: String(o.ibanMasked || '')
      }], { holder: '' });
    });
    const rows = accounts.rows();
    const byName = {};
    rows.forEach(function (r, i) {
      const o = old.owners.filter(function (x) { return String(x.accountId) === r.id; })[0];
      r.owner = ns.Connections.slug(String(o.owner || ''));
      r.frequency = String(o.frequency || r.frequency);
      r.upTo = upTo[r.id] || '';
      byName[r.name] = rows[i];
    });
    old.manual.filter(function (m) { return m.accountName; }).sort(function (a, b) {
      return isoDate(a.date, formatDate) < isoDate(b.date, formatDate) ? -1 : 1;
    }).forEach(function (m) {
      const name = ns.Accounts.nameOf(String(m.bank === 'Property' ? '' : m.bank || ''), String(m.accountName));
      let row = byName[name];
      if (!row) {
        row = byName[name] = {
          include: true, name: name, owner: '', kind: 'Cash', balance: null, balanceDate: '', upTo: '', todo: '',
          id: 'manual:' + ns.Connections.slug(name), provider: '', connection: '', holder: '', iban: '', frequency: '', tracked: false
        };
        rows.push(row);
      }
      row.owner = ns.Connections.slug(String(m.owner || '')) || row.owner;
      if (ns.Accounts.KINDS.indexOf(m.kind) !== -1) row.kind = m.kind;
      if (number(m.amountEur) === null) return;
      row.balance = number(m.amountEur);
      row.balanceDate = isoDate(m.date, formatDate);
    });
    return ns.Accounts.refresh(rows, {
      balances: old.balances.map(function (b) { return Object.assign({}, b, { accountId: String(b.accountId), amountEur: number(b.amountEur) }); }),
      readIds: [], csvEnds: {}, transactions: transactions, today: today
    });
  }

  /**
   * @param {Array<Object>} rows - Transactions.
   * @returns {Object<string, {rows: number, cents: number}>} Rows and total per account id.
   */
  function totals(rows) {
    const out = {};
    rows.forEach(function (t) {
      const at = out[t.accountId] || (out[t.accountId] = { rows: 0, cents: 0 });
      at.rows++;
      at.cents += Math.round((number(t.amountEur) || 0) * 100);
    });
    return out;
  }

  /**
   * Builds the new tabs from the old ones.
   * @param {Object} old - Old tabs, each as rows by header: `transactions`, `unclassified`, `categorised`, `owners`,
   *   `coverage`, `manual` (with `amountEur`), `balances`, and `history` (the older sheet's transactions).
   * @param {string} today - ISO date.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @returns {{transactions: Array<Object>, accounts: Array<Object>, categories: Array<Object>, report: Array<string>}} New rows
   *   and what to tell the owner (counts and account names only).
   * @throws {Error} DataError when an account's rows or total differ between old and new.
   */
  function build(old, today, formatDate) {
    const source = old.transactions.concat(old.unclassified).filter(function (t) { return t.transactionId; });
    const live = liveRows(source, old.categorised, formatDate);
    const accounts = accountRows(old, live, today, formatDate);
    const history = historyRows(old.history, live, accounts.map(function (a) { return a.owner; }), formatDate);
    const sorted = ns.TxnMerge.sortRows(live.concat(history.rows));
    const done = ns.Categorise.run(sorted, ns.Accounts.context(accounts));
    const before = totals(source.map(function (t) { return Object.assign({}, t, { accountId: String(t.accountId) }); }));
    const after = totals(done.rows);
    const wrong = Object.keys(before).filter(function (id) {
      return !after[id] || after[id].rows !== before[id].rows || after[id].cents !== before[id].cents;
    });
    if (wrong.length) throw ns.Errors.create('DataError', 'The totals of ' + wrong.length + ' accounts differ after the move; nothing was written');
    const open = done.rows.filter(function (t) { return !t.choice; }).length;
    return {
      transactions: ns.Categorise.forReading(done.rows),
      accounts: accounts,
      categories: C.DEFAULTS.map(function (d) { return { group: d[0], category: d[1] }; }),
      report: [
        'Transactions moved: ' + live.length + ', in ' + Object.keys(before).length + ' accounts; the count and total of each are the same as before.',
        'Older transactions added: ' + history.rows.length + (history.unreadable ? ' (' + history.unreadable + ' without a date or amount left out)' : '') + '.',
        'Left out as copies of live accounts: ' + (history.skipped.join(', ') || 'none') + '.',
        'Lines to sort: ' + open + '.'
      ]
    };
  }

  ns.Upgrade = { build: build, objects: objects, categoryFor: categoryFor, isoDate: isoDate, number: number };
})(globalThis.BankSync);
