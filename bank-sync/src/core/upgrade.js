/**
 * @fileoverview One-time step from one Category column to a type, a category and a sub-category. Pure: rows in, rows out.
 * The new labels are the owner's own old ones, read again from the old `categorised` tab and the older sheet.
 * Remove this file, `planning-tabs.js`, `entry/upgrade-sheet.js` and their menu items once the upgrade is done.
 */
(function (ns) {
  const C = ns.Categories;
  const G = C.TYPES;
  const YOU = ns.Categorise.SET_BY.YOU;
  const BEFORE = ns.Categorise.SET_BY.BEFORE;
  const HISTORY = 'history';
  /** A payment this large under Mortgage was the purchase itself, not a monthly payment. */
  const HOUSE_FROM = 20000;
  /** Old type names that changed. */
  const TYPE_NOW = Object.freeze({ 'Extra': G.ONE_OFFS, 'Internal Transfer': G.TRANSFER });
  const CATEGORY_NOW = Object.freeze({ Subscriptions: 'Subscription' });
  /** The one-column categories, for a line the owner chose himself after the first upgrade. */
  const FROM_ONE = Object.freeze({
    Salary: [G.INCOME, 'Salary', ''], Benefits: [G.INCOME, 'Child Support', ''], 'Other income': [G.INCOME, 'Other', ''],
    Housing: [G.ESSENTIALS, 'Mortgage', ''], Groceries: [G.ESSENTIALS, 'Groceries', ''], Children: [G.ESSENTIALS, 'Children', ''],
    Health: [G.ESSENTIALS, 'Health', ''], 'Home and bills': [G.ESSENTIALS, 'Home', ''], Taxes: [G.ESSENTIALS, 'Taxes', ''],
    'Eating out': [G.WANTS, 'Eating out', ''], Shopping: [G.WANTS, 'Shopping', ''], 'Car and transport': [G.WANTS, 'Transportation', ''],
    Travel: [G.WANTS, 'Vacation', ''], Subscriptions: [G.WANTS, 'Subscription', ''], "Kids' activities": [G.WANTS, 'Children', 'Activities'],
    Gifts: [G.WANTS, 'Gifts', ''], 'Other wants': [G.WANTS, 'Other', ''], 'House purchase': [G.ONE_OFFS, 'House purchase', ''],
    'Large one-offs': [G.ONE_OFFS, 'Other', ''], 'Not itemised': [G.NOT_ITEMISED, 'Card payment', ''], Transfer: [G.TRANSFER, 'Internal Transfer', '']
  });

  /**
   * @param {string} category - One of the first upgrade's categories.
   * @returns {string} Its label; '' for none.
   */
  function fromOne(category) {
    const one = FROM_ONE[category];
    return one ? C.path(one[0], one[1], one[2]) : '';
  }

  /**
   * @param {{type: string, category: string, subCategory: string}} old - Old label.
   * @param {number} amount - Euros.
   * @returns {string} New label, or '' without a usable one.
   */
  function labelFor(old, amount) {
    const clean = function (x) { return String(x || '').trim(); };
    const type = TYPE_NOW[clean(old.type)] || clean(old.type);
    const category = CATEGORY_NOW[clean(old.category)] || clean(old.category);
    const sub = clean(old.subCategory);
    if (C.TYPE_LIST.indexOf(type) === -1 || !category) return '';
    if (category === 'Mortgage' && (type === G.ONE_OFFS || sub === 'Notary' || Math.abs(amount) >= HOUSE_FROM)) {
      return C.path(G.ONE_OFFS, 'House purchase', sub);
    }
    return C.path(type, category, type === G.TRANSFER && sub === category ? '' : sub);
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
   * Labels of the older sheet's transactions, by the id the first upgrade gave them, and by what the line says for one
   * whose id no longer comes out the same.
   * @param {Array<Object>} old - Its rows by header.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @returns {function(Object): string} Label of a stored transaction, or ''.
   */
  function historyLabels(old, formatDate) {
    const used = {};
    const byId = {};
    const byText = {};
    const textOf = function (source, date, amount, text) { return [source, date, Number(amount).toFixed(2), text].join('|'); };
    old.forEach(function (o) {
      const date = isoDate(o.Date, formatDate);
      const amount = number(o.Amount);
      if (!date || amount === null) return;
      const source = String(o.Source || '').trim() || 'Other';
      const base = HISTORY + '-' + ns.Hash.fnv1a([source, date, amount, String(o.Operation || ''), String(o.Reference || '')].join('|'));
      used[base] = (used[base] || 0) + 1;
      const label = labelFor({ type: o.Type, category: o.Category, subCategory: o['Sub-Category'] }, amount);
      byId[base + '-' + used[base]] = label;
      byText[textOf(source, date, amount, String(o.Communication || o.Operation || '').replace(/\s+/g, ' ').trim())] = label;
    });
    return function (t) { return byId[t.transactionId] || byText[textOf(t.account, t.bookingDate, t.amount, t.description)] || ''; };
  }

  /**
   * Gives every transaction its label. A line the owner chose himself since the first upgrade keeps that choice, without
   * sub-category; the lines the sheet had filled in are decided again.
   * @param {{rows: Array<Object>, categorised: Array<Object>, history: Array<Object>, context: Object}} old -
   *   `rows` are the transactions with their one `category1`; the others are the old tabs by header.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @returns {{transactions: Array<Object>, categories: Array<Object>, report: Array<string>}} Rows in reading order, the
   *   new category list and what to tell the owner.
   */
  function build(old, formatDate) {
    const labels = {};
    old.categorised.forEach(function (l) { if (l.type && !labels[l.transactionId]) labels[l.transactionId] = l; });
    const history = historyLabels(old.history, formatDate);
    const hadOne = {};
    let kept = 0;
    const rows = old.rows.map(function (r) {
      const t = Object.assign({}, r, { choice: '', was: '' });
      delete t.category1;
      if (r.setBy !== YOU && r.setBy !== BEFORE) return Object.assign(t, { setBy: '', chosenAt: '' });
      const l = labels[t.transactionId];
      const later = r.setBy === YOU && !(l && String(l.updatedAt || '') === r.chosenAt);
      const label = later ? '' : l ? labelFor(l, t.amountEur || 0) : history(t);
      if (later) kept++;
      return Object.assign(t, later ? { choice: fromOne(r.category1) } : { choice: label, setBy: label ? r.setBy : '', chosenAt: label ? r.chosenAt : '' });
    });
    const starters = C.toList(C.STARTERS.concat(rows.map(function (t) { return t.choice; })));
    const done = ns.Categorise.run(ns.TxnMerge.sortRows(rows), Object.assign({ categories: starters }, old.context));
    // A line whose old label is not found, and that nothing else decides, keeps its one category.
    old.rows.forEach(function (r) { if (r.setBy === YOU || r.setBy === BEFORE) hadOne[r.transactionId] = r; });
    done.rows = done.rows.map(function (t) {
      const r = !t.choice && hadOne[t.transactionId];
      return r ? Object.assign({}, t, { choice: fromOne(r.category1), setBy: r.setBy, chosenAt: r.chosenAt }) : t;
    });
    const inUse = done.rows.map(function (t) { return t.choice; });
    const categories = C.toList(C.STARTERS.concat(inUse));
    const count = function (test) { return done.rows.filter(test).length; };
    return {
      transactions: ns.Categorise.forReading(done.rows),
      categories: categories,
      report: [
        'Transactions: ' + done.rows.length + '. With a sub-category: ' + count(function (t) { return C.parts(t.choice).sub; }) +
          ', with a category only: ' + count(function (t) { const x = C.parts(t.choice); return x.category && !x.sub; }) +
          ', still to sort: ' + count(function (t) { return !C.isSorted(t.choice); }) + '.',
        'Categories you chose yourself since the first upgrade: ' + kept + ' (kept).'
      ]
    };
  }

  ns.Upgrade = { build: build, objects: objects, labelFor: labelFor, isoDate: isoDate, number: number };
})(globalThis.BankSync);
