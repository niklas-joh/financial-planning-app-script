/**
 * @fileoverview Labels of a transaction: a type, a category and a sub-category. The types are fixed, because `Overview`
 * counts by them; categories and sub-categories are the owner's, one line each on the `Categories` tab. In code a label
 * is one text, `Type|Category|Sub-category` (a "path"); the last part may be empty, and '' is no label at all.
 */
(function (ns) {
  const TYPES = Object.freeze({
    INCOME: 'Income', ESSENTIALS: 'Essentials', WANTS: 'Wants/Pleasure', SAVINGS: 'Savings', ONE_OFFS: 'One-offs',
    TRANSFER: 'Transfer', NOT_ITEMISED: 'Not itemised'
  });
  /** Types in the order of the dropdown. */
  const TYPE_LIST = Object.freeze(Object.keys(TYPES).map(function (k) { return TYPES[k]; }));
  /** Types a refund can belong to. */
  const SPENDING = Object.freeze([TYPES.ESSENTIALS, TYPES.WANTS, TYPES.ONE_OFFS]);
  const SEPARATOR = '|';

  /**
   * @param {string} type - Type.
   * @param {string} category - Category, or ''.
   * @param {string} sub - Sub-category, or ''.
   * @returns {string} The path; '' without a type.
   */
  function path(type, category, sub) {
    const clean = [type, category, category ? sub : ''].map(function (s) { return String(s || '').replace(/\|/g, '/').trim(); });
    return clean[0] ? clean.join(SEPARATOR) : '';
  }

  /**
   * @param {string} label - Path.
   * @returns {{type: string, category: string, sub: string}} Its parts.
   */
  function parts(label) {
    const p = String(label || '').split(SEPARATOR);
    return { type: p[0] || '', category: p[1] || '', sub: p[2] || '' };
  }

  /**
   * @param {string} label - Path.
   * @returns {boolean} Whether it has a category; a type alone still leaves the line to sort.
   */
  function isSorted(label) { return Boolean(parts(label).category); }

  const own = function (category) { return path(TYPES.TRANSFER, category, ''); };
  const wants = function (category, sub) { return path(TYPES.WANTS, category, sub); };

  /** Money between own accounts. */
  const TRANSFER = own('Internal Transfer');
  /** A card bill, and a card payment whose merchant is not known yet. Counted as spending under "Not sorted". */
  const CARD_BILL = path(TYPES.NOT_ITEMISED, 'Card bill', '');
  const CARD_PAYMENT = path(TYPES.NOT_ITEMISED, 'Card payment', '');

  /**
   * Label by the type the bank or card gives a payment; used when nothing was learned about the merchant.
   * Types that say nothing about the purchase (MISCELLANEOUS, PAYMENT, ...) are left out on purpose.
   */
  const BY_BANK_TYPE = Object.freeze({
    SPENDING_CASHBACK: path(TYPES.INCOME, 'Other', 'Cashback'), INTEREST: path(TYPES.INCOME, 'Other', 'Interest Rate'),
    CHARGE: path(TYPES.ESSENTIALS, 'Banks', 'VISA charges'), NEW_CARD_COST: path(TYPES.ESSENTIALS, 'Banks', 'VISA charges'),
    UTILITIES: path(TYPES.ESSENTIALS, 'Home', ''), RESTAURANTS: wants('Eating out', ''), RETAIL_STORES: wants('Shopping', ''),
    CLOTHING_STORES: wants('Shopping', 'Clothes'), MAIL_OR_TELEPHONE_ORDER: wants('Shopping', ''), TRANSPORT: wants('Transportation', ''),
    AUTOMOBILE: wants('Transportation', ''), HOTELS: wants('Vacation', 'Accommodation'), AIRLINES: wants('Vacation', 'Travel'),
    ENTERTAINMENT: wants('Other', ''), MEMBERSHIPS: wants('Subscription', '')
  });

  /** Labels the code gives by itself, so `Categories` starts with them. */
  const STARTERS = Object.freeze([TRANSFER, CARD_BILL, CARD_PAYMENT].concat(Object.keys(BY_BANK_TYPE).map(function (k) { return BY_BANK_TYPE[k]; })));

  /**
   * @param {Array<string>} paths - Labels, in any order.
   * @returns {Array<{type: string, category: string, sub: string}>} Each once: types in their fixed order, then
   *   alphabetical. A category without sub-category is left out when it also has some with.
   */
  function toList(paths) {
    const unique = paths.filter(function (p, i) { return isSorted(p) && paths.indexOf(p) === i; });
    const deeper = {};
    unique.forEach(function (p) { const x = parts(p); if (x.sub) deeper[path(x.type, x.category, '')] = true; });
    return unique.filter(function (p) { return !deeper[p]; }).map(parts).sort(function (a, b) {
      return TYPE_LIST.indexOf(a.type) - TYPE_LIST.indexOf(b.type) || a.category.localeCompare(b.category) || a.sub.localeCompare(b.sub);
    });
  }

  /**
   * The list `Overview` shows: every line of `Categories` in its order, and any label in use that is missing there, so
   * no amount can disappear from the table when a line is removed.
   * @param {Array<{type: string, category: string, sub: string}>} list - From `Categories`.
   * @param {Array<string>} used - Labels of the transactions.
   * @returns {Array<{type: string, category: string, subs: Array<string>, loose: boolean}>} Categories with their
   *   sub-categories; `loose` when some transactions have the category only.
   */
  function tree(list, used) {
    const out = [];
    const at = {};
    const add = function (x) {
      if (!x.category) return;
      const key = path(x.type, x.category, '');
      if (!at[key]) {
        at[key] = { type: x.type, category: x.category, subs: [], loose: false };
        out.push(at[key]);
      }
      if (x.sub && at[key].subs.indexOf(x.sub) === -1) at[key].subs.push(x.sub);
    };
    list.forEach(add);
    const seen = {};
    used.forEach(function (p) {
      if (seen[p]) return;
      seen[p] = true;
      const x = parts(p);
      add(x);
      if (x.category && !x.sub) at[path(x.type, x.category, '')].loose = true;
    });
    return out;
  }

  /**
   * @param {Array<{type: string, category: string, sub: string}>} list - From `Categories`.
   * @returns {function(string): string} Turns a label the code wants to give into one on the list: without its
   *   sub-category if only that is missing, '' if the category is.
   */
  function onList(list) {
    const known = {};
    list.forEach(function (x) { known[path(x.type, x.category, x.sub)] = known[path(x.type, x.category, '')] = true; });
    return function (label) {
      const x = parts(label);
      const short = path(x.type, x.category, '');
      return known[label] ? label : known[short] ? short : '';
    };
  }

  /**
   * Completes a line after the owner changed one of its three cells.
   * @param {string} changed - 'type', 'category' or 'sub'.
   * @param {{type: string, category: string, sub: string}} now - The cells after the edit.
   * @param {Array<{type: string, category: string, subs: Array<string>}>} categories - From `tree`.
   * @returns {{label: string, unclear: Array<string>}} The label (a type alone while the category is still to pick, ''
   *   when the owner emptied it), and the types to choose from when a category without a type is in more than one.
   */
  function complete(changed, now, categories) {
    const find = function (type, category) { return categories.filter(function (c) { return c.type === type && c.category === category; })[0]; };
    if (changed !== 'sub' && !now[changed]) return { label: '', unclear: [] };
    let type = now.type;
    if (changed === 'category' && !find(type, now.category)) {
      const types = categories.filter(function (c) { return c.category === now.category; }).map(function (c) { return c.type; });
      if (types.length > 1 && !type) return { label: '', unclear: types };
      type = types[0] || type;
    }
    const category = find(type, now.category);
    if (changed === 'type' && !category) return { label: path(type, '', ''), unclear: [] };
    const sub = changed === 'sub' || (category && category.subs.indexOf(now.sub) !== -1) ? now.sub : '';
    return { label: path(type, now.category, sub), unclear: [] };
  }

  ns.Categories = {
    TYPES: TYPES, TYPE_LIST: TYPE_LIST, SPENDING: SPENDING, TRANSFER: TRANSFER, CARD_BILL: CARD_BILL, CARD_PAYMENT: CARD_PAYMENT,
    BY_BANK_TYPE: BY_BANK_TYPE, STARTERS: STARTERS, path: path, parts: parts, isSorted: isSorted, toList: toList, tree: tree,
    onList: onList, complete: complete
  };
})(globalThis.BankSync);
