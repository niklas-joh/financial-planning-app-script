/**
 * @fileoverview Fills the Category of every transaction from what the owner chose before. Pure: rows in, rows out.
 * There is no rule list: the choices on the rows are the memory. For each row, the first of these that applies:
 *   1. the owner's own choice on the row (never changed), or the category it had before the upgrade;
 *   2. the owner's latest choice for the same merchant (not from rows ticked "Only this one");
 *   3. a transfer between own accounts; a card bill or payment without details;
 *   4. the category most earlier rows of the merchant have, then of its brand (first word);
 *   5. the type the bank gives the payment.
 * Otherwise the category stays empty, and the row is one to sort.
 */
(function (ns) {
  const C = ns.Categories;
  /** `setBy` values: chosen by the owner, carried over by the upgrade, filled in here. */
  const SET_BY = Object.freeze({ YOU: 'you', BEFORE: 'before', AUTO: 'auto' });
  const MERCHANT_WORDS = 3;
  const MIN_BRAND_LENGTH = 5;
  /** Share of a merchant's earlier rows that must agree before their category is reused. */
  const MAJORITY = 0.6;
  const PAIR_DAYS = 3;
  /** Texts that name the kind of payment, not who was paid. */
  const GENERIC = Object.freeze(['', 'WITHDRAW', 'DEPOSIT', 'PURCHASE', 'INSTANT PAYMENT', 'PAYMENT', 'TRANSFER', 'CREDIT',
    'EUROPEAN TRANSFER', 'STANDING ORDER', 'CARD PAYMENT', 'LOAD']);

  /**
   * @typedef {Object} Context
   * @property {Array<string>} ibans - Account numbers of the own accounts.
   * @property {Array<string>} holders - Account holders' names as the banks report them.
   */

  /**
   * @param {string} text - Any text.
   * @returns {Array<string>} Its words in capitals, without accents, punctuation, or words holding a digit (dates, card and branch numbers).
   */
  function words(text) {
    return String(text || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase()
      .split(/[\s,;:*|()]+/).filter(function (w) { return !/\d/.test(w); })
      .join(' ').replace(/[^A-Z ]+/g, ' ').split(' ').filter(Boolean);
  }

  /**
   * @param {Object} t - Transaction.
   * @returns {string} The merchant's key, the same for its branches and dates; '' when the row does not say who was paid.
   */
  function merchantKey(t) {
    const from = function (text) {
      const key = words(text).slice(0, MERCHANT_WORDS).join(' ');
      return GENERIC.indexOf(key) === -1 ? key : '';
    };
    return from(t.counterparty) || from(t.description);
  }

  /**
   * @param {Object} t - Transaction.
   * @returns {string} 'in' or 'out'.
   */
  function direction(t) {
    return t.amount > 0 ? 'in' : 'out';
  }

  /**
   * @param {Object<string, Object<string, number>>} counts - Counts per key and category.
   * @param {string} key - Key.
   * @returns {string} The category most rows of the key have, or '' without a clear majority.
   */
  function majority(counts, key) {
    const byCategory = counts[key];
    if (!byCategory) return '';
    const names = Object.keys(byCategory).sort(function (a, b) { return byCategory[b] - byCategory[a]; });
    const all = names.reduce(function (sum, n) { return sum + byCategory[n]; }, 0);
    return byCategory[names[0]] / all >= MAJORITY ? names[0] : '';
  }

  /**
   * Learns from the rows that carry a choice.
   * @param {Array<Object>} rows - Transactions.
   * @returns {{chosen: function(Object): string, earlier: function(Object): string}} The owner's latest choice for
   *   a row's merchant, and the category its merchant usually has. Money in and out are kept apart; a refund falls
   *   back to what was learned from the purchases.
   */
  function learn(rows) {
    const latest = {};
    const merchants = {};
    const brands = {};
    const count = function (counts, key, category) {
      const at = counts[key] || (counts[key] = {});
      at[category] = (at[category] || 0) + 1;
    };
    rows.forEach(function (t) {
      const key = merchantKey(t);
      if (!key || !t.choice || t.onlyThis || (t.setBy !== SET_BY.YOU && t.setBy !== SET_BY.BEFORE)) return;
      const id = direction(t) + '|' + key;
      if (t.setBy === SET_BY.YOU && (!latest[id] || t.chosenAt > latest[id].at)) latest[id] = { at: t.chosenAt, category: t.choice };
      count(merchants, id, t.choice);
      const brand = key.split(' ')[0];
      if (brand.length >= MIN_BRAND_LENGTH) count(brands, direction(t) + '|' + brand, t.choice);
    });
    const ids = function (t, key) {
      return t.amount > 0 ? ['in|' + key, 'out|' + key] : ['out|' + key];
    };
    const firstOf = function (list, find) {
      return list.reduce(function (found, id) { return found || find(id); }, '');
    };
    return {
      chosen: function (t) {
        const key = merchantKey(t);
        return key ? firstOf(ids(t, key), function (id) { return latest[id] ? latest[id].category : ''; }) : '';
      },
      earlier: function (t) {
        const key = merchantKey(t);
        if (!key) return '';
        return firstOf(ids(t, key), function (id) { return majority(merchants, id); }) ||
          firstOf(ids(t, key.split(' ')[0]), function (id) { return majority(brands, id); });
      }
    };
  }

  /**
   * @param {string} a - ISO date.
   * @param {string} b - ISO date.
   * @returns {number} Days between them.
   */
  function daysApart(a, b) {
    return Math.abs(Date.parse(a) - Date.parse(b)) / 86400000;
  }

  /**
   * Rows that are the two sides of one transfer: the same amount out of one own account and into another within
   * `PAIR_DAYS`. Card rows, and rows whose category is fixed as something else, never pair.
   * @param {Array<Object>} rows - Transactions.
   * @returns {Object<number, boolean>} Positions of the rows in a pair.
   */
  function pairs(rows) {
    const outs = {};
    const found = {};
    const usable = function (t) {
      return t.classification !== 'card' && t.bookingDate && t.provider !== 'history' &&
        (t.setBy !== SET_BY.YOU && t.setBy !== SET_BY.BEFORE || t.choice === C.TRANSFER);
    };
    const idOf = function (t) { return t.currency + '|' + Math.abs(t.amount).toFixed(2); };
    rows.forEach(function (t, i) {
      if (t.amount < 0 && usable(t)) (outs[idOf(t)] = outs[idOf(t)] || []).push(i);
    });
    rows.forEach(function (t, i) {
      if (!(t.amount > 0) || !usable(t)) return;
      const free = (outs[idOf(t)] || []).filter(function (j) {
        return !found[j] && rows[j].accountId !== t.accountId && daysApart(rows[j].bookingDate, t.bookingDate) <= PAIR_DAYS;
      }).sort(function (a, b) {
        return daysApart(rows[a].bookingDate, t.bookingDate) - daysApart(rows[b].bookingDate, t.bookingDate);
      });
      if (free.length) found[i] = found[free[0]] = true;
    });
    return found;
  }

  /**
   * @param {Context} context - Own account numbers and holders.
   * @returns {function(Object): boolean} Whether a row's other party is an own account or an account holder.
   */
  function ownParty(context) {
    const plain = function (iban) { return String(iban || '').replace(/\s/g, '').toUpperCase(); };
    const ibans = context.ibans.map(plain).filter(function (i) { return i.length > 10; });
    const holders = context.holders.map(words).filter(function (h) { return h.length >= 2; });
    return function (t) {
      if (t.classification === 'transfer') return true;
      const account = plain(t.counterpartyAccount);
      if (account && ibans.indexOf(account) !== -1) return true;
      const party = words(t.counterparty);
      return party.length >= 2 && holders.some(function (h) {
        const shared = h.filter(function (w) { return party.indexOf(w) !== -1; }).length;
        return shared === h.length || shared === party.length;
      });
    };
  }

  /**
   * @param {Object} t - Transaction.
   * @returns {boolean} A Trading 212 card payment (or top-up) whose details only come with the monthly report.
   */
  function awaitsReport(t) {
    return t.provider === ns.Config.TRADING212.PROVIDER_ID && !t.classification && !t.counterparty;
  }

  /**
   * Fills the category of every row the owner did not fix.
   * @param {Array<Object>} rows - Transactions.
   * @param {Context} context - Own accounts.
   * @returns {{rows: Array<Object>, changed: Array<number>}} Rows (changed ones copied) and the changed positions.
   */
  function run(rows, context) {
    const memory = learn(rows);
    const paired = pairs(rows);
    const own = ownParty(context);
    const changed = [];
    const guess = function (t, i) {
      return memory.chosen(t) ||
        (C.BY_BANK_TYPE[t.category] === C.NOT_ITEMISED ? C.NOT_ITEMISED : '') ||
        (paired[i] || own(t) ? C.TRANSFER : '') ||
        (awaitsReport(t) ? C.NOT_ITEMISED : '') ||
        memory.earlier(t) || C.BY_BANK_TYPE[t.category] || '';
    };
    const out = rows.map(function (t, i) {
      if (t.choice && (t.setBy === SET_BY.YOU || t.setBy === SET_BY.BEFORE)) return t;
      const choice = guess(t, i);
      const setBy = choice ? SET_BY.AUTO : '';
      if ((t.choice || '') === choice && (t.setBy || '') === setBy) return t;
      changed.push(i);
      return Object.assign({}, t, { choice: choice, setBy: setBy });
    });
    return { rows: out, changed: changed };
  }

  /**
   * Applies an edit the owner made on some rows (the rows already hold the new cells), then fills the others again.
   * A new category goes to the merchant's other lines, except the ones the owner chose. Lines from before the
   * upgrade follow only when they had the category that was replaced.
   * @param {Array<Object>} rows - Transactions, as on the sheet after the edit.
   * @param {Array<number>} edited - Positions of the edited rows.
   * @param {{now: string, oldValue: (string|undefined)}} edit - Time of the edit, and the category replaced (one cell only).
   * @param {Context} context - Own accounts.
   * @returns {{rows: Array<Object>, changed: Array<number>, others: number}} Rows, every changed position (edited rows
   *   included) and how many other lines got a different category.
   */
  function choose(rows, edited, edit, context) {
    const before = rows.map(function (t) { return t.choice || ''; });
    const next = rows.slice();
    edited.forEach(function (i) {
      const fixed = Boolean(next[i].choice);
      next[i] = Object.assign({}, next[i], { setBy: fixed ? SET_BY.YOU : '', chosenAt: edit.now });
      if (!fixed || next[i].onlyThis || !edit.oldValue) return;
      const key = merchantKey(next[i]);
      if (!key) return;
      next.forEach(function (t, j) {
        if (t.setBy === SET_BY.BEFORE && t.choice === edit.oldValue && direction(t) === direction(next[i]) && merchantKey(t) === key) {
          next[j] = Object.assign({}, t, { setBy: '' });
        }
      });
    });
    const done = run(next, context);
    const changed = done.rows.map(function (t, i) { return i; }).filter(function (i) { return done.rows[i] !== rows[i]; });
    const others = changed.filter(function (i) { return edited.indexOf(i) === -1 && (done.rows[i].choice || '') !== before[i]; }).length;
    return { rows: done.rows, changed: changed, others: others };
  }

  /**
   * Order on the sheet: lines to sort first, a merchant's lines together and the largest merchants on top; then the
   * rest, newest first.
   * @param {Array<Object>} rows - Transactions, newest first.
   * @returns {Array<Object>} Sorted copy.
   */
  function forReading(rows) {
    const totals = {};
    const groupOf = function (t) { return merchantKey(t) || t.transactionId; };
    const open = rows.filter(function (t) { return !t.choice; });
    open.forEach(function (t) { totals[groupOf(t)] = (totals[groupOf(t)] || 0) + Math.abs(t.amountEur || t.amount); });
    const position = new Map(open.map(function (t, i) { return [t, i]; }));
    open.sort(function (a, b) {
      const ka = groupOf(a);
      const kb = groupOf(b);
      if (ka === kb) return position.get(a) - position.get(b);
      return totals[kb] - totals[ka] || (ka < kb ? -1 : 1);
    });
    return open.concat(rows.filter(function (t) { return t.choice; }));
  }

  ns.Categorise = { SET_BY: SET_BY, words: words, merchantKey: merchantKey, run: run, choose: choose, forReading: forReading };
})(globalThis.BankSync);
