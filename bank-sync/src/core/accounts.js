/**
 * @fileoverview The accounts, one line each on the `Accounts` tab: whose it is, whether it counts, what is on it, how far
 * its transactions reach and what to do next. The owner may change Include, Owner, Kind and (for accounts no bank
 * connection reads) the balance; a sync adds new accounts and fills the rest. Items without transactions, such as a
 * house or a loan, are lines here too.
 */
(function (ns) {
  const COV = ns.Config.COVERAGE;
  const CSV_ID = ns.Config.CSV.PROVIDER_ID;
  /** Kinds that add up to the wealth on Overview, in its order; child savings are shown apart. */
  const KINDS = Object.freeze(['Cash', 'Investments', 'Pension', 'Property', 'Loan', 'Child savings']);
  const INVESTMENTS_SUFFIX = '#investments';
  /** Which of a bank's balances to show, best first (ISO 20022 codes); any other one counts last. */
  const BALANCE_TYPES = ['ITAV', 'CLAV', 'XPCD', 'ITBD', 'CLBD'];

  /**
   * @typedef {Object} AccountRow
   * @property {boolean} include - Whether its transactions and balance count on Overview.
   * @property {string} name - Name shown, e.g. 'BIL Current Common'.
   * @property {string} owner - Whose it is, as typed.
   * @property {string} kind - One of `KINDS`.
   * @property {?number} balance - In euros, or null when unknown.
   * @property {string} balanceDate - Date of the balance, or ''.
   * @property {string} upTo - Date its transactions are complete up to, or ''.
   * @property {string} todo - What to do next, or ''.
   * @property {string} id - Account id; `manual:...` for an item no provider reads.
   * @property {string} provider - Provider id, or ''.
   * @property {string} connection - Connection key, or ''.
   * @property {string} holder - Account holder's name as the bank reports it, or ''.
   * @property {string} iban - Account number, or ''.
   * @property {string} frequency - How often its data should be updated.
   * @property {boolean} tracked - Whether its transactions are kept, so a gap in them makes a month incomplete.
   */

  /**
   * @param {string} bank - Bank.
   * @param {string} accountName - Account name.
   * @returns {string} Both, without saying the bank twice.
   */
  function nameOf(bank, accountName) {
    const first = String(bank || '').split(' ')[0].toLowerCase();
    if (!accountName) return bank || '';
    return !bank || String(accountName).toLowerCase().indexOf(first) === 0 ? accountName : bank + ' ' + accountName;
  }

  /**
   * Whether a transaction is money spent, received or moved, and so belongs on `Transactions`. Movements inside an
   * investment account (interest, dividends, fees, trades) do not: its value is on `Accounts`.
   * @param {import('../providers/bank-provider.js').Transaction} t - Transaction.
   * @returns {boolean} True to keep it.
   */
  function keeps(t) {
    if (t.classification === 'investment') return false;
    if (t.classification === 'card' || t.classification === 'transfer') return true;
    if (t.provider === ns.Config.TRADING212.PROVIDER_ID) return ns.Config.KEEP.TRADING212_TYPES.indexOf(t.description) !== -1;
    return !isInvestmentCsv(t.provider, t.accountId);
  }

  /**
   * @param {string} provider - Provider id.
   * @param {string} accountId - Account id; a CSV account's is `<source>-<hash>`.
   * @returns {boolean} Whether it comes from an investment account's CSV export.
   */
  function isInvestmentCsv(provider, accountId) {
    return provider === CSV_ID && ns.Config.KEEP.INVESTMENT_CSV_SOURCES.indexOf(String(accountId).split('-')[0]) !== -1;
  }

  /**
   * @param {string} iso - YYYY-MM-DD.
   * @returns {number} Days since 1970-01-01.
   */
  function dayNumber(iso) {
    return Math.round(Date.parse(iso + 'T00:00:00Z') / 86400000);
  }

  /**
   * @param {string} date - ISO date, or ''.
   * @param {string} frequency - How often it should be updated.
   * @param {string} today - ISO date.
   * @returns {boolean} Whether it is more than one period (and a day) old. False without a known frequency.
   */
  function isLate(date, frequency, today) {
    const days = COV.FREQUENCY_DAYS[String(frequency || '').trim().toLowerCase()];
    if (!days) return false;
    return !date || dayNumber(today) - dayNumber(date) > days + 1;
  }

  /**
   * @param {AccountRow} row - Account.
   * @param {string} today - ISO date.
   * @returns {string} What to do next, or ''.
   */
  function todoFor(row, today) {
    if (!row.include) return '';
    if (row.provider && row.provider !== CSV_ID) {
      if (!isLate(row.upTo, row.frequency, today)) return '';
      return (row.upTo ? 'Not read since ' + row.upTo : 'Never read') + ': see Bank Sync > Setup > Show status';
    }
    const steps = [];
    if (row.provider === CSV_ID && isLate(row.upTo, row.frequency, today)) {
      steps.push(row.upTo ? 'Export from ' + row.upTo + ' and drop the CSV in the folder' : 'Export it and drop the CSV in the folder');
    }
    if (isLate(row.balanceDate, COV.DEFAULT_MANUAL_FREQUENCY, today)) steps.push('type the balance');
    const text = steps.join('; ');
    return text.charAt(0).toUpperCase() + text.slice(1);
  }

  /**
   * @param {Object} account - Provider account with its labels.
   * @param {string} owner - Owner.
   * @returns {AccountRow} The line a new account starts with.
   */
  function newRow(account, owner) {
    const labels = ns.AccountLabels.lookup([account])(account.accountId);
    const isCsv = account.provider === CSV_ID;
    const source = String(account.accountId).split('-')[0];
    const investment = isInvestmentCsv(account.provider, account.accountId);
    return {
      include: true, name: nameOf(labels.bank, labels.accountName) || account.accountId, owner: owner, kind: investment ? 'Investments' : 'Cash',
      balance: null, balanceDate: '', upTo: '', todo: '', id: account.accountId, provider: account.provider,
      connection: labels.connection, holder: labels.holderName, iban: labels.ibanMasked,
      frequency: isCsv ? COV.CSV_FREQUENCY[source] || COV.DEFAULT_CSV_FREQUENCY : 'daily', tracked: !investment
    };
  }

  /**
   * The balances to show per account line: a provider's total split into investments and cash, else its best balance.
   * @param {Array<Object>} balances - Fresh balances with `amountEur`.
   * @returns {Object<string, {cash: ?number, investments: ?number}>} Euros per account id; null when not known.
   */
  function balancesByAccount(balances) {
    const cents = function (n) { return Math.round(n * 100) / 100; };
    const byAccount = {};
    balances.forEach(function (b) { (byAccount[b.accountId] = byAccount[b.accountId] || []).push(b); });
    const out = {};
    Object.keys(byAccount).forEach(function (id) {
      const list = byAccount[id].filter(function (b) { return typeof b.amountEur === 'number'; });
      const tagged = function (kind) { return list.filter(function (b) { return b.valueKind === kind; })[0]; };
      const total = tagged('total');
      const investments = tagged('investments');
      const rank = function (b) { const at = BALANCE_TYPES.indexOf(b.balanceType); return at === -1 ? BALANCE_TYPES.length : at; };
      const best = list.slice().sort(function (a, b) { return rank(a) - rank(b); })[0];
      out[id] = total && investments
        ? { cash: cents(total.amountEur - investments.amountEur), investments: investments.amountEur }
        : { cash: best ? best.amountEur : null, investments: null };
    });
    return out;
  }

  /**
   * @param {Array<Object>} transactions - Stored transactions.
   * @returns {Object<string, string>} Latest booking date per account id.
   */
  function lastDates(transactions) {
    const out = {};
    transactions.forEach(function (t) {
      if (t.bookingDate > (out[t.accountId] || '')) out[t.accountId] = t.bookingDate;
    });
    return out;
  }

  /**
   * Brings the lines up to date after a sync.
   * @param {Array<AccountRow>} rows - Lines, new accounts included.
   * @param {{balances: Array<Object>, readIds: Array<string>, csvEnds: Object<string, string>,
   *   transactions: Array<Object>, today: string}} run - What the sync read: fresh balances, ids of the accounts whose
   *   transactions were read up to today, the end of each CSV account's newest export, every stored transaction.
   * @returns {Array<AccountRow>} New lines (inputs are not changed).
   */
  function refresh(rows, run) {
    const balances = balancesByAccount(run.balances);
    const last = lastDates(run.transactions);
    const out = [];
    const known = {};
    rows.forEach(function (r) { known[r.id] = true; });
    rows.forEach(function (r) {
      const row = Object.assign({}, r);
      const fresh = balances[row.id];
      if (fresh && fresh.cash !== null) Object.assign(row, { balance: fresh.cash, balanceDate: run.today });
      if (row.provider === CSV_ID) {
        [run.csvEnds[row.id], last[row.id]].forEach(function (date) { if (date > row.upTo) row.upTo = date; });
      } else if (run.readIds.indexOf(row.id) !== -1) {
        row.upTo = run.today;
      }
      out.push(row);
      if (!fresh || fresh.investments === null) return;
      const part = { balance: fresh.investments, balanceDate: run.today, upTo: row.upTo };
      const id = row.id + INVESTMENTS_SUFFIX;
      if (!known[id]) out.push(Object.assign({}, row, part, { id: id, name: row.name + ' (investments)', kind: 'Investments', tracked: false }));
      else run.parts = Object.assign(run.parts || {}, { [id]: part });
    });
    return out.map(function (r) {
      const row = run.parts && run.parts[r.id] ? Object.assign({}, r, run.parts[r.id]) : r;
      return Object.assign({}, row, { todo: todoFor(row, run.today) });
    });
  }

  /**
   * @param {Array<AccountRow>} rows - Lines.
   * @returns {import('./categorise.js').Context} Own account numbers and holders, to recognise transfers.
   */
  function context(rows) {
    const list = function (key) { return rows.map(function (r) { return r[key]; }).filter(Boolean); };
    return { ibans: list('iban'), holders: list('holder') };
  }

  /**
   * @param {Array<AccountRow>} rows - Lines.
   * @returns {function(Object): boolean} Whether a transaction counts: its account is not switched off. Accounts
   *   without a line (closed ones, from before the upgrade) count.
   */
  function counts(rows) {
    const off = {};
    rows.forEach(function (r) { if (!r.include) off[r.id] = true; });
    return function (t) { return !off[t.accountId]; };
  }

  /**
   * The accounts for one sync run.
   * @param {{load: function(): Array<AccountRow>, save: function(Array<AccountRow>): void}} tab - The `Accounts` tab.
   * @returns {{rows: function(): Array<AccountRow>, assign: function(Array<Object>, import('./config.js').ConnectionConfig): Array<Object>,
   *   update: function(Object): {due: Array<{name: string, action: string}>, error: (string|undefined)}}} `assign` gives each
   *   account its owner and adds a line for a new one; `update` refreshes and saves the lines, and never throws.
   */
  function create(tab) {
    let rows = null;
    const load = function () { return rows || (rows = tab.load()); };
    return {
      rows: load,
      assign: function (accounts, connection) {
        return accounts.map(function (a) {
          let row = load().filter(function (r) { return r.id === a.accountId; })[0];
          if (!row) {
            row = newRow(a, a.provider === CSV_ID ? '' : ns.Connections.slug(connection.holder || ''));
            load().push(row);
          }
          return Object.assign({}, a, { owner: row.owner });
        });
      },
      update: function (run) {
        try {
          rows = refresh(load(), run);
          tab.save(rows);
          return { due: rows.filter(function (r) { return r.todo; }).map(function (r) { return { name: r.name, action: r.todo }; }) };
        } catch (e) {
          return { due: [], error: ns.Redact.text(e.name + ': ' + e.message) };
        }
      }
    };
  }

  ns.Accounts = {
    KINDS: KINDS, nameOf: nameOf, keeps: keeps, isInvestmentCsv: isInvestmentCsv, refresh: refresh, context: context,
    counts: counts, create: create
  };
})(globalThis.BankSync);
