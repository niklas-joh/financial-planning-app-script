/**
 * @fileoverview The `Accounts` and `Categories` tabs.
 */
(function (ns) {
  /** @type {Array<import('./table.js').Column>} */
  const ACCOUNT_COLUMNS = Object.freeze([
    { key: 'include', header: 'Include', type: 'flag' },
    { key: 'name', header: 'Account', type: 'text' },
    { key: 'owner', header: 'Owner', type: 'text' },
    { key: 'kind', header: 'Kind', type: 'text' },
    { key: 'balance', header: 'Balance €', type: 'number' },
    { key: 'balanceDate', header: 'Balance date', type: 'date' },
    { key: 'upTo', header: 'Transactions up to', type: 'date' },
    { key: 'todo', header: 'What to do', type: 'text' },
    { key: 'id', header: 'id', type: 'text' },
    { key: 'provider', header: 'provider', type: 'text' },
    { key: 'connection', header: 'connection', type: 'text' },
    { key: 'holder', header: 'holder', type: 'text' },
    { key: 'iban', header: 'iban', type: 'text' },
    { key: 'frequency', header: 'frequency', type: 'text' },
    { key: 'tracked', header: 'tracked', type: 'flag' }
  ]);
  /** @type {Array<import('./table.js').Column>} */
  const CATEGORY_COLUMNS = Object.freeze([
    { key: 'group', header: 'Group', type: 'text' },
    { key: 'category', header: 'Category', type: 'text' }
  ]);

  /**
   * @param {Object} spreadsheet - Spreadsheet-like.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @returns {Object} The `Accounts` table. A line the owner typed without an id gets one.
   */
  function accounts(spreadsheet, formatDate) {
    const table = ns.Table.create(spreadsheet, ns.Config.TABS.ACCOUNTS, ACCOUNT_COLUMNS, formatDate);
    return Object.assign({}, table, {
      load: function () {
        return table.load().filter(function (r) { return r.name; }).map(function (r) {
          return r.id ? r : Object.assign({}, r, { id: 'manual:' + ns.Connections.slug(r.name) });
        });
      }
    });
  }

  /**
   * @param {Object} spreadsheet - Spreadsheet-like.
   * @returns {Object} The `Categories` table: lines with both a group and a category.
   */
  function categories(spreadsheet) {
    const table = ns.Table.create(spreadsheet, ns.Config.TABS.CATEGORIES, CATEGORY_COLUMNS, String);
    return Object.assign({}, table, {
      load: function () {
        return table.load().map(function (r) { return { group: r.group.trim(), category: r.category.trim() }; })
          .filter(function (r) { return r.group && r.category; });
      }
    });
  }

  ns.SmallTabs = { accounts: accounts, categories: categories, ACCOUNT_COLUMNS: ACCOUNT_COLUMNS };
})(globalThis.BankSync);
