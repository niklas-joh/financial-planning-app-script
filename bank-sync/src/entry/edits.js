/**
 * @fileoverview What happens right after the owner edits a cell: a category goes to the merchant's other lines, a typed
 * balance gets today's date, and a renamed category keeps its lines. Runs as the simple `onEdit` trigger.
 */
(function (ns) {
  /**
   * A category or "Only this one" changed on `Transactions`.
   * @param {Object} e - Edit event.
   * @param {Object} sheet - From `Container.tabs`.
   */
  function transactionEdited(e, sheet) {
    const store = sheet.store;
    const rows = store.load({ blanks: true });
    const first = e.range.getColumn();
    const last = first + e.range.getNumColumns() - 1;
    const touches = function (key) { const at = store.position(key); return at >= first && at <= last; };
    if (!touches('choice') && !touches('onlyThis')) return;
    const edited = [];
    for (let i = 0; i < e.range.getNumRows(); i++) {
      const position = e.range.getRow() - 2 + i;
      if (position >= 0 && position < rows.length) edited.push(position);
    }
    if (!edited.length) return;
    const done = ns.Categorise.choose(rows, edited, {
      now: new Date().toISOString(), oldValue: touches('choice') && edited.length === 1 ? e.oldValue : undefined
    }, ns.Accounts.context(sheet.accounts.rows()));
    store.saveChoices(done.rows, done.changed);
    const row = done.rows[edited[0]];
    if (!done.others) return;
    e.source.toast((row.choice || 'The change') + ' also went to ' + done.others + ' other lines of ' +
      ns.TransactionsTab.shownText(row).merchant + '. To change only one line, tick "Only this one" first.', 'Category', 8);
  }

  /**
   * A line changed on `Accounts`: a typed balance gets today's date, and Include changes what counts on `Overview`.
   * @param {Object} e - Edit event.
   * @param {Object} sheet - From `Container.tabs`.
   */
  function accountEdited(e, sheet) {
    const tab = sheet.accountsTab;
    sheet.accounts.rows();
    const column = e.range.getColumn();
    if (column === tab.position('balance')) {
      e.range.offset(0, tab.position('balanceDate') - column).setValue(new Date());
    } else if (column === tab.position('include')) {
      sheet.store.save(sheet.store.load());
    }
  }

  /**
   * A category was renamed on `Categories`: its lines follow. A new or removed one only changes `Overview`.
   * @param {Object} e - Edit event.
   * @param {Object} sheet - From `Container.tabs`.
   */
  function categoryEdited(e, sheet) {
    const name = String(e.value || '').trim();
    if (e.range.getNumRows() === 1 && e.range.getColumn() === sheet.categoriesTab.position('category') && e.oldValue && name) {
      sheet.store.save(sheet.store.load().map(function (t) {
        return t.choice === e.oldValue ? Object.assign({}, t, { choice: name }) : t;
      }));
    }
    sheet.refreshOverview();
  }

  /**
   * @param {Object} e - Edit event.
   */
  function handle(e) {
    const tabs = ns.Config.TABS;
    const name = e.range.getSheet().getName();
    if (e.range.getRow() + e.range.getNumRows() - 1 < 2) return;
    const handler = { [tabs.TRANSACTIONS]: transactionEdited, [tabs.ACCOUNTS]: accountEdited, [tabs.CATEGORIES]: categoryEdited }[name];
    if (!handler) return;
    const sheet = ns.Container.tabs(e.source);
    sheet.categoriesTab.load();
    try {
      handler(e, sheet);
    } catch (err) {
      e.source.toast(ns.Redact.text(err.name + ': ' + err.message), 'Bank Sync', 8);
    }
  }

  ns.Edits = { handle: handle };
})(globalThis.BankSync);

/**
 * Runs after every edit in the spreadsheet.
 * @param {Object} e - Edit event.
 */
function onEdit(e) { BankSync.Edits.handle(e); }
