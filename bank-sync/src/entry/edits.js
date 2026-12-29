/**
 * @fileoverview What happens right after the owner edits a cell: a category goes to the merchant's other lines, a typed
 * balance gets today's date, and a renamed category keeps its lines. Runs as the simple `onEdit` trigger.
 */
(function (ns) {
  const MOVED = 'An update was writing the lines just now. Look at this line and choose again';
  const BUSY = 'An update is running, so this change was not kept. Try again in a few minutes';

  /**
   * @param {Object} e - Edit event.
   * @param {string} text - Message.
   */
  function tell(e, text) { e.source.toast(text, 'Bank Sync', 8); }

  /**
   * @param {Object} e - Edit event.
   * @returns {boolean} Whether one cell was edited; only then does the event hold its old and new value.
   */
  function isOneCell(e) { return e.range.getNumRows() === 1 && e.range.getNumColumns() === 1; }

  /**
   * A category or "Only this one" changed on `Transactions`. The lines are read and written by position, so no sync may
   * write the tab in between; one that wrote it just before may have put another line where the owner clicked.
   * @param {Object} e - Edit event.
   * @param {Object} sheet - From `Container.tabs`.
   */
  function transactionEdited(e, sheet) {
    const store = sheet.store;
    const first = e.range.getColumn();
    const last = first + e.range.getNumColumns() - 1;
    const touches = function (key) { const at = store.position(key); return at >= first && at <= last; };
    if (!touches('choice') && !touches('onlyThis')) return;
    store.exclusive(function () {
      const rows = store.load({ blanks: true });
      const edited = [];
      for (let i = 0; i < e.range.getNumRows(); i++) {
        const position = e.range.getRow() - 2 + i;
        if (position >= 0 && position < rows.length) edited.push(position);
      }
      if (!edited.length) return;
      const now = rows[edited[0]];
      const typed = String(e.value === undefined || e.value === null ? '' : e.value);
      const there = touches('choice') ? now.choice === typed : now.onlyThis === (typed.toUpperCase() === 'TRUE');
      if (isOneCell(e) && !there) {
        tell(e, MOVED);
        return;
      }
      const done = ns.Categorise.choose(rows, edited, {
        now: new Date().toISOString(), oldValue: touches('choice') && edited.length === 1 ? e.oldValue : undefined
      }, ns.Accounts.context(sheet.accounts.rows()));
      store.saveChoices(done.rows, done.changed);
      const row = done.rows[edited[0]];
      if (!done.others) return;
      e.source.toast((row.choice || 'The change') + ' also went to ' + done.others + ' other lines of ' +
        ns.TransactionsTab.shownText(row).merchant + '. To change only one line, tick "Only this one" first.', 'Category', 8);
    });
  }

  /**
   * A line changed on `Accounts`: a typed balance gets today's date, and Include changes what counts on `Overview`.
   * @param {Object} e - Edit event.
   * @param {Object} sheet - From `Container.tabs`.
   */
  function accountEdited(e, sheet) {
    const tab = sheet.accountsTab;
    const column = e.range.getColumn();
    if (column === tab.position('balance')) {
      const empty = isOneCell(e) && (e.value === undefined || e.value === '');
      e.range.offset(0, tab.position('balanceDate') - column).setValue(empty ? '' : new Date());
    } else if (column === tab.position('include')) {
      sheet.store.saveCounts();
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
      sheet.store.renameChoice(e.oldValue, name);
    }
    sheet.refreshOverview();
  }

  /**
   * Runs an edit of `Accounts` or `Categories` while no sync runs: a sync reads both at its start and would write the
   * old values back at its end. During a sync the cell gets its old value back.
   * @param {function(Object, Object): void} handler - The edit's work.
   * @returns {function(Object, Object): void} The same, outside syncs only.
   */
  function outsideSync(handler) {
    return function (e, sheet) {
      try {
        ns.Lock.run(LockService, ns.Config.TRANSACTIONS.EDIT_LOCK_WAIT_MS, function () {
          handler(e, sheet);
          SpreadsheetApp.flush();
        });
      } catch (err) {
        if (err.name !== 'LockError') throw err;
        if (isOneCell(e)) e.range.setValue(e.oldValue === undefined ? '' : e.oldValue);
        tell(e, BUSY);
      }
    };
  }

  /**
   * @param {Object} e - Edit event.
   */
  function handle(e) {
    const tabs = ns.Config.TABS;
    const name = e.range.getSheet().getName();
    if (e.range.getRow() + e.range.getNumRows() - 1 < 2) return;
    const handler = {
      [tabs.TRANSACTIONS]: transactionEdited, [tabs.ACCOUNTS]: outsideSync(accountEdited), [tabs.CATEGORIES]: outsideSync(categoryEdited)
    }[name];
    if (!handler) return;
    const sheet = ns.Container.tabs(e.source);
    try {
      handler(e, sheet);
    } catch (err) {
      tell(e, err.name === 'LockError' ? MOVED : ns.Redact.text(err.name + ': ' + err.message));
    }
  }

  ns.Edits = { handle: handle };
})(globalThis.BankSync);

/**
 * Runs after every edit in the spreadsheet.
 * @param {Object} e - Edit event.
 */
function onEdit(e) { BankSync.Edits.handle(e); }
