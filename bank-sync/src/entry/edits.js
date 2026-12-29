/**
 * @fileoverview What happens right after the owner edits a cell: a label goes to the merchant's other lines, a typed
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

  /** The label's cells, by the name `Categories.complete` uses. */
  const PART_OF = Object.freeze({ type: 'type', cat: 'category', sub: 'sub' });

  /**
   * A label or "Only this one" changed on `Transactions`. The lines are read and written by position, so no sync may
   * write the tab in between; one that wrote it just before may have put another line where the owner clicked.
   * A Type alone stays on its line until its Category is picked; then the merchant's other lines follow.
   * @param {Object} e - Edit event.
   * @param {Object} sheet - From `Container.tabs`.
   */
  function transactionEdited(e, sheet) {
    const C = ns.Categories;
    const store = sheet.store;
    const first = e.range.getColumn();
    const last = first + e.range.getNumColumns() - 1;
    const touched = ['type', 'cat', 'sub', 'onlyThis'].filter(function (key) { const at = store.position(key); return at >= first && at <= last; });
    if (!touched.length) return;
    const list = sheet.categoriesTab.load();
    let counted = false;
    store.exclusive(function () {
      const rows = store.load({ blanks: true });
      const edited = [];
      for (let i = 0; i < e.range.getNumRows(); i++) {
        const position = e.range.getRow() - 2 + i;
        if (position >= 0 && position < rows.length && rows[position].transactionId) edited.push(position);
      }
      if (!edited.length) return;
      const one = isOneCell(e);
      const key = touched[0];
      const typed = String(e.value === undefined || e.value === null ? '' : e.value);
      const row = rows[edited[0]];
      if (one && (key === 'onlyThis' ? row.onlyThis !== (typed.toUpperCase() === 'TRUE') : store.labelAt(edited[0])[key] !== typed)) {
        tell(e, MOVED);
        return;
      }
      const tree = C.tree(list, rows.filter(function (t, i) { return edited.indexOf(i) === -1; }).map(function (t) { return t.choice; }));
      const replaced = [];
      const label = touched.filter(function (k) { return k !== 'onlyThis'; })[0];
      let half = false;
      if (label) {
        edited.forEach(function (i) {
          const cells = store.labelAt(i);
          const before = Object.assign({}, cells);
          if (one) before[label] = e.oldValue || '';
          const done = C.complete(PART_OF[label], { type: cells.type, category: cells.cat, sub: cells.sub }, tree);
          if (done.unclear.length) tell(e, cells.cat + ' is under ' + done.unclear.join(' and ') + '. Pick the Type first');
          const old = one ? C.path(before.type, before.cat, before.sub) : '';
          rows[i] = Object.assign({}, rows[i], { choice: done.label });
          if (done.label && !C.isSorted(done.label)) {
            half = true;
            rows[i] = Object.assign(rows[i], { setBy: ns.Categorise.SET_BY.YOU, chosenAt: new Date().toISOString(), was: rows[i].was || (C.isSorted(old) ? old : '') });
          } else {
            replaced.push(old, rows[i].was);
          }
        });
      }
      if (half) {
        store.saveChoices(rows, edited);
        sheet.refreshDropdowns(rows, edited, list);
        return;
      }
      const done = ns.Categorise.choose(rows, edited, { now: new Date().toISOString(), replaced: replaced },
        Object.assign({ categories: list }, ns.Accounts.context(sheet.accounts.rows())));
      store.saveChoices(done.rows, done.changed);
      sheet.refreshDropdowns(done.rows, done.changed, list);
      counted = Boolean(label);
      if (!done.others) return;
      const now = C.parts(done.rows[edited[0]].choice);
      e.source.toast(([now.category, now.sub].filter(Boolean).join(' > ') || 'The change') + ' also went to ' + done.others + ' other lines of ' +
        ns.TransactionsTab.shownText(done.rows[edited[0]]).merchant + '. To change only one line, tick "Only this one" first.', 'Category', 8);
    });
    if (counted) ns.Look.tableRows(e.source);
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
   * A line changed on `Categories`: when it was renamed, its transactions follow. Then `Overview` gets its rows again, so
   * a new category shows at once, and the dropdowns offer it.
   * @param {Object} e - Edit event.
   * @param {Object} sheet - From `Container.tabs`.
   */
  function categoryEdited(e, sheet) {
    const C = ns.Categories;
    const tab = sheet.categoriesTab;
    const key = ['type', 'category', 'sub'].filter(function (k) { return tab.position(k) === e.range.getColumn(); })[0];
    const now = tab.lineAt(e.range.getRow() - 2);
    // Half a new line: nothing to show until it has its Category.
    if (isOneCell(e) && !e.oldValue && !(now.type && now.category)) return;
    if (isOneCell(e) && key && e.oldValue) {
      const before = Object.assign({}, now, { [key]: e.oldValue });
      const from = C.path(before.type, before.category, before.sub);
      const to = C.path(now.type, now.category, now.sub);
      if (C.isSorted(from) && C.isSorted(to)) {
        const moved = sheet.store.renameChoice(from, to);
        if (moved) tell(e, moved + ' transactions moved along');
      }
    }
    sheet.refresh();
  }

  /**
   * The year, or Show or Hide for sub-categories, changed on `Overview`: other rows have something to say.
   * @param {Object} e - Edit event.
   */
  function overviewEdited(e) {
    if (isOneCell(e) && [ns.Overview.YEAR, ns.Overview.SUBS].indexOf(e.range.getA1Notation()) !== -1) ns.Look.tableRows(e.source);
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
      [tabs.OVERVIEW]: overviewEdited, [tabs.TRANSACTIONS]: transactionEdited, [tabs.ACCOUNTS]: outsideSync(accountEdited), [tabs.CATEGORIES]: outsideSync(categoryEdited)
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
