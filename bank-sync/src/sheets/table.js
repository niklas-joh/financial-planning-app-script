/**
 * @fileoverview Reads and writes a tab whose first row is its header, one batch call each way. Columns are found by
 * their header, so they can be moved. Text columns are plain text, so nothing a bank sends can become a formula.
 */
(function (ns) {
  /**
   * @typedef {Object} Column
   * @property {string} key - Property of the row.
   * @property {string} header - Header on the tab.
   * @property {string} type - 'text', 'number' (an empty cell is null), 'flag' (true or false) or 'date' (ISO text here, a date cell there).
   * @property {boolean} [shown] - Only written for the reader; never read back.
   */

  /**
   * @param {string} type - Column type.
   * @param {*} cell - Cell value.
   * @param {function(Date): string} formatDate - Date to ISO date.
   * @returns {*} Value for the row.
   */
  function fromCell(type, cell, formatDate) {
    const empty = cell === '' || cell === null || cell === undefined;
    if (type === 'number') return empty ? null : Number(cell);
    if (type === 'flag') return cell === true || String(cell).toUpperCase() === 'TRUE';
    if (empty) return '';
    return cell instanceof Date ? formatDate(cell) : String(cell);
  }

  /**
   * @param {string} type - Column type.
   * @param {*} value - Row value.
   * @returns {*} Cell value.
   */
  function toCell(type, value) {
    if (type === 'flag') return value === true;
    if (value === null || value === undefined || value === '') return '';
    if (type !== 'date') return value;
    const parts = String(value).split('-').map(Number);
    return new Date(parts[0], parts[1] - 1, parts[2]);
  }

  /**
   * @param {Object} spreadsheet - Spreadsheet-like (getSheetByName, insertSheet).
   * @param {string} tab - Tab name.
   * @param {Array<Column>} columns - Its columns, in the order a new tab gets them.
   * @param {function(Date): string} formatDate - Date to ISO date in the script's time zone.
   * @returns {{exists: function(): boolean, complete: function(): boolean, load: function({blanks: boolean}=): Array<Object>, save: function(Array<Object>): void,
   *   position: function(string): number}} Table; `complete` tells whether every column is there; `load` leaves out empty lines unless asked for `blanks` (then the first
   *   row is always line 2 of the tab); `position` is a column's place on the tab (from 1, 0 if missing).
   */
  function create(spreadsheet, tab, columns, formatDate) {
    let at = null;

    /** @returns {?Array<Array<*>>} Every cell of the tab; null without a tab or a header. */
    function read() {
      const sheet = spreadsheet.getSheetByName(tab);
      if (!sheet || sheet.getLastRow() < 1) return null;
      const cells = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
      at = {};
      columns.forEach(function (c) { at[c.key] = cells[0].indexOf(c.header); });
      const missing = columns.filter(function (c) { return at[c.key] === -1; }).map(function (c) { return c.header; });
      if (missing.length) {
        throw ns.Errors.create('DataError', 'The ' + tab + ' tab is missing the columns ' + missing.join(', ') + '; put the headers back');
      }
      return cells;
    }

    return {
      exists: function () { return Boolean(spreadsheet.getSheetByName(tab)); },
      complete: function () {
        const sheet = spreadsheet.getSheetByName(tab);
        if (!sheet || sheet.getLastRow() < 1) return false;
        const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        return columns.every(function (c) { return header.indexOf(c.header) !== -1; });
      },
      load: function (options) {
        const cells = read();
        if (!cells) return [];
        return cells.slice(1).filter(function (row) {
          return (options && options.blanks) || row.some(function (v) { return v !== '' && v !== false; });
        })
          .map(function (row) {
            const out = {};
            columns.forEach(function (c) { if (!c.shown) out[c.key] = fromCell(c.type, row[at[c.key]], formatDate); });
            return out;
          });
      },
      save: function (rows) {
        const current = read();
        const sheet = spreadsheet.getSheetByName(tab) || spreadsheet.insertSheet(tab);
        if (!current) {
          at = {};
          columns.forEach(function (c, i) { at[c.key] = i; });
        }
        const height = rows.length + 1;
        if (sheet.getMaxRows() < height) sheet.insertRowsAfter(sheet.getMaxRows(), height - sheet.getMaxRows());
        if (sheet.getMaxColumns() < columns.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), columns.length - sheet.getMaxColumns());
        const last = current ? current.length : 0;
        columns.forEach(function (c) {
          const cells = [[c.header]].concat(rows.map(function (r) { return [toCell(c.type, r[c.key])]; }));
          const range = sheet.getRange(1, at[c.key] + 1, height, 1);
          if (c.type === 'text') range.setNumberFormat('@');
          range.setValues(cells);
          if (last > height) sheet.getRange(height + 1, at[c.key] + 1, last - height, 1).clearContent();
        });
        sheet.setFrozenRows(1);
      },
      position: function (key) {
        if (!at) read();
        return at && at[key] !== undefined ? at[key] + 1 : 0;
      }
    };
  }

  ns.Table = { create: create };
})(globalThis.BankSync);
