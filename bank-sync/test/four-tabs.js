// The four tabs on an in-memory spreadsheet, wired like `Container.tabs`.
const BS = require('./load.js');
const { fakeSheetBook } = require('./fake-sheet.js');

const iso = (d) => new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);

function fourTabs(book = fakeSheetBook(), exclusive = (action) => action()) {
  const accountsTab = BS.SmallTabs.accounts(book, iso);
  const accounts = BS.Accounts.create(accountsTab);
  const store = BS.TransactionsTab.create(book, iso, () => BS.Accounts.counts(accounts.rows()), exclusive);
  return { book, accountsTab, accounts, store, categoriesTab: BS.SmallTabs.categories(book) };
}

module.exports = { fourTabs, iso };
