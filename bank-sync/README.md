# Bank Sync

Google Sheet with the household's money. An Apps Script reads the banks (through
[Enable Banking](https://enablebanking.com)), [Trading 212](https://docs.trading212.com/api), the Pluxee lunch card and
CSV exports in a Drive folder (BIL, Avanza), and fills in the categories. Independent of the legacy `src/` project in this repo.

## The tabs

| Tab | What it is for | What you change |
|---|---|---|
| `Overview` | Income, essentials, wants, not sorted, left over and savings, per month and year; the money you can use today | Year, Month, sub-categories Show or Hide |
| `Transactions` | One line per transaction. Lines to sort are on top, a merchant's lines together | Type, Category, Sub-category, "Only this one" |
| `Accounts` | One line per account: balance, how far its transactions reach, what to do next | Include, Owner, Kind, typed balances |
| `Categories` | One line per type, category and sub-category | Add, rename or remove a line |
| `Investments` | Value of every investment and pension account, the Trading 212 holdings, and their value per day | Nothing |
| `Emergency Fund`, `Cash Flow Scenarios` | Your own planning, apart from the running totals. They read `Transactions` and `Accounts` | Their input cells |

*Bank Sync > Update now* reads everything; the daily update does the same every morning.

### How numbers are counted

- The types are fixed, because `Overview` counts by them: Income, Essentials, Wants/Pleasure, Savings, One-offs, Transfer and
  Not itemised. Categories and sub-categories are yours.
- Left over = income minus essentials, wants and not sorted. One-offs, such as buying a house, are shown apart.
- `Savings` is money put aside. It is shown under "Left over" and is not spending. Taking money back out is a transfer.
- `Transfer` is money between own accounts and never counts.
- A payment without a category counts as spending (under "Not sorted"); a receipt without one does not count as income.
- `Not itemised` is a card bill, or a Trading 212 card payment whose merchant only comes with the monthly report. It also
  counts under "Not sorted".
- The total under "Money today" is cash, investments and pension. Property and loans stay on `Accounts` only.
- A month counts in totals and averages once every included account's transactions reach its end (the earliest
  "Transactions up to" on `Accounts`). Later months are shown in grey.
- Interest, dividends and trades inside investment accounts are not on `Transactions`. Their value is on `Accounts`.

### How categories are filled in

There is no rule list. Your choices on `Transactions` are the memory (`src/core/categorise.js`). For each line, the first that applies:

1. your own choice on the line, which is never changed;
2. your latest choice for the same merchant;
3. a transfer between own accounts (by account number, holder name or the matching other side), as savings when earlier payments
   to that party were; or a card bill;
4. the category most earlier lines of the merchant have, then of its brand (first word);
5. the type the bank gives the payment, e.g. a restaurant.

Otherwise the category stays empty and the line is one to sort. Each dropdown only offers what fits the cell before it. Picking a
Category first fills in its Type; a new Type waits on its line until you pick the Category. Choosing a category fills the
merchant's other lines at once and a message says how many. Tick "Only this one" first to change a single line. Lines from before the upgrade follow only when they had
the label you replaced; choosing the old one again puts them back. Emptying a category lets the sheet decide again.

### Categories

A line added on `Categories` gets its row on `Overview` at once and appears in the dropdowns. A renamed line takes its transactions
along. `Overview` hides what has no amount in the chosen year, but not a category that was never used. A label still in use
keeps its row when its line is removed.

### Accounts

- A new account gets a line at the next update. A CSV account starts without an owner: type it.
- Banks and Trading 212 fill in the balance. For the others, type it; the date is set for you.
- Add a line for anything else you own or owe, such as a house or a loan (negative): tick Include, then name, kind and balance.
- Untick Include to leave an account out of `Overview`.

While an update runs, categories chosen on `Transactions` are kept, but changes on `Accounts` and `Categories` are put back with
a message, because the update writes those tabs itself.

The columns after the visible ones on `Transactions` and `Accounts` are hidden: the sync needs them. Columns are found by their
header, so they can be moved but not renamed.

## Upgrading to sub-categories (once)

1. Push this version (`clasp push` from `bank-sync/`) and reload the sheet.
2. *Bank Sync > Upgrade > 1. Add types and sub-categories*. It copies the whole file in your Drive, splits Category in three with
   the labels the lines had before, builds `Investments`, and points `Emergency Fund` and `Cash Flow Scenarios` at the new tabs.
   It asks for the link of the old "Financial Planning" sheet, which has the sub-categories of the older transactions.
3. Check the tabs, then *Upgrade > 2. Delete the old tabs*. It refuses while a kept tab still reads one of them.
4. Turn off the old Python categoriser on the Mac, which this version replaces:
   `launchctl bootout gui/$(id -u)/lu.niklas.categoriser; rm ~/Library/LaunchAgents/lu.niklas.categoriser.plist`.
   Its folder `~/categoriser` (with a Google key) can then be deleted.

Until step 2 is done, the daily update only reports that the upgrade is needed.

## Layout

```
bank-sync/
  .clasp.json     this project's script (run clasp from this folder)
  src/            pushed to Apps Script (rootDir)
  test/           Node unit tests, never pushed
```

`src/core` decides, `src/sheets` reads and writes the tabs, `src/providers` reads the sources, `src/lib/gas-*` and `src/entry` touch
Apps Script services. Everything else has no Apps Script dependencies and is
tested locally: `npm test` (Node 20+).

## One-time setup

1. `clasp login` (opens a browser). Enable the Apps Script API at
   https://script.google.com/home/usersettings.
2. From this folder: `clasp create --parentId <SHEET_ID> --title "Bank Sync" --rootDir src`
   to bind a script to the Sheet, then `clasp push`.
3. In the Apps Script editor, open Project Settings, then Script Properties,
   and add:
   - `EB_APP_ID`: your Enable Banking application ID
   - `EB_PRIVATE_KEY`: the full text of the downloaded `.pem` (PKCS#8,
     including the BEGIN/END lines)
   - `EB_REDIRECT_URL`: the redirect URL registered for the application

## Secrets

The application ID and private key, the Trading 212 API keys and secrets, and the Pluxee refresh tokens live only in
Script Properties. Never put
them in the repo, logs, sheets or chat. `.gitignore` excludes `*.pem`, `*.key`,
`.env`, `client_secret*.json` and `.clasprc.json`. Tests and docs use fake data.

## Workflow

Feature branch per module, small PRs, conventional commits, never push to main.

## Connecting a bank

1. `clasp push`, then `clasp deploy` once. The web app runs as you and is
   accessible only by you. Its redirect URL is
   `https://script.google.com/macros/s/<DEPLOYMENT_ID>/exec`.
   After later code changes, redeploy to the *same* deployment with
   `clasp deploy -i <DEPLOYMENT_ID>`, otherwise `/exec` keeps serving the old version.
2. In the Enable Banking Control Panel, set the application's redirect URL to
   that `/exec` URL.
3. Add the three Script Properties (see above). `EB_REDIRECT_URL` must equal the URL from step 2.
4. Reload the Sheet. In **Bank Sync > Setup**: *Show status*, then *Connect a bank...*:
   type a country code, then part of the bank name (the list comes live from Enable
   Banking), then a short name for whose login it is (e.g. `niklas`). Open the link and
   log in; the redirect lands on the web app, which stores the connection and shows the
   consent expiry. If Enable Banking has not enabled that bank for your application, you
   get a message to link it in the Enable Banking Control Panel first; nothing is saved
   until the bank grants at least one account.
5. *Update now* reads every connected login. A login that is not connected or whose consent lapsed is reported and skipped; the
   others still run. Another bank, or another person at the same bank, is one more *Connect a bank...*; nothing in the code changes.

First run from the editor (e.g. `onOpen`) once so Google can ask you to grant the scopes.

## Account numbers (`MASK_ACCOUNT_NUMBERS`)

`MASK_ACCOUNT_NUMBERS` in `src/core/config.js` decides whether account, card and reference numbers are stored in full (`false`, the
default) or cut to their last four characters. With it on, transfers are no longer recognised by account number. Changing it changes
no transaction id. Error messages and logs are always scrubbed.

## Euros

Amounts in other currencies are converted with ECB reference rates from [Frankfurter](https://frankfurter.dev): a transaction at the
rate of its booking date (weekends and holidays: the business day before), a balance at the latest rate. Each transaction stores the
rate it was converted at and is only converted again when its amount, currency or date changes. A line dated today waits for today's
rate (published around 16:00).

## Daily sync and consent warnings

*Bank Sync > Setup > Turn daily update on* creates one time-driven trigger that runs *Update now* every day
between 06:00 and 07:00 (Europe/Brussels, the same time as Luxembourg), and one monthly trigger that requests the
Trading 212 report (see "Trading 212 report export"); *Turn daily update off* removes both. Enabling twice never
creates a second trigger (duplicates are removed); enabling again adds the monthly trigger to a daily sync turned on
before it existed. The triggers run as the account that enabled them.

- The triggered run is the same update as the menu item, under the same script lock. If it ends at
  the time budget (or the lock is busy because you are syncing by hand), it schedules one follow-up
  run 5 minutes later, which continues from where it stopped; at most 3 follow-ups per day.
- Every run (daily, follow-up or from the menu) records its outcome, counts only, in the
  `BS_LAST_RUN` Script Property. *Show status* shows whether the daily sync is on and the last run
  (OK or FAILED, per-connection counts, EUR conversion, warnings sent). A run that fails as a whole
  is also rethrown, so Apps Script sends its own failure email.
- **Consent warnings**: after each daily run, a connection whose consent lapses in 30, 14, 7 or 1 days
  (`CONSENT.WARN_DAYS`), or has lapsed, gets one email per threshold to the account the script runs as
  (the address is read at run time and never stored). Reaching several thresholds at once sends one
  email. What was sent is kept in `BS_CONSENT_WARNED_<connection>` together with the expiry date, so
  renewing the consent starts afresh. The email names the connection, the date and how to renew
  (*Connect a bank...* with the same country, bank and holder); no balances, amounts, counterparties
  or account numbers. The holder in it is the short label typed when connecting (needed to renew the
  same connection), not the bank's account-holder name, and the email goes only to the script's own
  account. Warnings are only sent by the daily sync, also when that run's sync fails; one connection
  failing (e.g. a mail error) never stops the others' warnings.
- *Show status* marks consents within 30 days with "renew soon" and lapsed ones with "LAPSED".

New OAuth scopes (re-authorize after the push; the first menu click asks):
`script.scriptapp` (create and delete triggers), `script.send_mail` (MailApp) and
`userinfo.email` (`Session.getEffectiveUser().getEmail()`, the warning recipient).

## Trading 212

Each Trading 212 account (yours, your partner's, an ISA) is one connection, read with its own API key
over the [public API](https://docs.trading212.com/api) (live, v0). There is no login flow: the key is
pasted in Script Properties and *Update now* picks it up.

1. In the Trading 212 app (Invest or Stocks ISA account): **Settings > API (Beta)**, create a key.
   Give it only these permissions: `account`, `portfolio`, `history:transactions`,
   `history:dividends`, and the general **History** permission for the monthly report (see "Trading 212 report
   export"; the API docs name no permission for it, History is the likely one). Nothing that places or cancels orders. Leave the IP restriction off (Apps
   Script's addresses change). Each person creates their own key while logged in to their own account.
2. In the Apps Script editor, **Project Settings > Script Properties**, add one pair per account,
   with the holder in upper case:
   - `T212_API_KEY_<HOLDER>`: the API key, e.g. `T212_API_KEY_NIKLAS`
   - `T212_API_SECRET_<HOLDER>`: the API secret, e.g. `T212_API_SECRET_NIKLAS`

   A second account of the same person gets its own suffix, e.g. `T212_API_KEY_NIKLAS_ISA`
   (connection `trading212-niklas-isa`).
3. *Show status* lists each pair as `set`/`MISSING` (never the values), and for each complete pair how
   far the history backfill is. *Update now* (and the daily sync) includes every complete pair. Both the
   key and the secret are needed: with only one, the connection shows as "not connected". Don't
   keep placeholder values for someone who has no key yet; add their pair when they have one.

What it writes: two lines on `Accounts` (cash and investments, from Trading 212's own total) and the card payments, cashback and bank
transfers on `Transactions`. Each run reads from the latest booked date minus 7 days, and **backfills the full history once**, up to 40
older pages per run, continuing where the last run stopped (Script Property `T212_HISTORY_<HOLDER>`; delete it to backfill again).

Notes:

- The API shows a card payment only as a `WITHDRAW` and cashback as a `DEPOSIT`, without the merchant. Until the monthly report names
  them (see "Trading 212 report export") they are `Not itemised`.
- Rate limits are per Trading 212 account, whatever the key: summary 1 per 5 s, positions 1 per s,
  history 20 per minute. A sync makes about four calls per account. On HTTP 429 the call waits until
  the `x-ratelimit-reset` time (at most 65 s and never past the run's time budget), then retries.
  Other tools using the same account (e.g. the old portfolio sheet) share the limit.
- All amounts come in the account's primary currency; multi-currency accounts are not supported by
  the API. Only Invest and Stocks ISA accounts have API access.
- No new OAuth scope: `script.external_request` already covers the calls.

## Trading 212 report export

The card details come only from Trading 212's CSV report (the API has no card endpoint). Instead of exporting it
from the app by hand, Bank Sync asks the API for it (`POST /equity/history/exports`), waits until Trading 212 has
built it, and saves it to an exports folder in your Drive; the CSV import then applies it like a report you
uploaded yourself (see "CSV import").

1. Create (or pick) a Drive folder for the reports, e.g. "Trading212 exports", and copy its id from the URL.
2. In **Script Properties** add `CSV_FOLDER_T212_<HOLDER>` = the folder id, with the same holder as the key
   (`CSV_FOLDER_T212_NIKLAS` for `T212_API_KEY_NIKLAS`). The name starts with `CSV_FOLDER_` on purpose: the
   folder is also a CSV folder (connection `csv-t212-niklas`), so every *Update now* and the daily update
   read the saved reports.
3. *Turn daily update on* (again, if it was on before) also turns on a monthly trigger: on day 1 between 05:00 and
   06:00 a report is requested per key with its secret and an exports folder; 5 minutes later a one-off trigger
   checks the list of reports and, once the report is finished, saves it as
   `trading212-report-<holder>-<from>-to-<to>.csv`. While it is still being built, it checks again every 5 minutes,
   at most 6 times; a report that is not ready by then stays pending until the next request. The daily sync (06:00
   to 07:00) then applies it. *Turn daily update off* turns the monthly report off too.
4. *Bank Sync > Setup > Request Trading 212 report* does the same now (it replaces a report still pending); after about 5
   minutes run *Update now* to apply it.

- Period: Trading 212 builds a report for at most one year (a longer period is refused with HTTP 400), so the history
  comes one year at a time. The first report starts at the oldest Trading 212 row on `Transactions` (all of it once *Show
  status* says the Trading 212 history is complete); as soon as a report is saved and ends before today, the next year
  is requested in the same run, so the whole history arrives within about ten minutes per year, and names every
  `WITHDRAW` and `DEPOSIT` still without a merchant. If that request fails (e.g. a rate limit), each check
  retries it, at most 6 times; then *Show status* says the older history stopped and *Request Trading 212 report*
  continues it. Each report
  starts 7 days before the last one ended, so a missed month is caught up and the overlap changes nothing (same ids).
  The report includes cash transactions, interest and dividends, not orders (they are not imported).
- The state per key is in `T212_EXPORT_<HOLDER>` (report id, period, checks, the last saved file and the last error;
  dates only, never the download link). Delete it to start again from the full history. *Show status* shows per key
  whether the exports folder is set, the last saved report, a pending one and the last error, and whether the monthly
  report is on.
- The download link is fetched without your key unless it points to a trading212.com address, so the key never goes
  to the storage service that hosts the file. Redirects are followed one hop at a time with the same rule (at most 3).
- Rate limits (per account): a request 1 per 30 s, the reports list 1 per minute. Requests and checks take the same
  lock as *Update now*: a request while a sync runs says so (try again in a minute); a check that finds it busy just
  runs again 5 minutes later. A failed request never drops the check of a report still pending.
- Reports already saved stay in the folder; files are never changed or deleted. The API's report has more columns than
  the app's export (instrument, shares, price, withholding tax, ATM fee); only the ones in "CSV import" are used. Its
  dividend rows have no `ID` and are skipped (dividends come from the API). If a report ever had other columns, the
  CSV import would skip it and name it in *Show status*.

## Pluxee meal-voucher card

The Pluxee Luxembourg lunch card (formerly Sodexo) is read through the Pluxee consumer API
(`api.pluxee.app`), signing in the way the Pluxee mobile app does. Pluxee offers no public API and the card is
not a bank account, so no open-banking provider serves it; this is unofficial and may break when Pluxee changes
its login or API. Read only.

Signing in takes a captcha and an emailed code, so a script cannot sign in. Instead you sign in once in a
browser and hand Bank Sync the **refresh token** the sign-in produces; each sync uses it to get a fresh access
token from PluxeeConnect and saves the new refresh token PluxeeConnect hands back. The sign-in uses the mobile
app's OAuth client, which (unlike the portal's web login) is granted long-lived refresh tokens, so you should
rarely need to sign in again. How long one lives without a new sign-in is still being confirmed (see the roadmap).

1. The card id (e.g. `LUX000...`) is in the app's **Settings > Debug** screen as `CardIDs`, or in the portal's
   card URL. In the Apps Script editor, **Project Settings > Script Properties**, add it once per card, holder in
   upper case: `PLUXEE_CARD_<HOLDER>`, e.g. `PLUXEE_CARD_NIKLAS`.
2. Reload the Sheet. In the **Bank Sync > Setup** menu, **Connect Pluxee...**: type the holder name (e.g. `niklas`), then
   open the link it shows and sign in. Your browser will try to open an address starting
   `app.pluxee.consumers.eva://` and fail to — that is expected. Copy that whole address from the address bar.
3. **Bank Sync > Setup > Finish Pluxee connection...**: paste that address. Bank Sync exchanges it for the refresh token
   and stores it in `PLUXEE_REFRESH_TOKEN_<HOLDER>` for you (never shown). The sign-in link lasts ~30 minutes.
4. *Show status* lists both properties as `set`/`MISSING` (never the values). *Update now* (and the daily sync)
   includes every complete pair as connection `pluxee-<holder>`; its card starts with the holder as owner.

What it writes:

- The card is one account (`bank` Pluxee, `accountName` the product, e.g. "Pluxee Lunch", `ibanMasked` the card's
  masked number as Pluxee shows it). No balances yet.
- `Transactions`: every approved payment (negative) and top-up (positive) of the card, `counterparty` the merchant
  (`Pluxee` for top-ups), `description` Pluxee's kind (`Purchase`, `Reloading`, often blank), `category` Pluxee's code
  (`PAYMENT`, `LOAD`), `classification` = `card`.
  Declined payments are left out; a status other than approved is stored as pending. Amounts are in EUR.
- Each sync reads the latest 99 transactions (what the portal asks for; the response has no paging) and stores all of
  them, not only the 90-day first-run lookback other accounts use. On a lunch card that is over a year of history:
  the first sync loads it, and later syncs find those rows unchanged and add only new ones. Anything older than the
  99 rows is not available.
- The API also wants the portal's subscription key, a fixed value in the portal's script that every visitor's browser
  sends. Each sync reads it from `consumers.pluxee.lu`, once per Pluxee connection (nothing to set up, nothing stored); if Pluxee changes its
  portal so it cannot be found, the sync says so for that connection without using up the refresh token.
- When PluxeeConnect refuses the refresh token, the sync reports "Pluxee login has expired" for that connection
  (the others still run): run **Connect Pluxee** and **Finish Pluxee connection** again (step 2-3). Each sync reads
  the latest 99 transactions, so nothing is lost between sign-ins even if they are weeks apart.

## CSV import

Banks that Enable Banking does not cover are imported from their CSV exports. You drop the files in a
Google Drive folder; *Bank Sync > Update now* (and the daily update) reads every `.csv` file in it.
**One folder holds everyone's exports** (your own, shared and your partner's accounts, from any supported bank):
whose an account is comes from the Owner column on `Accounts`, not from the folder.

1. Create one Drive folder, e.g. "Bank Sync imports". Copy its id from the URL
   (`https://drive.google.com/drive/folders/<id>`).
2. In **Project Settings > Script Properties** add `CSV_FOLDER_<NAME>` = the folder id, once, e.g.
   `CSV_FOLDER_NIKLAS` (connection `csv-niklas`; the name only labels the folder, not the owner of its accounts).
   The id is not a secret, but keep the folder private. More `CSV_FOLDER_<NAME>` folders still work, but are not
   needed for another person.
3. Export from the bank and upload the file as it is. If Drive is set to convert uploads to Google
   formats, turn that off (**Drive settings > Convert uploads**): a converted file is a Sheet, not a CSV,
   and is ignored. Don't edit exports in a spreadsheet app and save them again; that can change
   separators and number formats.
4. *Update now*, or wait for the next daily update. *Show status* shows per folder when it was last read
   and, per source, how many files and transactions it found and their date range, plus any file it
   skipped and why.
5. The first import of an account adds it to `Accounts` without an owner. Type it there.

Supported exports:

- **BIL** (BILnet, "List of account movements", one account per file): `;`-separated, a few title lines
  and the account line (IBAN and product) above the header `Date;Value date;Name;Message;Amount`; dates
  `DD/MM/YYYY`; amounts signed (money out negative) with `.` as decimal mark and `,` between thousands
  (`8,828.03`, `-1,500`). Spreadsheet apps that open the file as comma-separated split those amounts
  across two columns; the import reads the raw text, so they are read correctly. UTF-8, else Windows-1252.
  The file has no currency column; BIL accounts are EUR. The `Message` is split on BIL's own labels
  (`Remittance Info`, `Beneficiary`, `Beneficiary account`, `At`, `By order of`, `Paying bank`, `End-to-end
  Identification`, `Payment initiation reference`), never on any colon, and in the order BIL writes them, so
  text such as "DATE CISS: 19.08.2026", or even "At:" typed by the payer, inside a remittance stays in it:
  - `description`: the remittance text (e.g. "Rent for August"); card payments keep the whole message;
  - `counterparty`: the beneficiary, the payer (`By order of`) or the card merchant;
  - `category`: the kind of movement as a code: `STANDING_ORDER`, `INSTANT_PAYMENT`, `CREDIT`, `CARD_PAYMENT`, ...;
  - `counterpartyAccount` and `reference` (end-to-end id, else the payment reference).
- **Trading 212 report** (exported from the Trading 212 app's history, any period, CSV): adds details to rows
  that *Update now* already reads from the Trading 212 API, matched on the report's `ID` (the API's reference). It
  never adds rows. Each report row gives its API row a `category`: the merchant category for card payments
  (e.g. `SERVICE_PROVIDERS`), else the action as a code (`CARD_DEBIT`, `SPENDING_CASHBACK`, `DEPOSIT`, ...), so
  a card payment is told apart from a withdrawal and cashback from a deposit; and a `counterparty`: the
  merchant name, else the notes (e.g. `Bank Transfer`). Only empty fields are filled: what the API gave (e.g. a
  dividend's instrument) is kept. Orders are not imported, so their report rows change nothing. A report row
  whose API row is not there yet is applied on a later sync. Each row also gets a `classification`: `card` (a merchant, a
  card action such as `CARD_DEBIT`, `CARD_CREDIT` or `CARD_ATM_WITHDRAWAL`, `SPENDING_CASHBACK`, or `NEW_CARD_COST`, the
  card's fee), `transfer` (`Deposit`, `Withdrawal`: money moved to or
  from a bank account) or `investment` (everything else); it decides whether the row is on `Transactions` (`Accounts.keeps`). Unlike
  the other details, the report's classification replaces a stored one, so a changed rule applies to rows already
  stored. Comma-separated, UTF-8, times in UTC. It can be fetched for you every month (see "Trading 212 report
  export").
- **Avanza** (every account in one file): on the Avanza **website** (the app has no export), *Min ekonomi >
  Transaktioner*, pick the period ("Sedan start" for the whole history, or any shorter one), then *Exportera
  transaktioner*. Upload the file as it is. UTF-8, `;`-separated, header
  `Datum;Konto;Typ av transaktion;Värdepapper/beskrivning;Antal;Kurs;Belopp;Transaktionsvaluta;Courtage;Valutakurs;Instrumentvaluta;ISIN;Resultat`
  (an older export calls the fee column `Courtage (SEK)`; only the columns every version has are required),
  dates `YYYY-MM-DD`, decimal comma and no thousands separator, empty cells blank. The export gives the account
  its line on `Accounts` and shows how far it reaches. Its movements (trades, dividends, taxes) are not on `Transactions`; type the
  account's value on `Accounts`.

- The `accountId` is the source plus a hash of the account number (`bil-1a2b3c4d`). Avanza's export has no
  account number, so its `accountId` is `avanza-` plus a hash of the account's name (`Konto`). **Renaming an account
  in Avanza changes its `accountId`**: the next import adds that account's rows again under the new id, and the old
  line stays on `Accounts`. Either rename it back, or delete the old line (and the old exports from the folder). A mapping from the new name to the old one could be
  added if this ever happens; it would keep the old ids with no data migration.

Re-importing is safe. Without a bank id, a row's id is its date, a hash of its identifying columns and a
counter for identical rows on the same day, so the same file, or a file overlapping an earlier one, gives
0 added and 0 updated; files can stay in the folder. Rows read from two overlapping files count once. A
row the bank later changes (a different text for the same movement) would come in as a new row; delete
the old one by hand if that ever happens. A file whose header matches no known export, or with a row that
cannot be read (e.g. an amount that is not a number), is skipped as a whole and named in *Show status*;
the other files still import. Nothing is guessed: a new bank needs its export layout added to
`src/providers/csv/csv-formats.js`.

OAuth scope: `drive`, to list the folders, read the files you uploaded and save the Trading 212 reports into the
exports folder you created. Google offers no scope for one folder, and `drive.file` only covers files the script
created or you picked through a Google file picker, so it can neither see a folder you fill by hand nor add a file
to one (`Folder.createFile` needs `drive`). `drive` lets the script read **and change** all of your Drive. The code
only opens the folders named in `CSV_FOLDER_<HOLDER>` (`lib/gas-adapters.js` `driveFolder` is the one place that
calls DriveApp), only adds new report files, and never changes, moves or deletes a file. The import chose a Drive
folder on purpose (2026-10-25) over pasting into a tab (no scope, but Sheets re-parses numbers and dates) and an
upload dialog (no scope, one manual step per file), so new files are picked up by the daily sync; `drive.readonly`
replaced by `drive` (2026-10-30) so the reports can be saved to the owner's own folder. Re-authorize after the push
(the daily sync fails until you do).
