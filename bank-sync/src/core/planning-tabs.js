/**
 * @fileoverview Moves the owner's own planning tabs (`Emergency Fund`, `Cash Flow Scenarios`) from the old calculation
 * tabs to `Transactions` and `Accounts`. Pure: formulas in, formulas out. Only the references to old tabs change; the
 * layout, the inputs and every other formula stay. Remove with `core/upgrade.js`.
 */
(function (ns) {
  const G = ns.Categories.TYPES;
  const MONTHS = 12;
  /** Labels and notes that named something old. */
  const TEXTS = Object.freeze({
    'Trading 212 cash': 'Trading 212 EUR',
    'Revolut EUR': 'Revolut Current account EUR',
    'Revolut SEK': 'Revolut Current account SEK',
    'Avg monthly total spend (essentials + wants)': 'Avg monthly total spend (essentials + wants + card bills)',
    'From Dashboard cash total': 'Cash on the Accounts tab',
    'Ties baseline to Dashboard totals (should be ~€0)': 'Other categories, and card bills not itemised yet'
  });

  /**
   * @param {function(string): string} T - Open range of a `Transactions` column by key.
   * @param {function(string): string} A - Open range of an `Accounts` column by key.
   * @returns {function(string): string} Turns a cell's formula or text into the new one.
   */
  function translator(T, A) {
    const upTo = 'MINIFS(' + A('upTo') + ',' + A('include') + ',TRUE,' + A('tracked') + ',TRUE)';
    /** Last day of the last complete month, and of the first of the period. */
    const end = 'EOMONTH(' + upTo + '+1,-1)';
    const start = 'EOMONTH(' + end + ',' + (1 - MONTHS) + ')';
    const key = function (date) { return '(YEAR(' + date + ')*100+MONTH(' + date + '))'; };
    const period = T('month') + ',">="&' + key(start) + ',' + T('month') + ',"<="&' + key(end) + ',' + T('counts') + ',TRUE';
    const average = function (type) {
      return '(' + (type === G.INCOME ? '' : '-') + 'SUMIFS(' + T('amountEur') + ',' + T('type') + ',"' + type + '",' + T('cat') + ',"<>",' + period + ')/' + MONTHS + ')';
    };
    const noCategory = '(-SUMPRODUCT((' + T('cat') + '="")*(' + T('month') + '>=' + key(start) + ')*(' + T('month') + '<=' + key(end) + ')*(' +
      T('counts') + '=TRUE)*(' + T('amountEur') + '<0)*' + T('amountEur') + ')/' + MONTHS + ')';
    const wants = '(' + average(G.WANTS) + '+' + average(G.NOT_ITEMISED) + '+' + noCategory + ')';
    const cash = 'SUMIFS(' + A('balance') + ',' + A('kind') + ',"Cash",' + A('include') + ',TRUE)';
    const periodText = 'TEXT(' + start + ',"mmm yyyy")&" – "&TEXT(' + end + ',"mmm yyyy")';
    const plain = [
      ['AVERAGE(dash_calc!$AL$2:$AL$13)', average(G.INCOME)],
      ['AVERAGE(dash_calc!$AM$2:$AM$13)', average(G.ESSENTIALS)],
      ['AVERAGE(dash_calc!$AN$2:$AN$13)', wants],
      ['AVERAGE(dash_calc!$AO$2:$AO$13)', '(' + average(G.ESSENTIALS) + '+' + wants + ')'],
      ['dash_calc!$AQ$15', average(G.SAVINGS)],
      ['dash_calc!$AL$16', String(MONTHS)],
      ['dash_calc!$AL$15', periodText],
      ['dash_calc!$N$7', cash],
      ['DATEVALUE(dash_calc!E2)', 'MAX(' + A('balanceDate') + ')'],
      ['dash_calc!$A$2:$A$19', A('name')],
      ['dash_calc!$C$2:$C$19', A('kind')],
      ['dash_calc!$D$2:$D$19', A('balance')],
      ['; months not yet fully synced (no income) are skipped', '; a month counts once every account is read to its end']
    ];
    return function (cell) {
      if (typeof cell !== 'string') return cell;
      if (cell.charAt(0) !== '=') return (TEXTS[cell] || cell).replace('manual_balances', 'Accounts');
      const byCategory = /^=IFERROR\(SUM\(FILTER\(spend_history!.*=\$C(\d+).*\)\/dash_calc!\$AL\$16$/.exec(cell);
      if (byCategory) {
        const row = byCategory[1];
        return '=IF($C' + row + '="' + G.INCOME + '",1,-1)*SUMIFS(' + T('amountEur') + ',' + T('type') + ',$C' + row + ',' + T('cat') + ',$B' + row + ',' + period + ')/' + MONTHS;
      }
      // An account without a balance has no date: 1/(1/0) is an error, which the cell's own IFERROR shows as "–".
      const dated = cell.replace(/DATEVALUE\((INDEX\()dash_calc!\$E\$2:\$E\$19,(MATCH\([^()]*\))\)\)/g, '1/(1/$1' + A('balanceDate').replace(/\$/g, '$$$$') + ',$2))');
      return plain.reduce(function (text, p) { return text.split(p[0]).join(p[1]); }, dated);
    };
  }

  /**
   * @param {string} formula - Cell formula.
   * @param {Array<string>} tabs - Tab names.
   * @returns {boolean} Whether it reads one of them.
   */
  function reads(formula, tabs) {
    return tabs.some(function (t) { return formula.indexOf(t + '!') !== -1 || formula.indexOf('\'' + t + '\'!') !== -1; });
  }

  ns.PlanningTabs = { translator: translator, reads: reads };
})(globalThis.BankSync);
