/**
 * @fileoverview The category list: a group and a category per line, kept by the owner on the `Categories` tab.
 * Two of them have a job: `TRANSFER` (money between own accounts, never counted) and `NOT_ITEMISED` (a card bill or
 * card payment whose purchase is not known yet; counted as spending under "Not sorted").
 */
(function (ns) {
  const GROUPS = Object.freeze({
    INCOME: 'Income', ESSENTIALS: 'Essentials', WANTS: 'Wants', ONE_OFFS: 'One-offs',
    NOT_SORTED: 'Not sorted', NOT_COUNTED: 'Not counted'
  });
  const TRANSFER = 'Transfer';
  const NOT_ITEMISED = 'Not itemised';
  const CASHBACK_CATEGORY = 'Other income';

  /** What a new `Categories` tab starts with: [group, category]. */
  const DEFAULTS = Object.freeze([
    [GROUPS.INCOME, 'Salary'], [GROUPS.INCOME, 'Benefits'], [GROUPS.INCOME, CASHBACK_CATEGORY],
    [GROUPS.ESSENTIALS, 'Housing'], [GROUPS.ESSENTIALS, 'Groceries'], [GROUPS.ESSENTIALS, 'Children'],
    [GROUPS.ESSENTIALS, 'Health'], [GROUPS.ESSENTIALS, 'Home and bills'], [GROUPS.ESSENTIALS, 'Taxes'],
    [GROUPS.WANTS, 'Eating out'], [GROUPS.WANTS, 'Shopping'], [GROUPS.WANTS, 'Car and transport'],
    [GROUPS.WANTS, 'Travel'], [GROUPS.WANTS, 'Subscriptions'], [GROUPS.WANTS, "Kids' activities"],
    [GROUPS.WANTS, 'Gifts'], [GROUPS.WANTS, 'Other wants'],
    [GROUPS.ONE_OFFS, 'House purchase'], [GROUPS.ONE_OFFS, 'Large one-offs'],
    [GROUPS.NOT_SORTED, NOT_ITEMISED], [GROUPS.NOT_COUNTED, TRANSFER]
  ]);

  /**
   * Category by the type the bank or card gives a payment; used when nothing was learned about the merchant.
   * Types that say nothing about the purchase (MISCELLANEOUS, PAYMENT, ...) are left out on purpose.
   */
  const BY_BANK_TYPE = Object.freeze({
    MONTHLY_VISA_PAYMENT: NOT_ITEMISED, SPENDING_CASHBACK: CASHBACK_CATEGORY, INTEREST: CASHBACK_CATEGORY,
    CHARGE: 'Home and bills', NEW_CARD_COST: 'Home and bills', UTILITIES: 'Home and bills',
    RESTAURANTS: 'Eating out', RETAIL_STORES: 'Shopping', CLOTHING_STORES: 'Shopping', MAIL_OR_TELEPHONE_ORDER: 'Shopping',
    TRANSPORT: 'Car and transport', AUTOMOBILE: 'Car and transport', HOTELS: 'Travel', AIRLINES: 'Travel',
    ENTERTAINMENT: 'Other wants', MEMBERSHIPS: 'Subscriptions'
  });

  ns.Categories = {
    GROUPS: GROUPS, DEFAULTS: DEFAULTS, TRANSFER: TRANSFER, NOT_ITEMISED: NOT_ITEMISED, BY_BANK_TYPE: BY_BANK_TYPE
  };
})(globalThis.BankSync);
