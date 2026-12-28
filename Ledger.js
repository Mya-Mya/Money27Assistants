
const LEDGER_COLUMNS = ["Date", "Amount", "Detail", "From", "To", "Tag", "BankMemo"];

/**
 * @typedef {object} Transaction
 * @property {string} date
 * @property {number} amount
 * @property {string} detail
 * @property {string} from
 * @property {string} to
 * @property {string} tag
 * @property {string} bankMemo
 */

/**
 * Add transactions to LedgerTable without any duplicate check.
 * @param {Transaction[]} transactions
 */
function appendLedgerTransactions(transactions) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const timeZone = spreadsheet.getSpreadsheetTimeZone();
    const sheet = getLedgerSheet(spreadsheet);
    writeLedgerTransactions(sheet, timeZone, transactions);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Add transactions to LedgerTable, skipping any that are already there.
 * A transaction is a duplicate when its date, amount and BankMemo all match an existing row.
 * Detail, From, To and Tag are not compared, because they can be edited by hand.
 * @param {Transaction[]} transactions
 * @returns {{added: number, skipped: number}}
 */
function appendNewLedgerTransactions(transactions) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const timeZone = spreadsheet.getSpreadsheetTimeZone();
    const sheet = getLedgerSheet(spreadsheet);

    const lastRow = sheet.getLastRow();
    const existing = lastRow > 1
      ? sheet.getRange(2, 1, lastRow - 1, LEDGER_COLUMNS.length).getValues()
      : [];
    const keys = new Set(existing.map((row) => ledgerKey(row[0], row[1], row[6], timeZone)));

    const fresh = [];
    transactions.forEach((transaction) => {
      const key = ledgerKey(transaction.date, transaction.amount, transaction.bankMemo, timeZone);
      if (keys.has(key)) return;
      keys.add(key);
      fresh.push(transaction);
    });

    writeLedgerTransactions(sheet, timeZone, fresh);
    SpreadsheetApp.flush();
    return { added: fresh.length, skipped: transactions.length - fresh.length };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Put transactions at the top of LedgerTable (row 2 onward) and sort the table by date, newest first.
 * The caller must hold the script lock.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string} timeZone
 * @param {Transaction[]} transactions
 */
function writeLedgerTransactions(sheet, timeZone, transactions) {
  if (!transactions.length) return;

  sheet.insertRowsAfter(1, transactions.length);
  const values = transactions.map((transaction) => transactionToSheetValues(transaction, timeZone)[0]);
  const body = sheet.getRange(2, 1, values.length, LEDGER_COLUMNS.length);
  body.clearFormat().clearDataValidations().setValues(values);
  sheet.getRange(2, 1, values.length, 1).setNumberFormat("yy.mm.dd");
  sheet.getRange(2, 2, values.length, 1).setNumberFormat("#,##0");

  sheet
    .getRange(2, 1, sheet.getLastRow() - 1, LEDGER_COLUMNS.length)
    .sort({ column: 1, ascending: false });
}

/**
 * Key used to recognise a transaction that is already in LedgerTable.
 * @param {Date|string|number} date a Date from the sheet, or a yyyy.MM.dd / yyyymmdd string
 * @param {number|string} amount
 * @param {string} bankMemo
 * @param {string} timeZone
 * @returns {string}
 */
function ledgerKey(date, amount, bankMemo, timeZone) {
  return [toDayString(date, timeZone), Number(amount), String(bankMemo ?? "").trim()].join("|");
}

// Returns yyyymmdd. Accepts a Date, or a string of digits (yymmdd, yyyymmdd, or yy.MM.dd / yyyy.MM.dd).
function toDayString(value, timeZone) {
  if (value instanceof Date) return Utilities.formatDate(value, timeZone, "yyyyMMdd");
  const digits = String(value).replace(/\D/g, "");
  return digits.length === 6 ? `20${digits}` : digits;
}

/**
 *
 * @param {GoogleAppsScript.Spreadsheet.SpreadsheetApp} spreadsheet
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getLedgerSheet(spreadsheet) {
  const LEDGER_SHEET_NAME = "LedgerTable";
  let sheet = spreadsheet.getSheetByName(LEDGER_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(LEDGER_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, LEDGER_COLUMNS.length).setValues([LEDGER_COLUMNS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  const header = sheet.getRange(1, 1, 1, LEDGER_COLUMNS.length).getValues()[0];
  if (header.join() !== LEDGER_COLUMNS.join()) {
    throw new Error(`${LEDGER_SHEET_NAME} の見出し行が想定と異なります: ${header.join(", ")}`);
  }
  return sheet;
}

/**
 *
 * @param {Transaction} transaction
 * @param {string} timeZone
 * @returns {any[][]}
 */
function transactionToSheetValues(transaction, timeZone) {
  const { date, amount, detail, from, to, tag, bankMemo } = transaction;
  if (!/^\d{2}\.\d{2}\.\d{2}$/.test(date)) throw new Error(`Invalid date format: got ${date}`);
  if (!from || !to) throw new Error(`from and to needs values.`);
  return [[Utilities.parseDate(date, timeZone, "yy.MM.dd"), amount, asText(detail), asText(from), asText(to), asText(tag), bankMemo]];
}


// Prevent user input from being evaluated as a formula.
function asText(value) {
  return /^[=+\-@']/.test(value) ? `'${value}` : value;
}
