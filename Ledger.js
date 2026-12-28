
const LEDGER_COLUMNS = ["Date", "Amount", "Detail", "From", "To", "Tag", "BankMemo"];

/**
 * @typedef {object} Transaction
 * @property {Date} date
 * @property {number} amount
 * @property {string} detail
 * @property {string} from
 * @property {string} to
 * @property {string} tag
 * @property {string} bankMemo
 */

/**
 * Run fn with the script lock held. Flushes the spreadsheet afterwards.
 * @template T
 * @param {(sheet: GoogleAppsScript.Spreadsheet.Sheet, timeZone: string) => T} fn
 * @returns {T}
 */
function withLedgerLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const result = fn(getLedgerSheet(spreadsheet), spreadsheet.getSpreadsheetTimeZone());
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Add transactions to LedgerTable without any duplicate check.
 * @param {Transaction[]} transactions
 */
function appendLedgerTransactions(transactions) {
  withLedgerLock((sheet) => writeLedgerTransactions(sheet, transactions));
}

/**
 * Add transactions to LedgerTable, skipping any that are already there.
 * A transaction is a duplicate when its date, amount and BankMemo all match an existing row.
 * Detail, From, To and Tag are not compared, because they can be edited by hand.
 * @param {Transaction[]} transactions
 * @returns {{added: number, skipped: number}}
 */
function appendNewLedgerTransactions(transactions) {
  return withLedgerLock((sheet, timeZone) => {
    const keys = new Set(
      readLedgerRows(sheet).map((row) => ledgerKey(row.date, row.amount, row.bankMemo, timeZone)),
    );

    const fresh = [];
    transactions.forEach((transaction) => {
      const key = ledgerKey(transaction.date, transaction.amount, transaction.bankMemo, timeZone);
      if (keys.has(key)) return;
      keys.add(key);
      fresh.push(transaction);
    });

    writeLedgerTransactions(sheet, fresh);
    return { added: fresh.length, skipped: transactions.length - fresh.length };
  });
}

/**
 * Put transactions at the top of LedgerTable (row 2 onward) and sort the table by date, newest first.
 * The caller must hold the script lock.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Transaction[]} transactions
 */
function writeLedgerTransactions(sheet, transactions) {
  if (!transactions.length) return;

  sheet.insertRowsAfter(1, transactions.length);
  const values = transactions.map((transaction) => transactionToSheetValues(transaction)[0]);
  const body = sheet.getRange(2, 1, values.length, LEDGER_COLUMNS.length);
  body.clearFormat().clearDataValidations().setValues(values);
  sheet.getRange(2, 1, values.length, 1).setNumberFormat("yy.mm.dd");
  sheet.getRange(2, 2, values.length, 1).setNumberFormat("#,##0");

  sortLedgerByDate(sheet);
}

/**
 * Sort the rows below the header by date, newest first.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function sortLedgerByDate(sheet) {
  if (sheet.getLastRow() < 2) return;
  sheet
    .getRange(2, 1, sheet.getLastRow() - 1, LEDGER_COLUMNS.length)
    .sort({ column: 1, ascending: false });
}

/**
 * Read the rows below the header. The row at index i is on sheet row i + 2.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {Transaction[]} in sheet order
 */
function readLedgerRows(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, LEDGER_COLUMNS.length).getValues()
    .map(([date, amount, detail, from, to, tag, bankMemo]) => ({
      date,
      amount: Number(amount),
      detail: String(detail),
      from: String(from),
      to: String(to),
      tag: String(tag),
      bankMemo: String(bankMemo).trim(),
    }));
}

/**
 * Key used to recognise a transaction that is already in LedgerTable.
 * @param {Date|*} date the Date of a row; a blank or text cell is compared as it is
 * @param {number|string} amount
 * @param {string} bankMemo
 * @param {string} timeZone
 * @returns {string}
 */
function ledgerKey(date, amount, bankMemo, timeZone) {
  return [toDayString(date, timeZone), Number(amount), String(bankMemo ?? "").trim()].join("|");
}

// Returns yyyyMMdd for a Date. Any other cell value is returned as text.
function toDayString(value, timeZone) {
  if (value instanceof Date) return Utilities.formatDate(value, timeZone, "yyyyMMdd");
  return String(value);
}

/**
 * Convert the yy.MM.dd text that the page sends into a Date at midnight in the spreadsheet's time zone.
 * @param {string} text
 * @param {string} timeZone
 * @returns {Date}
 */
function parseDisplayDate(text, timeZone) {
  if (!/^\d{2}\.\d{2}\.\d{2}$/.test(text)) throw new Error(`Invalid date format: got ${text}`);
  return Utilities.parseDate(text, timeZone, "yy.MM.dd");
}

/**
 * The yy.MM.dd text of a Date, for the page. google.script.run cannot pass Date objects.
 * Any other cell value is returned as text.
 * @param {Date|*} date
 * @param {string} timeZone
 * @returns {string}
 */
function formatDisplayDate(date, timeZone) {
  if (!(date instanceof Date)) return String(date);
  return Utilities.formatDate(date, timeZone, "yy.MM.dd");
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
 * The cell of a named column on a sheet row.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} sheetRow
 * @param {string} column one of LEDGER_COLUMNS
 * @returns {GoogleAppsScript.Spreadsheet.Range}
 */
function ledgerCell(sheet, sheetRow, column) {
  return sheet.getRange(sheetRow, LEDGER_COLUMNS.indexOf(column) + 1);
}

/**
 *
 * @param {Transaction} transaction
 * @returns {any[][]}
 */
function transactionToSheetValues(transaction) {
  const { date, amount, detail, from, to, tag, bankMemo } = transaction;
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) throw new Error(`Invalid date: got ${date}`);
  if (!from || !to) throw new Error(`from and to needs values.`);
  return [[date, amount, asText(detail), asText(from), asText(to), asText(tag), bankMemo]];
}


// Prevent user input from being evaluated as a formula.
function asText(value) {
  return /^[=+\-@']/.test(value) ? `'${value}` : value;
}
