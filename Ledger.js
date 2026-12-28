const LEDGER_SHEET_NAME = "LedgerTable";
const LEDGER_COLUMNS = ["Date", "Amount", "Detail", "Tag", "From", "To", "BankReference", "ApprovalRequired"];

/**
 * Add one LedgerTransaction and keep the table sorted by Date (newest first).
 * @param {{date: string, amount: number, detail: string, from: string, to: string}} transaction
 */
function appendLedgerTransaction(transaction) {
  const { date, amount, detail, from, to } = validateTransaction(transaction);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getLedgerSheet(spreadsheet);
    const day = Utilities.parseDate(date, spreadsheet.getSpreadsheetTimeZone(), "yyyy-MM-dd");

    // Insert at the top so that the newest entry comes first among the same date.
    sheet.insertRowAfter(1);
    const row = sheet.getRange(2, 1, 1, LEDGER_COLUMNS.length);
    row.clearFormat().clearDataValidations();
    row.setValues([[day, amount, asText(detail), "", asText(from), asText(to), "", false]]);
    sheet.getRange(2, 1).setNumberFormat("yy.mm.dd");
    sheet.getRange(2, 2).setNumberFormat("#,##0");
    sheet.getRange(2, LEDGER_COLUMNS.length).insertCheckboxes();

    sheet
      .getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn())
      .sort({ column: 1, ascending: false });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { date, amount, detail, from, to };
}

function getLedgerSheet(spreadsheet) {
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

function validateTransaction(transaction) {
  const date = String(transaction.date || "");
  const amount = Number(transaction.amount);
  const detail = String(transaction.detail || "").trim();
  const from = String(transaction.from || "").trim();
  const to = String(transaction.to || "").trim();

  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error("日付が不正です。");
  if (!Number.isSafeInteger(amount) || amount <= 0) throw new Error("値段が不正です。");
  if (!from || !to) throw new Error("From と To を指定してください。");
  if (from === to) throw new Error("From と To が同じ場合は Transaction になりません。");
  return { date, amount, detail, from, to };
}

// Prevent user input from being evaluated as a formula.
function asText(value) {
  return /^[=+\-@']/.test(value) ? `'${value}` : value;
}
