// Finds a hand-recorded row and a bank-imported row that describe the same payment, and merges them.

// The most days a hand-recorded date and a bank date may differ.
const MERGE_WINDOW_DAYS = 7;
const DISMISSED_PREFIX = "dismissedMerge:";

/**
 * A LedgerTable row, with its date as yy.MM.dd.
 * @typedef {Transaction} LedgerRow
 */

/**
 * @typedef {object} MergeCandidate
 * @property {LedgerRow} manual
 * @property {LedgerRow} bank
 */

// Called from the page through google.script.run.
function getMergeCandidates() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const rows = readLedgerRows(getLedgerSheet(spreadsheet), spreadsheet.getSpreadsheetTimeZone());
  const dismissed = new Set(Object.keys(PropertiesService.getDocumentProperties().getProperties()));
  return findMergeCandidates(rows, dismissed);
}

/**
 * Merge the two rows of a candidate into one. Called from the page through google.script.run.
 * The bank date is kept, because re-importing the history is detected by date, amount and BankMemo.
 * @param {MergeCandidate} candidate
 */
function mergeTransactions({ manual, bank }) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const timeZone = spreadsheet.getSpreadsheetTimeZone();
    const sheet = getLedgerSheet(spreadsheet);

    // Rows move when the table is sorted, so find them by content.
    const keys = readLedgerRows(sheet, timeZone).map(rowKey);
    const manualIndex = keys.indexOf(rowKey(manual));
    const bankIndex = keys.indexOf(rowKey(bank));
    if (manualIndex < 0 || bankIndex < 0) {
      throw new Error("対象の行が見つかりません。スプレッドシートが変更された可能性があります。");
    }

    const setCell = (column, value) =>
      sheet.getRange(manualIndex + 2, LEDGER_COLUMNS.indexOf(column) + 1).setValue(value);
    setCell("Date", Utilities.parseDate(bank.date, timeZone, "yy.MM.dd"));
    setCell("BankMemo", asText(bank.bankMemo));
    if (!manual.detail) setCell("Detail", asText(bank.detail));
    if (!manual.tag) setCell("Tag", asText(bank.tag));
    sheet.deleteRow(bankIndex + 2);

    sheet
      .getRange(2, 1, sheet.getLastRow() - 1, LEDGER_COLUMNS.length)
      .sort({ column: 1, ascending: false });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Remember that the two rows are different payments. Called from the page through google.script.run.
 * @param {MergeCandidate} candidate
 */
function dismissMergeCandidate({ manual, bank }) {
  PropertiesService.getDocumentProperties().setProperty(dismissedKey(manual, bank), "1");
}

/**
 * Pair hand-recorded rows with bank rows of the same amount and bank direction.
 * The closest dates are paired first, and each row appears in one pair at most.
 * @param {LedgerRow[]} rows
 * @param {Set<string>} dismissed keys of the pairs the user has rejected
 * @returns {MergeCandidate[]}
 */
function findMergeCandidates(rows, dismissed) {
  const pairs = [];
  const bankRows = rows.filter((row) => row.bankMemo);
  rows.filter((row) => !row.bankMemo).forEach((manual) => {
    bankRows.forEach((bank) => {
      const days = Math.abs(toEpochDay(manual.date) - toEpochDay(bank.date));
      const sameDirection =
        (bank.from === "Bank" && manual.from === "Bank") || (bank.to === "Bank" && manual.to === "Bank");
      if (manual.amount !== bank.amount || !sameDirection || !(days <= MERGE_WINDOW_DAYS)) return;
      if (dismissed.has(dismissedKey(manual, bank))) return;
      pairs.push({ days, manual, bank });
    });
  });

  const used = new Set();
  return pairs
    .sort((a, b) => a.days - b.days)
    .filter(({ manual, bank }) => {
      if (used.has(manual) || used.has(bank)) return false;
      used.add(manual).add(bank);
      return true;
    })
    .map(({ manual, bank }) => ({ manual, bank }));
}

/**
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string} timeZone
 * @returns {LedgerRow[]} in sheet order, starting at row 2
 */
function readLedgerRows(sheet, timeZone) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, LEDGER_COLUMNS.length).getValues()
    .map(([date, amount, detail, from, to, tag, bankMemo]) => ({
      // google.script.run cannot return Date objects.
      date: date instanceof Date ? Utilities.formatDate(date, timeZone, "yy.MM.dd") : String(date),
      amount: Number(amount),
      detail: String(detail),
      from: String(from),
      to: String(to),
      tag: String(tag),
      bankMemo: String(bankMemo).trim(),
    }));
}

function rowKey({ date, amount, detail, from, to, tag, bankMemo }) {
  return JSON.stringify([date, amount, detail, from, to, tag, bankMemo]);
}

function dismissedKey(manual, bank) {
  return DISMISSED_PREFIX + JSON.stringify([manual.date, bank.date, bank.amount, manual.detail, bank.bankMemo]);
}

// Days since 1970-01-01 for a yy.MM.dd string.
function toEpochDay(date) {
  const [year, month, day] = date.split(".").map(Number);
  return Date.UTC(2000 + year, month - 1, day) / 86400000;
}
