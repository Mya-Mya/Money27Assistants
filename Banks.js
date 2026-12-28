const BANK_SHEET_NAME = "BankTable";
const BANK_COLUMNS = ["Date", "Amount", "Balance", "Detail"];

/**
 * Add bank transaction history pasted as TSV or CSV to BankTable, newest first.
 * Rows that are already in the sheet are skipped.
 * @param {string} text
 * @return {{added: number, skipped: number}}
 */
function appendBankHistory(text) {
  const incoming = parseBankHistory(text);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const timeZone = spreadsheet.getSpreadsheetTimeZone();
    const sheet = getBankSheet(spreadsheet);

    const lastRow = sheet.getLastRow();
    const existing = lastRow > 1
      ? sheet.getRange(2, 1, lastRow - 1, BANK_COLUMNS.length).getValues().map((row) => ({
        date: toDayString(row[0], timeZone),
        amount: Number(row[1]),
        balance: Number(row[2]),
        detail: String(row[3]),
      }))
      : [];

    const keys = new Set(existing.map(bankKey));
    const fresh = [];
    incoming.forEach((transaction) => {
      const key = bankKey(transaction);
      if (keys.has(key)) return;
      keys.add(key);
      fresh.push(transaction);
    });

    // The pasted history is oldest first, so reverse it to put the newest on top.
    // Array.prototype.sort is stable, so same-day rows keep this order.
    const rows = [...fresh.reverse(), ...existing].sort((a, b) => b.date.localeCompare(a.date));

    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, BANK_COLUMNS.length).clearContent();
    }
    if (rows.length) {
      const values = rows.map((row) => [
        Utilities.parseDate(row.date, timeZone, "yyyyMMdd"),
        row.amount,
        row.balance,
        asText(row.detail),
      ]);
      const body = sheet.getRange(2, 1, values.length, BANK_COLUMNS.length);
      body.setValues(values);
      sheet.getRange(2, 1, values.length, 1).setNumberFormat("yy.mm.dd");
      sheet.getRange(2, 2, values.length, 2).setNumberFormat("#,##0");
    }
    SpreadsheetApp.flush();
    return { added: fresh.length, skipped: incoming.length - fresh.length };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Parse the history copied from the bank's web page.
 * The first line may be a header. Columns: date (yyyymmdd), amount, balance after the transaction, detail.
 * @param {string} text
 * @return {{date: string, amount: number, balance: number, detail: string}[]}
 */
function parseBankHistory(text) {
  const lines = String(text).split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
  const transactions = [];
  lines.forEach((line, index) => {
    const delimiter = line.includes("\t") ? "\t" : ",";
    const cells = line.split(delimiter).map((cell) => cell.trim());
    if (!/^\d{8}$/.test(cells[0])) {
      if (index === 0) return; // Header line.
      throw new Error(`取引行として読めません（${index + 1}行目）: ${line}`);
    }
    const amount = toInteger(cells[1]);
    const balance = toInteger(cells[2]);
    const detail = cells.slice(3).join(delimiter).trim();
    if (amount === null || balance === null) {
      throw new Error(`入出金または残高が不正です（${index + 1}行目）: ${line}`);
    }
    transactions.push({ date: cells[0], amount, balance, detail });
  });
  if (!transactions.length) throw new Error("取引履歴が見つかりません。");
  return transactions;
}

function getBankSheet(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(BANK_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(BANK_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, BANK_COLUMNS.length).setValues([BANK_COLUMNS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  const header = sheet.getRange(1, 1, 1, BANK_COLUMNS.length).getValues()[0];
  if (header.join() !== BANK_COLUMNS.join()) {
    throw new Error(`${BANK_SHEET_NAME} の見出し行が想定と異なります: ${header.join(", ")}`);
  }
  return sheet;
}

function bankKey({ date, amount, balance, detail }) {
  return [date, amount, balance, detail].join("|");
}

// Dates in the sheet come back as Date objects; the bank history uses yyyymmdd strings.
function toDayString(value, timeZone) {
  if (value instanceof Date) return Utilities.formatDate(value, timeZone, "yyyyMMdd");
  return String(value).replace(/\D/g, "");
}

function toInteger(text) {
  const cleaned = String(text).replace(/,/g, "");
  if (!/^-?\d+$/.test(cleaned)) return null;
  const number = Number(cleaned);
  return Number.isSafeInteger(number) ? number : null;
}

