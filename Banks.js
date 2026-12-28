/**
 * @typedef {object} BankRecord
 * @property {string} date
 * @property {number} amount
 * @property {number} balance
 * @property {string} memo
 */



/**
 * Parse one row copied from the bank's web page.
 * Columns: date (yyyymmdd), amount, balance after the transaction, memo (the rest of the row).
 * @param {string} rawRow
 * @returns {BankRecord}
 */
function parseBankRecord(rawRow) {
  const line = String(rawRow).trim();
  const delimiter = line.includes("\t") ? "\t" : ",";
  const cells = line.split(delimiter).map((cell) => cell.trim());
  if (!/^\d{8}$/.test(cells[0])) {
    throw new Error(`取引行として読めません: ${line}`);
  }
  const amount = toInteger(cells[1]);
  const balance = toInteger(cells[2]);
  if (amount === null || balance === null) {
    throw new Error(`入出金または残高が不正です: ${line}`);
  }
  const memo = cells.slice(3).join(delimiter).trim();
  return { date: cells[0], amount, balance, memo };
}

/**
 * Parse the history copied from the bank's web page, one record per line.
 * @param {string} text
 * @return {BankRecord[]}
 */
function parseBankRecords(text) {
  const lines = String(text).split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
  const bankRecords = lines.map((line) => parseBankRecord(line));
  if (!bankRecords.length) throw new Error("Bank records not found.");
  return bankRecords;
}


/**
 * Negative amounts are payments out of the bank (Bank -> External).
 * Positive amounts are payments into the bank (External -> Bank).
 * Transaction.amount is always positive.
 * @param {BankRecord} bankRecord
 * @param {string} timeZone
 * @returns {Transaction}
 */
function bankRecordToTransaction(bankRecord, timeZone) {
  const { date, amount, memo } = bankRecord;
  const isOutgoing = amount < 0;
  return {
    date: Utilities.parseDate(date, timeZone, "yyyyMMdd"),
    amount: Math.abs(amount),
    detail: "",
    from: isOutgoing ? "Bank" : "External",
    to: isOutgoing ? "External" : "Bank",
    tag: "",
    bankMemo: memo,
  };
}

/**
 * Add pasted bank history to LedgerTable, skipping rows already recorded there.
 * @param {string} text
 * @returns {{added: number, skipped: number}}
 */
function appendBankHistoryToLedger(text) {
  const timeZone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const transactions = parseBankRecords(text).map((bankRecord) => bankRecordToTransaction(bankRecord, timeZone));
  return appendNewLedgerTransactions(transactions);
}

function toInteger(text) {
  const cleaned = String(text).replace(/,/g, "");
  if (!/^-?\d+$/.test(cleaned)) return null;
  const number = Number(cleaned);
  return Number.isSafeInteger(number) ? number : null;
}

