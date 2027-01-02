/**
 * PayPay transaction history (CSV exported from the PayPay app).
 * Outgoing money is PayPay -> External, incoming money is External -> PayPay,
 * the same convention as the bank import.
 */

const PAYPAY_COLUMNS = {
  date: "取引日",
  outgoing: "出金金額（円）",
  incoming: "入金金額（円）",
  kind: "取引内容",
  counterparty: "取引先",
  id: "取引番号",
};
// Point grants are not money in the balance, so they are left out.
const PAYPAY_POINT_KIND = "ポイント、残高の獲得";

/**
 * Parse the PayPay CSV into transactions, leaving out point grants.
 * @param {string} text
 * @param {string} timeZone
 * @returns {{transactions: Transaction[], ignored: number}}
 */
function parsePaypayTransactions(text, timeZone) {
  const rows = Utilities.parseCsv(String(text).replace(/^\uFEFF/, ""), ",")
    .filter((row) => row.some((cell) => cell.trim() !== ""));
  if (!rows.length) throw new Error("PayPayの取引履歴が空です。");

  const header = rows[0].map((cell) => cell.trim());
  const columns = Object.fromEntries(
    Object.entries(PAYPAY_COLUMNS).map(([key, name]) => [key, header.indexOf(name)]),
  );
  const missing = Object.values(PAYPAY_COLUMNS).filter((name) => !header.includes(name));
  if (missing.length) throw new Error(`PayPayの取引履歴に見出しがありません: ${missing.join(", ")}`);

  const transactions = [];
  let ignored = 0;
  rows.slice(1).forEach((row) => {
    const cell = (key) => String(row[columns[key]] ?? "").trim();
    if (cell("kind") === PAYPAY_POINT_KIND) {
      ignored++;
      return;
    }
    transactions.push(paypayRowToTransaction(row, columns, timeZone));
  });
  return { transactions, ignored };
}

/**
 * @param {string[]} row
 * @param {Object<string, number>} columns column index by PAYPAY_COLUMNS key
 * @param {string} timeZone
 * @returns {Transaction}
 */
function paypayRowToTransaction(row, columns, timeZone) {
  const cell = (key) => String(row[columns[key]] ?? "").trim();
  const outgoing = paypayAmount(cell("outgoing"));
  const incoming = paypayAmount(cell("incoming"));
  if ((outgoing === null) === (incoming === null)) {
    throw new Error(`出金と入金のどちらか一方の金額が必要です: ${row.join(",")}`);
  }

  const isOutgoing = outgoing !== null;
  const dateText = cell("date").slice(0, 10); // "2026/12/30 22:46:15" -> "2026/12/30"
  const id = cell("id");
  if (!id) throw new Error(`取引番号がありません: ${row.join(",")}`);
  return {
    date: Utilities.parseDate(dateText, timeZone, "yyyy/MM/dd"),
    amount: isOutgoing ? outgoing : incoming,
    detail: cell("counterparty"),
    from: isOutgoing ? "PayPay" : "External",
    to: isOutgoing ? "External" : "PayPay",
    tag: "",
    // The "PayPay " prefix keeps Sheets from turning the id into a number and losing digits.
    bankMemo: `PayPay ${id}`,
  };
}

/**
 * @param {string} text a cell such as "2,000", or "-" when blank
 * @returns {number|null}
 */
function paypayAmount(text) {
  if (text === "" || text === "-") return null;
  const cleaned = text.replace(/,/g, "");
  if (!/^\d+$/.test(cleaned)) throw new Error(`金額が不正です: ${text}`);
  const amount = Number(cleaned);
  if (!Number.isSafeInteger(amount) || amount <= 0) throw new Error(`金額が不正です: ${text}`);
  return amount;
}

/**
 * Add PayPay history to LedgerTable, skipping rows already recorded there.
 * @param {string} text
 * @returns {{added: number, skipped: number, ignored: number}}
 */
function appendPaypayHistoryToLedger(text) {
  const timeZone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const { transactions, ignored } = parsePaypayTransactions(text, timeZone);
  return { ...appendNewLedgerTransactions(transactions), ignored };
}
