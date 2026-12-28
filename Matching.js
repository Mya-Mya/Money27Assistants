// Merges a bank-imported row and a hand-recorded row that describe the same payment.

// The most days a hand-recorded date and a bank date may differ, for the manual merge on the page.
const MERGE_WINDOW_DAYS = 7;
const DISMISSED_PREFIX = "dismissedMerge:";
const DAY_MS = 86400000;
const DETAIL_COLOR_MERGED = "#008000";
const AUTO_MERGE_HANDLER = "autoMergeTransactions";

/**
 * A LedgerTable row. Its date is a Date.
 * @typedef {Transaction} LedgerRow
 */

/**
 * A LedgerRow as the page holds it, with its date as yy.MM.dd text.
 * @typedef {Omit<LedgerRow, "date"> & {date: string}} PageRow
 */

/**
 * @typedef {object} PageMergeCandidate
 * @property {PageRow} manual
 * @property {PageRow} bank
 */

function autoMergeTransactions() {
  withLedgerLock((sheet, timeZone) => {
    const rows = readLedgerRows(sheet);
    const pairs = findAutoMergePairs(rows, timeZone);
    if (!pairs.length) return;

    // Write while the row numbers still match the snapshot, then delete from the bottom up.
    const rowsToDelete = pairs.map(({ detailIndex, memoIndex }) => {
      const detailRow = rows[detailIndex];
      const memoRow = rows[memoIndex];
      const sheetRow = detailIndex + 2;
      ledgerCell(sheet, sheetRow, "BankMemo").setValue(asText(memoRow.bankMemo));
      if (!detailRow.tag && memoRow.tag) ledgerCell(sheet, sheetRow, "Tag").setValue(asText(memoRow.tag));
      ledgerCell(sheet, sheetRow, "Detail").setFontColor(DETAIL_COLOR_MERGED);
      return memoIndex + 2;
    });
    rowsToDelete.sort((a, b) => b - a).forEach((sheetRow) => sheet.deleteRow(sheetRow));

    sortLedgerByDate(sheet);
    Logger.log(`autoMergeTransactions: merged ${pairs.length} pair(s)`);
  });
}


/**
 * Pair a Detail-only row with a BankMemo-only row of the same Bank -> External payment.
 * Each row appears in one pair at most.
 * @param {LedgerRow[]} rows
 * @param {string} timeZone
 * @returns {{detailIndex: number, memoIndex: number}[]}
 */
function findAutoMergePairs(rows, timeZone) {
  const candidates = rows
    .map((row, index) => ({ row, index }))
    .filter(({ row }) => row.date instanceof Date && row.from === "Bank" && row.to === "External");
  const detailOnly = candidates.filter(({ row }) => row.detail && !row.bankMemo);
  const memoOnly = candidates.filter(({ row }) => !row.detail && row.bankMemo);

  const used = new Set();
  const pairs = [];
  detailOnly.forEach(({ row: detail, index: detailIndex }) => {
    const match = memoOnly.find(({ row: memo, index: memoIndex }) =>
      !used.has(memoIndex) &&
      memo.amount === detail.amount &&
      toDayString(memo.date, timeZone) === toDayString(detail.date, timeZone));
    if (!match) return;
    used.add(match.index);
    pairs.push({ detailIndex, memoIndex: match.index });
  });
  return pairs;
}
