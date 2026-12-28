const KNOWLEDGE_SHEET_NAME = "Knowledge";

/**
 * Read every kind of knowledge from the Knowledge sheet.
 * @return {{transportationFees: {onewayFee: number, stationA: string, stationB: string}[]}}
 */
function readKnowledge() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(KNOWLEDGE_SHEET_NAME);
  const values = sheet && sheet.getLastRow() > 0 ? sheet.getDataRange().getValues() : [];
  return { transportationFees: parseTransportationFees(values) };
}

// A section starts at a row whose first cell is the type name, followed by its column names.
// It continues while the first cell is empty. Incomplete rows are skipped.
function parseTransportationFees(values) {
  const fees = [];
  let columns = null;
  values.forEach((row) => {
    const cells = row.map((cell) => String(cell).trim());
    if (cells[0] !== "") {
      columns = null;
      if (cells[0] !== "TransportationFee") return;
      columns = ["OnewayFee", "StationA", "StationB"].map((name) => cells.indexOf(name));
      if (columns.includes(-1)) {
        throw new Error(`${KNOWLEDGE_SHEET_NAME} の TransportationFee に OnewayFee, StationA, StationB の見出しが必要です。`);
      }
    } else if (columns) {
      const [onewayFee, stationA, stationB] = columns.map((i) => row[i]);
      const fee = {
        onewayFee: Number(onewayFee),
        stationA: String(stationA).trim(),
        stationB: String(stationB).trim(),
      };
      if (Number.isSafeInteger(fee.onewayFee) && fee.onewayFee > 0 && fee.stationA && fee.stationB) {
        fees.push(fee);
      }
    }
  });
  return fees;
}
