function doGet() {
  return HtmlService.createHtmlOutputFromFile("Page")
    .setTitle("Money27Assistants")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

// Called from the page through google.script.run.
function addTransaction(transaction) {
  const timeZone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return appendLedgerTransactions([{ ...transaction, date: parseDisplayDate(transaction.date, timeZone) }]);
}

// Called from the page through google.script.run.
function addBankHistory(text) {
  return appendBankHistoryToLedger(text);
}

// Called from the page through google.script.run.
function addPaypayHistory(text) {
  return appendPaypayHistoryToLedger(text);
}

// Called from the page through google.script.run.
function getKnowledge() {
  return readKnowledge();
}
