function doGet() {
  return HtmlService.createHtmlOutputFromFile("Page")
    .setTitle("Money27Assistants")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

// Called from the page through google.script.run.
function addTransaction(transaction) {
  return appendLedgerTransactions([transaction]);
}

// Called from the page through google.script.run.
function addBankHistory(text) {
  return appendBankHistoryToLedger(text);
}

// Called from the page through google.script.run.
function getKnowledge() {
  return readKnowledge();
}
