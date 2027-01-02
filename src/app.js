const gateway = createGateway();
const $ = (id) => document.getElementById(id);
const form = $("quick-add");
const fixedButtons = form.querySelectorAll("button[data-from]");

// The date input holds its day as UTC midnight, while the rest of the page uses local Date objects.
/** @returns {Date|null} */
function readDateInput() {
  const utc = $("date").valueAsDate;
  return utc && new Date(utc.getUTCFullYear(), utc.getUTCMonth(), utc.getUTCDate());
}

/** @param {Date} date An Invalid Date clears the input. */
function writeDateInput(date) {
  $("date").valueAsDate = Number.isNaN(date.getTime())
    ? null
    : new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
}

// Items offered by the knowledge section. Empty until loaded.
let knowledgeItems = [];

// One fee yields three items: both directions and the round trip.
function transportationItems({ onewayFee, stationA, stationB }) {
  return [
    { detail: `${stationA}→${stationB}`, fee: onewayFee },
    { detail: `${stationB}→${stationA}`, fee: onewayFee },
    { detail: `${stationA}↔${stationB}`, fee: onewayFee * 2 },
  ];
}

// Show only the items whose detail contains every word of the typed detail.
function filterKnowledge() {
  const words = parseEntry($("entry").value).detail.toLowerCase().split(/\s+/);
  knowledgeItems.forEach(({ detail, button }) => {
    button.hidden = !words.every((word) => detail.toLowerCase().includes(word));
  });
}

async function loadKnowledge() {
  try {
    const { transportationFees } = await gateway.getKnowledge();
    knowledgeItems = transportationFees.flatMap(transportationItems).map(({ detail, fee }) => {
      const button = document.createElement("button");
      button.type = "button";
      button.textContent = `${detail} @${fee.toLocaleString()}`;
      button.className = "secondary outline";
      button.style.width = "auto";
      button.addEventListener("click", () => {
        $("entry").value = `${detail} ${fee}`;
        refresh();
        $("entry").focus();
        $("entry").scrollIntoView({ block: "center" });
      });
      $("knowledge").append(button);
      return { detail, button };
    });
    $("knowledge-status").textContent = knowledgeItems.length ? "" : "知識はありません。";
    filterKnowledge();
  } catch (error) {
    $("knowledge-status").textContent = `知識の読み込みに失敗: ${error.message}`;
  }
}

function refresh() {
  filterKnowledge();
  const { date, amount, detail } = parseEntry($("entry").value);
  // 入力に日付があれば、日付欄を上書きする
  if (date) writeDateInput(date);
  const inputDate = readDateInput();
  $("parsed").replaceChildren(summaryFragment([
    ["日付", inputDate ? formatDate(inputDate) : "？"],
    ["値段", amount === null ? "？" : `${amount.toLocaleString()} 円`],
    ["詳細", detail || "？"],
  ]));
  const ready = amount !== null && inputDate !== null;
  fixedButtons.forEach((button) => (button.disabled = !ready));
  const from = $("from").value.trim();
  const to = $("to").value.trim();
  $("custom").disabled = !(ready && from && to && from !== to);
}

// Shared by the quick-add preview and the log, so both look the same.
/** @param {Array<[string, string]>} rows label and value pairs */
function summaryFragment(rows) {
  const fragment = document.createDocumentFragment();
  rows.forEach(([label, value], i) => {
    if (i > 0) fragment.append(document.createElement("br"));
    fragment.append(`${label}: `);
    const bold = document.createElement("b");
    bold.style.color = "var(--pico-primary)";
    bold.textContent = value;
    fragment.append(bold);
  });
  return fragment;
}

// Number of saves in progress. The log article is outlined in orange while it is above zero.
let pending = 0;

/**
 * @param {HTMLLIElement} item
 * @param {string} status
 * @param {{date: string, amount: number, detail: string, from: string, to: string}} transaction
 * @param {Error|null} error
 */
function renderLogItem(item, status, transaction, error = null) {
  const rows = [
    ["状態", status],
    ["日付", transaction.date],
    ["値段", `${transaction.amount.toLocaleString()} 円`],
    ["詳細", transaction.detail || "？"],
    ["経路", `${transaction.from} → ${transaction.to}`],
  ];
  if (error) rows.push(["理由", error.message]);
  item.replaceChildren(summaryFragment(rows));
}

function updateBusyStyle() {
  $("log-article").toggleAttribute("data-busy", pending > 0);
}

// Saving is slow on GAS, so clear the input at once and report the result in the log.
async function register(from, to) {
  const text = $("entry").value;
  // The date input is the source of truth. It is written last so that parseEntry's date (null when absent) cannot override it.
  const transaction = { ...parseEntry(text), date: formatDate(readDateInput()), from, to };
  const item = document.createElement("li");
  renderLogItem(item, "🔥登録中", transaction);
  $("log").prepend(item);
  $("log-article").hidden = false;
  pending++;
  updateBusyStyle();
  $("entry").value = "";
  $("entry").focus();
  refresh();

  try {
    await gateway.addTransaction(transaction);
    renderLogItem(item, "✅完了", transaction);
  } catch (error) {
    renderLogItem(item, "❌失敗", transaction, error);
    if ($("entry").value === "") $("entry").value = text;
    refresh();
  } finally {
    pending--;
    updateBusyStyle();
  }
}

fixedButtons.forEach((button) =>
  button.addEventListener("click", () => register(button.dataset.from, button.dataset.to)));
$("custom").addEventListener("click", () => register($("from").value.trim(), $("to").value.trim()));
// Enter key must not reload the page.
form.addEventListener("submit", (event) => event.preventDefault());
form.addEventListener("input", refresh);

// Bank history import. The text is kept on failure so that it can be retried.
const bankText = $("bank-text");
const bankSubmit = $("bank-submit");
bankText.addEventListener("input", () => (bankSubmit.disabled = !bankText.value.trim()));
bankSubmit.addEventListener("click", async () => {
  bankSubmit.disabled = true;
  $("bank-status").textContent = "🔥追加中…";
  try {
    const { added, skipped } = await gateway.addBankHistory(bankText.value);
    $("bank-status").textContent = `✅完了 ${added}件追加、${skipped}件は登録済みのため省略`;
    bankText.value = "";
  } catch (error) {
    $("bank-status").textContent = `❌失敗: ${error.message}`;
  } finally {
    bankSubmit.disabled = !bankText.value.trim();
  }
});

// PayPay history import. The file is read when chosen. The text is kept on failure so that it can be retried.
const paypayFile = $("paypay-file");
const paypaySubmit = $("paypay-submit");
let paypayText = "";

/**
 * Read a CSV as UTF-8, or as Shift_JIS when it is not valid UTF-8.
 * @param {File} file
 * @returns {Promise<string>}
 */
async function readCsvText(file) {
  const buffer = await file.arrayBuffer();
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(buffer);
  } catch {
    return new TextDecoder("shift_jis").decode(buffer);
  }
}

paypayFile.addEventListener("change", async () => {
  const [file] = paypayFile.files;
  paypayText = "";
  paypaySubmit.disabled = true;
  if (!file) {
    $("paypay-status").textContent = "";
    return;
  }
  try {
    paypayText = await readCsvText(file);
    paypaySubmit.disabled = false;
    $("paypay-status").textContent = `${file.name} を読み込みました。`;
  } catch (error) {
    $("paypay-status").textContent = `❌読み込み失敗: ${error.message}`;
  }
});

paypaySubmit.addEventListener("click", async () => {
  paypaySubmit.disabled = true;
  $("paypay-status").textContent = "🔥追加中…";
  try {
    const { added, skipped, ignored } = await gateway.addPaypayHistory(paypayText);
    $("paypay-status").textContent =
      `✅完了 ${added}件追加、${skipped}件は登録済みのため省略、${ignored}件はポイント付与のため省略`;
    paypayFile.value = "";
    paypayText = "";
  } catch (error) {
    $("paypay-status").textContent = `❌失敗: ${error.message}`;
    paypaySubmit.disabled = false;
  }
});

// Startup
writeDateInput(new Date());
refresh();
$("entry").focus();
loadKnowledge();
