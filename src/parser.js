/**
 * The one text form of a date, used both on screen and in the API.
 * @param {Date} date
 * @returns {string} yy.MM.dd
 */
function formatDate(date) {
  const pad = (n) => String(n).padStart(2, "0");
  return `${pad(date.getFullYear() % 100)}.${pad(date.getMonth() + 1)}.${pad(date.getDate())}`;
}

/**
 * @param {string} text
 * @returns {{date: Date|null, amount: number|null, detail: string}}
 *   date is null when the text has none, and an Invalid Date when it names a day that does not exist.
 */
function parseEntry(text) {
  // 正規化
  let normalized = text
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/，/g, ",")
    .replace(/￥/g, "¥")
    .replace(/。/g, "")
    .trim();
  // 日付の確認（年は今年とする）: 「12月28日」「12/28」「1/2」
  let date = null;
  const dateMatch =
    normalized.match(/(\d{1,2})\s*月\s*(\d{1,2})\s*日/) ??
    normalized.match(/(?<![\d/.,])(\d{1,2})\/(\d{1,2})(?![\d/])/);
  if (dateMatch) {
    const [month, day] = [Number(dateMatch[1]), Number(dateMatch[2])];
    date = new Date(new Date().getFullYear(), month - 1, day);
    normalized = normalized.replace(dateMatch[0], "");
  }

  // 値段と詳細
  const amountNumber = "(\\d{1,3}(?:,\\d{3})+|\\d+)";
  const head = normalized.match(new RegExp(`^(¥\\s*)?${amountNumber}(?![\\d.,])(\\s*円)?`));
  const tail = normalized.match(new RegExp(`(¥\\s*)?(?<![\\d.,])${amountNumber}(\\s*円)?$`));
  const marked = (match) => Boolean(match && (match[1] || match[3]));
  const match = tail && !(marked(head) && !marked(tail)) ? tail : head;
  if (!match) return { date, amount: null, detail: normalized.trim() };

  const rest = match === head
    ? normalized.slice(match[0].length)
    : normalized.slice(0, match.index);
  const amount = Number(match[2].replace(/,/g, ""));
  return { date, amount: amount > 0 ? amount : null, detail: rest.trim() };
}
