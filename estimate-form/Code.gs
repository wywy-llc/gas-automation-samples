const PRODUCTS = { name: '商品', headers: ['商品名', '単価'] };
const REQUESTS = {
  name: '見積依頼',
  headers: ['受付番号', '受付日時', '会社名', 'メールアドレス', '商品名', '数量', '単価', '金額'],
};

/** シートと見本の商品を用意する。すでにあれば何もしない */
function setupSheets() {
  const products = getSheet_(PRODUCTS);
  if (products.getLastRow() === 1) {
    products.getRange(2, 1, 2, 2).setValues([['ノート', 150], ['ペン', 120]]);
  }
  getSheet_(REQUESTS);
}

/** 公開した URL を開いた時に、form の page を返す */
function doGet() {
  const template = HtmlService.createTemplateFromFile('index');
  template.productNames = getProducts_().map(([name]) => name);
  return template
    .evaluate()
    .setTitle('見積依頼')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** page の送信ボタンから呼ばれ、受付番号を返す */
function submitRequest(form) {
  const company = String(form.company || '').trim();
  const email = String(form.email || '').trim();
  const quantity = Number(form.quantity);
  const product = getProducts_().find(([name]) => name === form.product);

  // page 側の検査は外せるので、サーバー側でも必ず確かめる
  if (!company || company.length > 100) throw new Error('会社名を 100 文字以内で入れてください。');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('メールアドレスを確かめてください。');
  if (!product) throw new Error('商品を選んでください。');
  if (!Number.isInteger(quantity) || quantity < 1 || quantity > 9999) {
    throw new Error('数量は 1 から 9999 の整数で入れてください。');
  }

  const [productName, price] = product; // 単価は page から受け取らず、シートの値を使う
  const lock = LockService.getScriptLock();
  lock.waitLock(10000); // 同時に送られても、同じ受付番号を付けない
  try {
    const sheet = getSheet_(REQUESTS);
    const receiptNo = sheet.getLastRow(); // 見出しが 1 行あるので、最初の依頼が 1 番になる
    sheet.appendRow([
      receiptNo,
      new Date(),
      toSafeText_(company),
      toSafeText_(email),
      productName,
      quantity,
      price,
      price * quantity,
    ]);
    SpreadsheetApp.flush(); // ロックを外す前に、書き込みを終わらせる
    return receiptNo;
  } finally {
    lock.releaseLock();
  }
}

function getProducts_() {
  const sheet = getSheet_(PRODUCTS);
  const count = sheet.getLastRow() - 1;
  return count < 1 ? [] : sheet.getRange(2, 1, count, 2).getValues();
}

/** 送信者が入れた文字を、数式として動かさない */
function toSafeText_(text) {
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}

function getSheet_({ name, headers }) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const existing = spreadsheet.getSheetByName(name);
  if (existing) return existing;
  const sheet = spreadsheet.insertSheet(name);
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.setFrozenRows(1);
  return sheet;
}
