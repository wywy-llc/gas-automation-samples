const BILLINGS = {
  name: '請求書',
  // キーは API が返す項目の名前、値はシートの見出し
  columns: {
    id: '請求書ID',
    billing_number: '請求書番号',
    billing_date: '請求日',
    due_date: '支払期日',
    partner_name: '取引先',
    title: '件名',
    total_price: '合計金額',
    payment_status: '入金状況',
  },
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('請求書')
    .addItem('1. マネーフォワードに接続する', 'connect')
    .addItem('2. 事業者名を確かめる', 'showOffice')
    .addItem('3. 先月末から来月末の請求書を取り込む', 'importBillings')
    .addToUi();
}

function getCredentials_() {
  const properties = PropertiesService.getScriptProperties();
  const clientId = properties.getProperty('CLIENT_ID');
  const clientSecret = properties.getProperty('CLIENT_SECRET');
  if (!clientId || !clientSecret) {
    throw new Error('スクリプト プロパティに CLIENT_ID と CLIENT_SECRET を入れてください。');
  }
  return [clientId, clientSecret];
}

/** 承認の画面へのリンクを出す */
function connect() {
  MfInvoiceApi.showMfApiAuthDialog(...getCredentials_());
}

/** 承認の後に、マネーフォワードから呼ばれる。関数の名前は変えない */
function mfCallback(request) {
  return MfInvoiceApi.mfCallback(request, ...getCredentials_());
}

/** 接続先の事業者が正しいかを、取り込む前に確かめる */
function showOffice() {
  const office = MfInvoiceApi.createClient(...getCredentials_()).office.getMyOffice();
  SpreadsheetApp.getUi().alert(`接続先: ${office.name}`);
}

/** 請求日が先月末から来月末までの請求書を、シートに書き直す */
function importBillings() {
  const dateUtil = MfInvoiceApi.getDateUtil(new Date());
  const from = dateUtil.getEndDateLastMonth();
  const to = dateUtil.getEndDateNextMonth();

  // 取得に失敗した時に前の内容を残すため、シートを消す前に全件を取る
  const billings = MfInvoiceApi.createClient(...getCredentials_()).billings.getAllBillings(from, to);
  writeBillings_(billings);
  SpreadsheetApp.getActiveSpreadsheet().toast(`${from} 〜 ${to} の ${billings.length} 件を取り込みました。`);
}

function writeBillings_(billings) {
  const keys = Object.keys(BILLINGS.columns);
  const rows = billings.map((billing) =>
    keys.map((key) => {
      const value = billing[key] ?? '';
      // 金額は文字列で届くので、シートで合計できるように数値に変える
      return key === 'total_price' && value !== '' ? Number(value) : value;
    })
  );
  const values = [Object.values(BILLINGS.columns), ...rows];

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet =
    spreadsheet.getSheetByName(BILLINGS.name) || spreadsheet.insertSheet(BILLINGS.name);
  sheet.clearContents();
  sheet.getRange('A:B').setNumberFormat('@'); // ID と「0001」のような番号を、文字のまま入れる
  sheet.getRange(1, 1, values.length, keys.length).setValues(values);
  sheet.setFrozenRows(1);
}
