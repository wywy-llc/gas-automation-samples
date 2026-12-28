// ===== 自社の問い合わせメールに合わせて直す =====
const CONFIG = {
  sheetName: '問い合わせ一覧',
  sender: 'no-reply@example.com', // 問い合わせメールの差出人
  subject: 'HPからの問い合わせ', // 問い合わせメールの件名
  searchDays: 7, // 何日前までのメールを調べるか
};
const FIELDS = ['名前', 'メールアドレス', '電話番号', 'ご質問'];
const HEADERS = ['受信日時', ...FIELDS, '状態', 'メールID'];
const MAX_THREADS = 100;

/** 問い合わせメールのうち、まだ記録していないものをシートに足す */
function importInquiries() {
  // 前の実行が終わっていなければ、何もしない。同じメールを 2 回書かないため
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) {
    console.log('前の実行が続いているため、終了します。');
    return;
  }

  try {
    const sheet = getInquirySheet_();
    const recordedIds = getRecordedIds_(sheet);
    const rows = searchInquiryMessages_()
      .filter((message) => !recordedIds.has(message.getId()))
      .sort((a, b) => a.getDate() - b.getDate())
      .map(toRow_);
    if (rows.length === 0) {
      console.log('新しい問い合わせはありません。');
      return;
    }

    const range = sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, HEADERS.length);
    range.setValues(rows);
    console.log(`${rows.length} 件を記録しました。`);
  } finally {
    lock.releaseLock();
  }
}

/** 検索はスレッドの単位で返るので、メール 1 通ごとに差出人と件名を確かめる */
function searchInquiryMessages_() {
  const { sender, subject, searchDays } = CONFIG;
  const query = `from:(${sender}) subject:(${subject}) newer_than:${searchDays}d`;
  const threads = GmailApp.search(query, 0, MAX_THREADS);
  if (threads.length === MAX_THREADS) {
    console.warn(`${MAX_THREADS} スレッドで打ち切りました。実行の間隔を短くしてください。`);
  }
  return GmailApp.getMessagesForThreads(threads)
    .flat()
    .filter((message) => message.getFrom().includes(sender) && message.getSubject() === subject);
}

/** メール 1 通を、シートの 1 行に変える */
function toRow_(message) {
  const inquiry = parseInquiry_(message.getPlainBody());
  const values = FIELDS.map((field) => toSafeText_(inquiry[field]));
  const status = FIELDS.every((field) => inquiry[field]) ? '未対応' : '要確認';
  // 「12e3…」のようなIDが数値に変わらないよう、先頭に ' を付けて文字のまま入れる
  return [message.getDate(), ...values, status, `'${message.getId()}`];
}

/** 「項目名：」の次から、次の「項目名：」の前までを取り出す */
function parseInquiry_(body) {
  const text = body.replace(/\r\n/g, '\n');
  const labels = FIELDS.map(escapeRegExp_).join('|');
  const inquiry = {};
  for (const field of FIELDS) {
    const pattern = new RegExp(`^${escapeRegExp_(field)}[：:]([\\s\\S]*?)(?=^(?:${labels})[：:]|(?![\\s\\S]))`, 'm');
    const matched = text.match(pattern);
    const lines = matched ? matched[1].trim().split('\n') : [];
    inquiry[field] = lines.map((line) => line.trim()).join('\n');
  }
  return inquiry;
}

/** 項目名の「(必須)」などの記号を、正規表現の記号ではなく文字として扱わせる */
function escapeRegExp_(text) {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** 送信者が入れた文字を、数式や数値として扱わせない */
function toSafeText_(text) {
  return /^[=+\-@0]/.test(text) ? `'${text}` : text;
}

function getRecordedIds_(sheet) {
  const count = sheet.getLastRow() - 1;
  if (count < 1) {
    return new Set();
  }
  return new Set(sheet.getRange(2, HEADERS.length, count, 1).getValues().flat());
}

function getInquirySheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const existing = spreadsheet.getSheetByName(CONFIG.sheetName);
  if (existing) {
    return existing;
  }
  const sheet = spreadsheet.insertSheet(CONFIG.sheetName);
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  sheet.getRange('A2:A').setNumberFormat('yyyy/mm/dd hh:mm');
  sheet.setFrozenRows(1);
  return sheet;
}
