const DATA_SHEET_NAME = '売上データ';
const HEADER_ROW = 4;

/** 練習用のデータを入れたシートを作る。最初に 1 回だけ実行する */
function createSampleSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (spreadsheet.getSheetByName(DATA_SHEET_NAME)) {
    throw new Error(`「${DATA_SHEET_NAME}」シートは、すでにあります。`);
  }

  const sheet = spreadsheet.insertSheet(DATA_SHEET_NAME);
  sheet.getRange('A1:B2').setValues([
    ['開始日', new Date(2026, 3, 1)], // 月は 0 から数えるので、3 が 4 月
    ['終了日', new Date(2026, 3, 30)],
  ]);

  const rows = [
    ['日付', '商品', '数量', '金額'],
    [new Date(2026, 2, 30), 'ノート', 10, 1500],
    [new Date(2026, 3, 1), 'ペン', 20, 2400],
    [new Date(2026, 3, 15), 'ノート', 5, 750],
    [new Date(2026, 3, 30, 18, 0), 'ファイル', 8, 2000],
    [new Date(2026, 4, 1), 'ペン', 12, 1440],
  ];
  sheet.getRange(HEADER_ROW, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange('B1:B2').setNumberFormat('yyyy/mm/dd');
  sheet.getRange('A5:A').setNumberFormat('yyyy/mm/dd');
}

/** 開始日から終了日までの行を、新しいシートに書き出す */
function extractByPeriod() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(DATA_SHEET_NAME);
  if (!sheet) {
    throw new Error(`「${DATA_SHEET_NAME}」シートがありません。`);
  }

  const [[startDate], [endDate]] = sheet.getRange('B1:B2').getValues();
  if (!(startDate instanceof Date) || !(endDate instanceof Date)) {
    throw new Error('B1 と B2 に、開始日と終了日を日付で入れてください。');
  }

  // 終了日の 18 時の行も含めるため、「終了日の翌日の 0 時より前」で比べる
  const endExclusive = new Date(endDate);
  endExclusive.setDate(endExclusive.getDate() + 1);

  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  const [headers, ...records] = sheet
    .getRange(HEADER_ROW, 1, lastRow - HEADER_ROW + 1, lastColumn)
    .getValues();
  const matched = records.filter(([date]) => startDate <= date && date < endExclusive);
  if (matched.length === 0) {
    spreadsheet.toast('この期間のデータはありません。');
    return;
  }

  const timeZone = spreadsheet.getSpreadsheetTimeZone();
  const toName = (date) => Utilities.formatDate(date, timeZone, 'yyyy-MM-dd');
  const resultSheet = prepareSheet_(spreadsheet, `${toName(startDate)}_${toName(endDate)}`);

  const values = [headers, ...matched];
  const range = resultSheet.getRange(1, 1, values.length, headers.length);
  range.setValues(values);
  range.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY);
  range.setBorder(true, true, true, true, true, true);
  resultSheet.getRange('A2:A').setNumberFormat('yyyy/mm/dd');
  resultSheet.activate();
}

/** 同じ名前のシートがあれば空にして使い、なければ作る */
function prepareSheet_(spreadsheet, name) {
  const sheet = spreadsheet.getSheetByName(name);
  if (!sheet) {
    return spreadsheet.insertSheet(name);
  }
  sheet.getBandings().forEach((banding) => banding.remove());
  return sheet.clear();
}
