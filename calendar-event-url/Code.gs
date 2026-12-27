/** 今後 30 日の予定の件名・開始日時・URL を、シートに書き出す */
function exportEventUrls() {
  const calendarId = 'primary'; // 自分のメインのカレンダー
  const events = listEvents_(calendarId, 30);
  const rows = events.map((event) => [
    event.summary || '(タイトルなし)',
    event.start.dateTime ? new Date(event.start.dateTime) : event.start.date,
    event.htmlLink,
  ]);

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName('予定') || spreadsheet.insertSheet('予定');
  const values = [['件名', '開始', 'URL'], ...rows];
  sheet.clear();
  sheet.getRange(1, 1, values.length, 3).setValues(values);
  sheet.getRange('B2:B').setNumberFormat('yyyy/mm/dd hh:mm');
}

/** 今から days 日後までの予定を、開始の早い順にすべて取る */
function listEvents_(calendarId, days) {
  const now = new Date();
  const end = new Date(now);
  end.setDate(end.getDate() + days);

  const events = [];
  let pageToken;
  do {
    const response = Calendar.Events.list(calendarId, {
      timeMin: now.toISOString(),
      timeMax: end.toISOString(),
      singleEvents: true, // 繰り返しの予定を、1 回ずつに分ける
      orderBy: 'startTime',
      pageToken,
    });
    events.push(...response.items);
    pageToken = response.nextPageToken;
  } while (pageToken);
  return events;
}
