const CALENDAR_ID = 'primary'; // 自分のメインのカレンダー
const TITLE_PREFIX = 'MTG'; // この文字で始まる予定だけを扱う
const DAYS = 30;
const EVENTS = { name: '予定', headers: ['予定ID', '件名', '開始', '場所', 'URL'] };
const GUESTS = { name: '参加者', headers: ['予定ID', 'メールアドレス', '名前'] };
const CHANGES = { name: '変更の確認', headers: ['予定ID', '件名', '操作', 'メールアドレス'] };

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('会議の準備')
    .addItem('1. カレンダーから予定を取り込む', 'importMeetings')
    .addItem('2. 変更を確認する', 'previewChanges')
    .addItem('3. 変更をカレンダーに反映する', 'confirmAndApply')
    .addToUi();
}

/** 今後の会議の予定を、「予定」シートに書き直す */
function importMeetings() {
  const rows = listMeetings_().map((event) => [
    event.id,
    event.summary,
    new Date(event.start.dateTime || `${event.start.date}T00:00:00`),
    event.location || '',
    event.htmlLink,
  ]);
  writeTable_(EVENTS, rows);
  getSheet_(EVENTS).getRange('C2:C').setNumberFormat('yyyy/mm/dd hh:mm');
  getSheet_(GUESTS); // 参加者を書くシートがなければ作る
}

/** 参加者を足す・外す変更を、「変更の確認」シートに書き出す。カレンダーは変えない */
function previewChanges() {
  const rows = planChanges_().flatMap(({ event, added, removed }) => [
    ...added.map((email) => [event.id, event.summary, '追加', email]),
    ...removed.map((email) => [event.id, event.summary, '削除', email]),
  ]);
  writeTable_(CHANGES, rows);
  getSheet_(CHANGES).activate();
}

function confirmAndApply() {
  const ui = SpreadsheetApp.getUi();
  const plans = planChanges_();
  if (plans.length === 0) {
    ui.alert('反映する変更はありません。');
    return;
  }
  const answer = ui.alert(
    `${plans.length} 件の予定の参加者を変え、参加者に通知します。よろしいですか？`,
    ui.ButtonSet.OK_CANCEL
  );
  if (answer === ui.Button.OK) {
    applyChanges_(plans, 'all');
  }
}

/** sendUpdates に 'all' を渡すと、Google カレンダーが参加者に通知を送る */
function applyChanges_(plans, sendUpdates) {
  for (const { event, added, removed } of plans) {
    const kept = (event.attendees || []).filter(
      (attendee) => !removed.includes(normalizeEmail_(attendee.email))
    );
    const attendees = [...kept, ...added.map((email) => ({ email }))];
    Calendar.Events.patch({ attendees }, CALENDAR_ID, event.id, { sendUpdates });
    console.log(`${event.summary}: 追加 ${added.length} 人、削除 ${removed.length} 人`);
  }
}

/** シートとカレンダーを比べ、変更の要る予定だけを返す */
function planChanges_() {
  const wantedByEvent = new Map();
  for (const [eventId, email] of readTable_(GUESTS)) {
    if (!eventId || !email) continue;
    if (!wantedByEvent.has(eventId)) wantedByEvent.set(eventId, new Set());
    wantedByEvent.get(eventId).add(normalizeEmail_(email));
  }

  return listMeetings_()
    .filter((event) => wantedByEvent.has(event.id)) // シートにない予定には触らない
    .map((event) => {
      const wanted = wantedByEvent.get(event.id);
      const people = (event.attendees || []).filter(
        (attendee) => !attendee.organizer && !attendee.resource // 主催者と会議室は外さない
      );
      const current = people.map((attendee) => normalizeEmail_(attendee.email));
      const organizer = normalizeEmail_(event.organizer.email);
      return {
        event,
        added: [...wanted].filter((email) => !current.includes(email) && email !== organizer),
        removed: current.filter((email) => !wanted.has(email)),
      };
    })
    .filter(({ added, removed }) => added.length > 0 || removed.length > 0);
}

function listMeetings_() {
  const now = new Date();
  const end = new Date(now);
  end.setDate(end.getDate() + DAYS);

  const events = [];
  let pageToken;
  do {
    const response = Calendar.Events.list(CALENDAR_ID, {
      timeMin: now.toISOString(),
      timeMax: end.toISOString(),
      singleEvents: true,
      orderBy: 'startTime',
      pageToken,
    });
    events.push(...response.items);
    pageToken = response.nextPageToken;
  } while (pageToken);
  return events.filter(
    (event) =>
      event.organizer && event.organizer.self && (event.summary || '').startsWith(TITLE_PREFIX)
  );
}

function normalizeEmail_(email) {
  return String(email).trim().toLowerCase();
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

function readTable_(table) {
  const sheet = getSheet_(table);
  const count = sheet.getLastRow() - 1;
  return count < 1 ? [] : sheet.getRange(2, 1, count, table.headers.length).getValues();
}

function writeTable_(table, rows) {
  const sheet = getSheet_(table);
  const count = sheet.getLastRow() - 1;
  if (count > 0) sheet.getRange(2, 1, count, table.headers.length).clearContent();
  if (rows.length > 0) sheet.getRange(2, 1, rows.length, table.headers.length).setValues(rows);
}
