/**
 * 予定の URL を組み立てる。Google の公式文書にない方法なので、
 * Calendar API を使えない時だけ使う
 */
function buildEventUrl(calendarId, event) {
  const eventId = event.getId().split('@')[0];
  const eid = Utilities.base64EncodeWebSafe(`${eventId} ${calendarId}`).replace(/=+$/, '');
  return `https://www.google.com/calendar/event?eid=${eid}`;
}

function logEventUrls() {
  const calendar = CalendarApp.getDefaultCalendar();
  const start = new Date();
  const end = new Date(start);
  end.setDate(end.getDate() + 30);

  calendar.getEvents(start, end).forEach((event) => {
    console.log(`${event.getTitle()} ${buildEventUrl(calendar.getId(), event)}`);
  });
}
