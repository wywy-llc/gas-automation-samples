// ===== この 4 つを、自分の業務に合わせて直す =====
const RECIPIENTS = ['tanaka@example.com']; // 転送先。複数なら , で区切って足す
const SENDER = 'info@example.com'; // このアドレスから届いたメールを転送する
const SUBJECT_KEYWORD = ''; // 件名に含む言葉。絞り込まないなら '' のまま
const SEARCH_DAYS = 2; // 何日前までのメールを調べるか

const PROPERTY_KEY = 'FORWARDED_IDS';
const MAX_SAVED_IDS = 400; // 1 つのプロパティに保存できる 9 KB に収める

/** 条件に合うメールのうち、まだ転送していないものを転送する */
function forwardMatchingEmails() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) {
    console.log('前の実行が続いているため、終了します。');
    return;
  }

  try {
    const properties = PropertiesService.getScriptProperties();
    const forwardedIds = JSON.parse(properties.getProperty(PROPERTY_KEY) || '[]');
    const messages = findTargetMessages_().filter(
      (message) => !forwardedIds.includes(message.getId())
    );
    console.log(`転送するメール: ${messages.length} 件`);

    for (const message of messages) {
      if (MailApp.getRemainingDailyQuota() < RECIPIENTS.length) {
        console.warn('今日の送信の上限に達しました。残りは次の実行で転送します。');
        return;
      }
      message.forward(RECIPIENTS.join(','));

      // 途中で止まっても二重に送らないよう、1 通ごとに記録する
      forwardedIds.push(message.getId());
      properties.setProperty(PROPERTY_KEY, JSON.stringify(forwardedIds.slice(-MAX_SAVED_IDS)));
      console.log(`転送しました: ${message.getSubject()}`);
    }
  } finally {
    lock.releaseLock();
  }
}

/** 転送せずに、対象になるメールの件名だけをログに出す */
function previewTargets() {
  const messages = findTargetMessages_();
  console.log(`条件に合うメール: ${messages.length} 件`);
  messages.forEach((message) => console.log(`${message.getDate()} ${message.getSubject()}`));
}

/** 検索はスレッドの単位で返るので、メール 1 通ごとに条件を確かめる */
function findTargetMessages_() {
  const query = `from:(${SENDER}) newer_than:${SEARCH_DAYS}d`;
  const oldest = Date.now() - SEARCH_DAYS * 24 * 60 * 60 * 1000;
  const threads = GmailApp.search(query, 0, 50);
  return GmailApp.getMessagesForThreads(threads)
    .flat()
    .filter((message) => {
      const isForwarded = RECIPIENTS.some((recipient) => message.getTo().includes(recipient));
      return (
        message.getFrom().includes(SENDER) &&
        message.getSubject().includes(SUBJECT_KEYWORD) &&
        message.getDate().getTime() >= oldest &&
        !isForwarded // 転送したメールを、もう一度転送しない
      );
    })
    .sort((a, b) => a.getDate() - b.getDate());
}
