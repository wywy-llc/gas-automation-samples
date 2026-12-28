import assert from 'node:assert/strict';
import { test } from 'node:test';
import vm from 'node:vm';
import { loadGas, plain } from './load.js';

const DAY = 24 * 60 * 60 * 1000;

function fakeMessage({ id = '1', from = 'info@example.com', to = 'me@example.com', subject = '件名', daysAgo = 0 }) {
  const date = new Date(Date.now() - daysAgo * DAY);
  return {
    getId: () => id,
    getFrom: () => from,
    getTo: () => to,
    getSubject: () => subject,
    getDate: () => date,
  };
}

const fakeGmail = (messages) => ({
  search: () => [{}],
  getMessagesForThreads: () => [messages],
});

test('問い合わせ: 値が次の行に続くメールから、項目を取り出す', () => {
  const gas = loadGas('inquiry-mail-to-sheet/Code.gs');
  const body = [
    'WEBサイトからお問い合わせがありました。',
    '名前：',
    '        ABC株式会社',
    'メールアドレス：',
    '        yamada@example.com',
    '電話番号：',
    '        090-1234-5678',
    'ご質問：',
    '        1 行目',
    '        2 行目',
  ].join('\r\n');
  assert.deepEqual(plain(gas.parseInquiry_(body)), {
    名前: 'ABC株式会社',
    メールアドレス: 'yamada@example.com',
    電話番号: '090-1234-5678',
    ご質問: '1 行目\n2 行目',
  });
});

test('問い合わせ: 項目が欠けたメールは、空の値になる', () => {
  const gas = loadGas('inquiry-mail-to-sheet/Code.gs');
  assert.deepEqual(plain(gas.parseInquiry_('名前: 山田\nご質問: 見積の相談')), {
    名前: '山田',
    メールアドレス: '',
    電話番号: '',
    ご質問: '見積の相談',
  });
});

test('問い合わせ: 項目名に括弧などの記号が入っていても、値を取り出す', () => {
  const gas = loadGas('inquiry-mail-to-sheet/Code.gs');
  const fields = ['お名前(必須)', 'ご予算[万円]', '電話・FAX?', 'ご質問'];
  vm.runInContext(`FIELDS.splice(0, FIELDS.length, ...${JSON.stringify(fields)})`, gas);
  const body = ['お名前(必須)：', '山田', 'ご予算[万円]: 50', '電話・FAX?：', '090-1234-5678', 'ご質問：', '見積の相談'];
  assert.deepEqual(plain(gas.parseInquiry_(body.join('\n'))), {
    'お名前(必須)': '山田',
    'ご予算[万円]': '50',
    '電話・FAX?': '090-1234-5678',
    ご質問: '見積の相談',
  });
});

test('問い合わせ: 数式と先頭の 0 を、文字のまま入れる', () => {
  const gas = loadGas('inquiry-mail-to-sheet/Code.gs');
  assert.equal(gas.toSafeText_('=1+1'), "'=1+1");
  assert.equal(gas.toSafeText_('090-1234-5678'), "'090-1234-5678");
  assert.equal(gas.toSafeText_('山田'), '山田');
});

test('メール転送: 差出人・期間・宛先が条件に合うメールだけを、古い順に返す', () => {
  const messages = [
    fakeMessage({ id: '新しい' }),
    fakeMessage({ id: '1 日前', daysAgo: 1 }),
    fakeMessage({ id: '古い', daysAgo: 5 }),
    fakeMessage({ id: '返信', from: 'other@example.com' }),
    fakeMessage({ id: '転送済み', to: 'tanaka@example.com' }),
  ];
  const gas = loadGas('gmail-forward/Code.gs', { GmailApp: fakeGmail(messages) });
  assert.deepEqual(plain(gas.findTargetMessages_().map((m) => m.getId())), ['1 日前', '新しい']);
});

test('会議の参加者: 足す人と外す人を出し、主催者・会議室・シートにない予定には触らない', () => {
  const organizer = { email: 'me@example.com', organizer: true, self: true };
  const events = [
    {
      id: 'a',
      summary: 'MTG 定例',
      organizer: { email: 'me@example.com', self: true },
      attendees: [organizer, { email: 'room@example.com', resource: true }, { email: 'old@example.com' }],
    },
    {
      id: 'b',
      summary: 'MTG シートにない予定',
      organizer: { email: 'me@example.com', self: true },
      attendees: [organizer, { email: 'keep@example.com' }],
    },
  ];
  const gas = loadGas('meeting-guests/Code.gs', {
    Calendar: { Events: { list: () => ({ items: events }) } },
  });
  gas.readTable_ = () => [
    ['a', ' New@Example.com ', '新人'],
    ['a', 'me@example.com', '主催者'],
  ];
  const plans = plain(gas.planChanges_());
  assert.equal(plans.length, 1);
  assert.deepEqual(plans[0].added, ['new@example.com']);
  assert.deepEqual(plans[0].removed, ['old@example.com']);
});

test('見積依頼: page 側の検査を通らない値を、サーバー側で断る', () => {
  const gas = loadGas('estimate-form/Code.gs');
  gas.getProducts_ = () => [['ノート', 150]];
  const valid = { company: 'サンプル商事', email: 'a@example.com', product: 'ノート', quantity: '1' };
  assert.throws(() => gas.submitRequest({ ...valid, company: ' ' }), /会社名/);
  assert.throws(() => gas.submitRequest({ ...valid, email: 'a@' }), /メールアドレス/);
  assert.throws(() => gas.submitRequest({ ...valid, product: '存在しない' }), /商品/);
  assert.throws(() => gas.submitRequest({ ...valid, quantity: '1.5' }), /数量/);
});

function loadOpenAi(responses) {
  const calls = [];
  const gas = loadGas('openai-in-sheets/Code.gs', {
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => 'test-key' }) },
    Utilities: { sleep: () => {} },
    UrlFetchApp: {
      fetch: (url, request) => {
        calls.push(JSON.parse(request.payload));
        const [code, body] = responses[calls.length - 1];
        return { getResponseCode: () => code, getContentText: () => JSON.stringify(body) };
      },
    },
  });
  return { gas, calls };
}

const completed = {
  status: 'completed',
  output: [{ type: 'reasoning' }, { type: 'message', content: [{ type: 'output_text', text: '不具合' }] }],
};
const question = { instructions: '分類', question: '画面が真っ白', model: 'test-model' };

test('OpenAI: 混雑の応答の後に送り直し、回答の文章だけを返す', () => {
  const { gas, calls } = loadOpenAi([[429, {}], [200, completed]]);
  assert.equal(gas.askOpenAi_(question), '不具合');
  assert.equal(calls.length, 2);
  assert.equal(calls[0].store, false);
});

test('OpenAI: 直らない誤りは送り直さず、理由を投げる', () => {
  const { gas, calls } = loadOpenAi([[404, { error: { message: 'model not found' } }]]);
  assert.throws(() => gas.askOpenAi_(question), /model not found/);
  assert.equal(calls.length, 1);
});
