const SHEET_NAME = '質問';
const HEADERS = ['指示', '質問', 'モデル', '回答', '状態'];
const DEFAULT_MODEL = 'gpt-6-luna';
const MAX_OUTPUT_TOKENS = 1000; // 1 行あたりの費用の上限になる
const TIME_LIMIT_MS = 5 * 60 * 1000; // GAS は 6 分で止まるので、その前に終える

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('AI')
    .addItem('質問シートを作る', 'createQuestionSheet')
    .addItem('選んだ行に回答する', 'answerSelectedRows')
    .addToUi();
}

function createQuestionSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (spreadsheet.getSheetByName(SHEET_NAME)) return;
  const sheet = spreadsheet.insertSheet(SHEET_NAME);
  sheet.getRange(1, 1, 2, HEADERS.length).setValues([
    HEADERS,
    ['問い合わせを「見積」「不具合」「その他」のどれか 1 語に分類してください。', '画面が真っ白になります', DEFAULT_MODEL, '', ''],
  ]);
  sheet.setFrozenRows(1);
}

/** 選んだ行を上から順に処理し、1 行ごとに結果を書く */
function answerSelectedRows() {
  const startedAt = Date.now();
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== SHEET_NAME) {
    throw new Error(`「${SHEET_NAME}」シートで、行を選んでから実行してください。`);
  }

  const selected = sheet.getActiveRange();
  const firstRow = Math.max(selected.getRow(), 2);
  for (let row = firstRow; row <= selected.getLastRow(); row++) {
    if (Date.now() - startedAt > TIME_LIMIT_MS) {
      SpreadsheetApp.getActiveSpreadsheet().toast(`${row} 行目から、もう一度実行してください。`);
      return;
    }
    const [instructions, question, model, , status] = sheet
      .getRange(row, 1, 1, HEADERS.length)
      .getValues()[0];
    if (!question || status === '完了') continue; // 済んだ行に、もう一度費用をかけない

    const result = sheet.getRange(row, 4, 1, 2);
    try {
      const answer = askOpenAi_({ instructions, question, model: model || DEFAULT_MODEL });
      result.setValues([[toSafeText_(answer), '完了']]);
    } catch (error) {
      result.setValues([['', `失敗: ${error.message}`]]);
    }
    SpreadsheetApp.flush();
  }
}

/** Responses API に 1 件の質問を送り、回答の文章を返す */
function askOpenAi_({ instructions, question, model }) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('OPENAI_API_KEY');
  if (!apiKey) throw new Error('スクリプト プロパティに OPENAI_API_KEY がありません。');

  const request = {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: `Bearer ${apiKey}` },
    payload: JSON.stringify({
      model,
      instructions: String(instructions),
      input: String(question),
      max_output_tokens: MAX_OUTPUT_TOKENS,
      reasoning: { effort: 'none' }, // 分類や要約では、考える時間と費用を省く
      store: false, // 回答を OpenAI の側に保存させない
    }),
    muteHttpExceptions: true,
  };

  const response = fetchWithRetry_('https://api.openai.com/v1/responses', request);
  const body = JSON.parse(response.getContentText());
  if (response.getResponseCode() !== 200) throw new Error(body.error.message);
  if (body.status !== 'completed') throw new Error('回答が途中で切れました。上限を増やしてください。');

  return body.output
    .filter((item) => item.type === 'message')
    .flatMap((item) => item.content)
    .filter((content) => content.type === 'output_text')
    .map((content) => content.text)
    .join('');
}

/** 混雑 (429) と一時的な障害 (5xx) の時だけ、間隔を倍にして送り直す */
function fetchWithRetry_(url, request, maxRetries = 3) {
  for (let attempt = 0; ; attempt++) {
    const response = UrlFetchApp.fetch(url, request);
    const code = response.getResponseCode();
    if ((code !== 429 && code < 500) || attempt === maxRetries) return response;
    Utilities.sleep(2 ** attempt * 1000);
  }
}

function toSafeText_(text) {
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}
