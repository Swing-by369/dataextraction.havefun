/**
 * 営業提案AI ジェネレーター (Google Apps Script 版)
 * ------------------------------------------------------------
 * 「営業先ターゲット企業リスト」スプレッドシートに企業名とURLを追加すると、
 *   1. その企業のホームページを自動で読み込み（スクレイピング）
 *   2. Claude API で「想定されるIT課題」と「提案アイデア3つ」を自動生成
 *   3. 同じ行に結果を自動で書き込み
 * までを自動で行います。
 *
 * セットアップ手順は README.md を参照してください。
 */

// ========================= 設定（ここだけ必要に応じて変更） =========================

// 自社（提案の軸）のホームページ。料金・サービス内容の判断材料として毎回読み込みます。
const SELF_HOMEPAGE_URL = 'https://swing-by369.github.io/homepage.havefun/';

// 自社サービスの説明（ホームページが読めなかった場合のフォールセーフ。適宜書き換えOK）
const SELF_COMPANY_PROFILE =
  '当社は「AI導入支援」と「システム開発（業務システム・Web開発・自動化）」を主力サービスとする会社です。' +
  '生成AIの業務活用、社内データ活用、DX推進、既存業務の自動化・効率化などを得意としています。';

// 使用する Claude モデル。
//   高品質重視: 'claude-opus-4-8'
//   バランス  : 'claude-sonnet-4-6'  （おすすめ・デフォルト）
//   低コスト  : 'claude-haiku-4-5-20251001'
const CLAUDE_MODEL = 'claude-sonnet-4-6';

// 自動実行の間隔（分）。最小は1。
const AUTO_RUN_INTERVAL_MINUTES = 5;

// 出力する列のヘッダー名（順番に右へ追加されます）
const OUT_HEADERS = ['想定されるIT課題', '提案アイデア①', '提案アイデア②', '提案アイデア③', 'ステータス', '生成日時'];

// ホームページから読み取るテキストの最大文字数（トークン量・コスト調整用）
const MAX_PAGE_CHARS = 6000;

// ===================================================================================

/**
 * スプレッドシートを開いたときにカスタムメニューを追加する（自動実行されます）。
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🤖 営業提案AI')
    .addItem('① APIキーを設定', 'setupApiKey')
    .addSeparator()
    .addItem('② 未処理の企業を分析する', 'processNewCompanies')
    .addItem('（全企業をやり直す）', 'reprocessAllCompanies')
    .addSeparator()
    .addItem('▶ 自動実行をONにする', 'enableAutoRun')
    .addItem('■ 自動実行をOFFにする', 'disableAutoRun')
    .addToUi();
}

/**
 * Claude の API キーを入力し、安全な場所（スクリプトプロパティ）に保存する。
 */
function setupApiKey() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt(
    'Claude API キーの設定',
    'Anthropic の API キー（sk-ant- で始まる文字列）を貼り付けてください。',
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const key = res.getResponseText().trim();
  if (!key) {
    ui.alert('キーが空でした。設定を中止しました。');
    return;
  }
  PropertiesService.getScriptProperties().setProperty('ANTHROPIC_API_KEY', key);
  ui.alert('APIキーを保存しました。これで「② 未処理の企業を分析する」が使えます。');
}

/**
 * 未処理（IT課題が空欄）の企業だけを分析する。自動実行でもこの関数が呼ばれます。
 */
function processNewCompanies() {
  runAnalysis_(false);
}

/**
 * すべての企業を、すでに結果があっても作り直す。
 */
function reprocessAllCompanies() {
  runAnalysis_(true);
}

/**
 * メイン処理。
 * @param {boolean} force すでに結果があっても再生成するか
 */
function runAnalysis_(force) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!apiKey) {
    safeAlert_('先にメニューの「① APIキーを設定」を実行してください。');
    return;
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  const values = sheet.getDataRange().getValues();
  if (values.length === 0) return;

  // --- ヘッダー行・列を自動検出 ---
  const layout = detectLayout_(values);
  if (!layout) {
    safeAlert_('「企業名」と「URL」の見出し行が見つかりませんでした。1行目付近に見出しがあるか確認してください。');
    return;
  }

  // --- 出力列を用意（無ければヘッダー行に追加） ---
  const outCols = ensureOutputColumns_(sheet, layout.headerRow, values[layout.headerRow]);

  // 自社情報を1回だけ取得（毎回の実行で最新を反映）
  const selfInfo = buildSelfInfo_();

  let processed = 0;
  let failed = 0;
  const lastRow = sheet.getLastRow();

  for (let r = layout.headerRow + 1; r < values.length; r++) {
    const rowNum = r + 1; // シート上の行番号（1始まり）
    const company = String(values[r][layout.nameCol] || '').trim();
    const url = String(values[r][layout.urlCol] || '').trim();

    if (!company && !url) continue;       // 空行はスキップ
    if (!url) continue;                    // URLが無い行はスキップ

    // すでに結果がある場合、force でなければスキップ
    const existing = sheet.getRange(rowNum, outCols.issueCol + 1).getValue();
    if (!force && String(existing).trim() !== '') continue;

    // ステータスを「処理中」に
    sheet.getRange(rowNum, outCols.statusCol + 1).setValue('処理中…');
    SpreadsheetApp.flush();

    try {
      const pageText = fetchPageText_(url);
      const result = analyzeCompany_(apiKey, company, url, pageText, selfInfo);

      sheet.getRange(rowNum, outCols.issueCol + 1).setValue(result.it_issues);
      sheet.getRange(rowNum, outCols.idea1Col + 1).setValue(result.ideas[0] || '');
      sheet.getRange(rowNum, outCols.idea2Col + 1).setValue(result.ideas[1] || '');
      sheet.getRange(rowNum, outCols.idea3Col + 1).setValue(result.ideas[2] || '');
      sheet.getRange(rowNum, outCols.statusCol + 1).setValue('完了');
      sheet.getRange(rowNum, outCols.dateCol + 1).setValue(new Date());
      processed++;
    } catch (e) {
      sheet.getRange(rowNum, outCols.statusCol + 1).setValue('エラー: ' + e.message);
      failed++;
    }
    SpreadsheetApp.flush();
  }

  safeAlert_('分析が完了しました。\n生成: ' + processed + '件 / エラー: ' + failed + '件');
}

/**
 * 見出し行と、企業名列・URL列の位置を自動検出する。
 */
function detectLayout_(values) {
  const maxScan = Math.min(values.length, 15);
  for (let r = 0; r < maxScan; r++) {
    let nameCol = -1, urlCol = -1;
    for (let c = 0; c < values[r].length; c++) {
      const cell = String(values[r][c] || '').toLowerCase();
      if (nameCol === -1 && (cell.indexOf('company_name') >= 0 || cell.indexOf('企業名') >= 0 || cell.indexOf('会社名') >= 0)) {
        nameCol = c;
      }
      if (urlCol === -1 && (cell.indexOf('url') >= 0 || cell.indexOf('ホームページ') >= 0 || cell.indexOf('サイト') >= 0)) {
        urlCol = c;
      }
    }
    if (nameCol >= 0 && urlCol >= 0) {
      return { headerRow: r, nameCol: nameCol, urlCol: urlCol };
    }
  }
  return null;
}

/**
 * 出力列を確認し、無ければ見出し行の右に追加する。各列のインデックス（0始まり）を返す。
 */
function ensureOutputColumns_(sheet, headerRowIdx, headerValues) {
  const headerRowNum = headerRowIdx + 1;
  const cols = {};
  const keyMap = ['issueCol', 'idea1Col', 'idea2Col', 'idea3Col', 'statusCol', 'dateCol'];

  // 既存の出力列を探す
  let nextCol = headerValues.length; // 既存データの右端の次（0始まり index）
  // 末尾の空セルを詰める
  while (nextCol > 0 && String(headerValues[nextCol - 1] || '').trim() === '') nextCol--;

  for (let i = 0; i < OUT_HEADERS.length; i++) {
    let found = -1;
    for (let c = 0; c < headerValues.length; c++) {
      if (String(headerValues[c] || '').trim() === OUT_HEADERS[i]) { found = c; break; }
    }
    if (found === -1) {
      found = nextCol;
      sheet.getRange(headerRowNum, found + 1).setValue(OUT_HEADERS[i]);
      sheet.getRange(headerRowNum, found + 1).setFontWeight('bold');
      headerValues[found] = OUT_HEADERS[i];
      nextCol++;
    }
    cols[keyMap[i]] = found;
  }
  return cols;
}

/**
 * 指定URLのページを取得し、HTMLタグを除いたテキストを返す。
 */
function fetchPageText_(url) {
  const resp = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: { 'User-Agent': 'Mozilla/5.0 (compatible; SalesProposalBot/1.0)' }
  });
  const code = resp.getResponseCode();
  if (code >= 400) {
    throw new Error('ページ取得に失敗 (HTTP ' + code + ')');
  }
  return htmlToText_(resp.getContentText());
}

/**
 * HTML をざっくりプレーンテキスト化する。
 */
function htmlToText_(html) {
  let text = html
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/\s+/g, ' ')
    .trim();
  if (text.length > MAX_PAGE_CHARS) text = text.substring(0, MAX_PAGE_CHARS);
  return text;
}

/**
 * 自社情報を組み立てる（ホームページのテキスト + プロフィール文）。
 */
function buildSelfInfo_() {
  let homepageText = '';
  try {
    homepageText = fetchPageText_(SELF_HOMEPAGE_URL);
  } catch (e) {
    homepageText = '（ホームページを取得できませんでした）';
  }
  return SELF_COMPANY_PROFILE + '\n\n【自社ホームページの内容（料金・サービス）】\n' + homepageText;
}

/**
 * Claude API を呼び出して、IT課題と提案アイデア3つを生成する。
 * @return {{it_issues: string, ideas: string[]}}
 */
function analyzeCompany_(apiKey, company, url, pageText, selfInfo) {
  const prompt =
    'あなたは法人向けITソリューションの優秀な営業コンサルタントです。\n' +
    '以下の「自社情報」を提案の軸として、「営業先企業」に対する営業提案の骨子を作成してください。\n\n' +
    '====================\n' +
    '【自社情報（この会社のサービスを売り込みます）】\n' + selfInfo + '\n\n' +
    '====================\n' +
    '【営業先企業】\n' +
    '企業名: ' + company + '\n' +
    'URL: ' + url + '\n' +
    '--- ホームページから取得したテキスト ---\n' +
    (pageText || '（テキストを取得できませんでした。企業名から推測してください）') + '\n' +
    '====================\n\n' +
    '次の2点を、営業先企業の事業内容を踏まえて具体的に作成してください。\n' +
    '1. この企業が抱えていそうな「想定されるIT課題」（2〜3文で具体的に）\n' +
    '2. 自社が提案できる「具体的な提案アイデア」を3つ（各アイデアは1〜2文。自社サービスと結びつけ、相手のメリットが分かるように）\n\n' +
    '必ず以下のJSON形式のみで出力してください（前後に説明文やマークダウンの```を付けないこと）:\n' +
    '{"it_issues": "想定されるIT課題の文章", "ideas": ["提案アイデア1", "提案アイデア2", "提案アイデア3"]}';

  const payload = {
    model: CLAUDE_MODEL,
    max_tokens: 1200,
    messages: [{ role: 'user', content: prompt }]
  };

  const resp = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: {
      'x-api-key': apiKey,
      'anthropic-version': '2023-06-01'
    },
    payload: JSON.stringify(payload)
  });

  const code = resp.getResponseCode();
  const body = resp.getContentText();
  if (code !== 200) {
    throw new Error('Claude APIエラー (HTTP ' + code + '): ' + body.substring(0, 200));
  }

  const data = JSON.parse(body);
  const text = (data.content && data.content[0] && data.content[0].text) ? data.content[0].text : '';
  return parseResult_(text);
}

/**
 * Claude の応答テキストから JSON を取り出してパースする（多少崩れても拾えるようにする）。
 */
function parseResult_(text) {
  let jsonStr = text.trim();
  // ```json ... ``` で囲まれていたら中身を取り出す
  const fence = jsonStr.match(/```(?:json)?\s*([\s\S]*?)```/);
  if (fence) jsonStr = fence[1].trim();
  // 最初の { から最後の } までを取り出す
  const start = jsonStr.indexOf('{');
  const end = jsonStr.lastIndexOf('}');
  if (start >= 0 && end > start) jsonStr = jsonStr.substring(start, end + 1);

  try {
    const obj = JSON.parse(jsonStr);
    return {
      it_issues: String(obj.it_issues || '').trim(),
      ideas: Array.isArray(obj.ideas) ? obj.ideas.map(function (x) { return String(x).trim(); }) : []
    };
  } catch (e) {
    // パースできなかった場合は本文をそのまま課題欄に入れる
    return { it_issues: text.trim(), ideas: [] };
  }
}

// ========================= 自動実行（トリガー）の管理 =========================

/**
 * 一定間隔で processNewCompanies を実行するトリガーをONにする。
 */
function enableAutoRun() {
  disableAutoRun(); // 二重登録を防ぐ
  ScriptApp.newTrigger('processNewCompanies')
    .timeBased()
    .everyMinutes(AUTO_RUN_INTERVAL_MINUTES)
    .create();
  safeAlert_(AUTO_RUN_INTERVAL_MINUTES + '分ごとの自動実行をONにしました。\n企業を追加すると自動で提案が生成されます。');
}

/**
 * 自動実行トリガーをすべて削除する。
 */
function disableAutoRun() {
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'processNewCompanies') {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }
  if (removed > 0) safeAlert_('自動実行をOFFにしました。');
}

/**
 * UI が使えない実行（トリガー経由など）でもエラーにならない alert。
 */
function safeAlert_(msg) {
  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    Logger.log(msg); // トリガー実行時は UI が無いのでログに出す
  }
}
