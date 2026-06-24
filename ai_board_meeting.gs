// ============================================================
// AI取締役会システム - Google Apps Script MVP
// ============================================================
// 【使い方】
// 1. Googleスプレッドシートを開く
// 2. 拡張機能 > Apps Script にこのコードを貼り付ける
// 3. メニュー「🤖 AI取締役会」>「シート初期化」を実行
// 4. メニュー「🤖 AI取締役会」>「APIキー設定」でキーを登録
// 5. データ行を選択して「選択行のAIを実行」を押す
// ============================================================

// ---------- 列番号の定義（1始まり）----------
var COL = {
  ID: 1,
  PARENT_ID: 2,
  INPUT: 3,
  AI: 4,
  ROLE: 5,
  RESPONSE: 6,
  STATUS: 7,
  CREATED_AT: 8,
  SUMMARY: 9
};

var SHEET_NAME = 'AI取締役会';

// ============================================================
// メニュー追加（スプレッドシートを開いたとき自動実行）
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🤖 AI取締役会')
    .addItem('▶ 選択行のAIを実行', 'runSelectedRow')
    .addSeparator()
    .addItem('📋 シート初期化（初回のみ実行）', 'initSheet')
    .addSeparator()
    .addItem('⚙️ APIキー設定', 'showApiKeyDialog')
    .addItem('🔑 APIキー確認', 'checkApiKeys')
    .addToUi();
}

// ============================================================
// シート初期化（初回のみ実行）
// ============================================================
function initSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  // ヘッダー行
  var headers = [
    'ID', '親ID', '入力内容', 'AI選択', '役割',
    '回答', 'ステータス', '作成日時', '全体文脈サマリー'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  // ヘッダースタイル
  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#1a73e8');
  headerRange.setFontColor('#ffffff');
  headerRange.setFontWeight('bold');
  headerRange.setHorizontalAlignment('center');
  sheet.setFrozenRows(1);

  // 列幅
  sheet.setColumnWidth(COL.ID, 50);
  sheet.setColumnWidth(COL.PARENT_ID, 60);
  sheet.setColumnWidth(COL.INPUT, 280);
  sheet.setColumnWidth(COL.AI, 110);
  sheet.setColumnWidth(COL.ROLE, 80);
  sheet.setColumnWidth(COL.RESPONSE, 380);
  sheet.setColumnWidth(COL.STATUS, 100);
  sheet.setColumnWidth(COL.CREATED_AT, 160);
  sheet.setColumnWidth(COL.SUMMARY, 380);

  // テキスト折り返し設定（入力・回答・サマリー列）
  sheet.getRange(2, COL.INPUT, 200).setWrap(true);
  sheet.getRange(2, COL.RESPONSE, 200).setWrap(true);
  sheet.getRange(2, COL.SUMMARY, 200).setWrap(true);

  // サンプルデータ1行目
  sheet.getRange(2, COL.INPUT).setValue('境町の高齢者向け食・健康事業を考えたい');
  sheet.getRange(2, COL.AI).setValue('ChatGPT');
  sheet.getRange(2, COL.ROLE).setValue('企画');

  SpreadsheetApp.getUi().alert(
    '✅ シートを初期化しました！\n\n' +
    '次のステップ:\n' +
    '1.「APIキー設定」でAPIキーを登録してください\n' +
    '2. 2行目を選択して「選択行のAIを実行」を試してください'
  );
}

// ============================================================
// APIキー設定ダイアログ
// ============================================================
function showApiKeyDialog() {
  var ui = SpreadsheetApp.getUi();
  var props = PropertiesService.getScriptProperties();

  var result1 = ui.prompt(
    'APIキー設定 (1/3) - OpenAI',
    'OpenAI API Keyを入力してください（sk-... で始まるキー）:\n※ スキップする場合は空欄のままOKを押してください',
    ui.ButtonSet.OK_CANCEL
  );
  if (result1.getSelectedButton() !== ui.Button.OK) return;
  if (result1.getResponseText().trim()) {
    props.setProperty('OPENAI_API_KEY', result1.getResponseText().trim());
  }

  var result2 = ui.prompt(
    'APIキー設定 (2/3) - Anthropic (Claude)',
    'Anthropic API Keyを入力してください（sk-ant-... で始まるキー）:\n※ スキップする場合は空欄のままOKを押してください',
    ui.ButtonSet.OK_CANCEL
  );
  if (result2.getSelectedButton() !== ui.Button.OK) return;
  if (result2.getResponseText().trim()) {
    props.setProperty('ANTHROPIC_API_KEY', result2.getResponseText().trim());
  }

  var result3 = ui.prompt(
    'APIキー設定 (3/3) - Gemini',
    'Gemini API Keyを入力してください（AIzaSy... で始まるキー）:\n※ スキップする場合は空欄のままOKを押してください',
    ui.ButtonSet.OK_CANCEL
  );
  if (result3.getSelectedButton() !== ui.Button.OK) return;
  if (result3.getResponseText().trim()) {
    props.setProperty('GEMINI_API_KEY', result3.getResponseText().trim());
  }

  ui.alert('✅ APIキーを保存しました！');
}

// ============================================================
// APIキー確認（設定済みかどうか確認）
// ============================================================
function checkApiKeys() {
  var props = PropertiesService.getScriptProperties();
  var openai = props.getProperty('OPENAI_API_KEY') ? '✅ 設定済み' : '❌ 未設定';
  var anthropic = props.getProperty('ANTHROPIC_API_KEY') ? '✅ 設定済み' : '❌ 未設定';
  var gemini = props.getProperty('GEMINI_API_KEY') ? '✅ 設定済み' : '❌ 未設定';

  SpreadsheetApp.getUi().alert(
    'APIキーの状態:\n\n' +
    'ChatGPT (OpenAI): ' + openai + '\n' +
    'Claude (Anthropic): ' + anthropic + '\n' +
    'Gemini (Google): ' + gemini
  );
}

// ============================================================
// メイン実行：選択行のAIを呼び出す
// ============================================================
function runSelectedRow() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) {
    SpreadsheetApp.getUi().alert(
      '「AI取締役会」シートが見つかりません。\n' +
      'メニューから「シート初期化」を先に実行してください。'
    );
    return;
  }

  var row = sheet.getActiveCell().getRow();
  if (row <= 1) {
    SpreadsheetApp.getUi().alert('2行目以降のデータ行を選択してから実行してください。');
    return;
  }

  var rowData = sheet.getRange(row, 1, 1, 9).getValues()[0];
  var input    = String(rowData[COL.INPUT - 1] || '').trim();
  var aiChoice = String(rowData[COL.AI - 1] || '').trim();
  var role     = String(rowData[COL.ROLE - 1] || '').trim();
  var parentId = String(rowData[COL.PARENT_ID - 1] || '').trim();

  if (!input) {
    SpreadsheetApp.getUi().alert('「入力内容」（C列）に内容を入力してから実行してください。');
    return;
  }
  if (!aiChoice) {
    SpreadsheetApp.getUi().alert('「AI選択」（D列）に AI名を入力してください。\n（例: ChatGPT / Claude / Gemini）');
    return;
  }

  // ID自動採番
  if (!rowData[COL.ID - 1]) {
    sheet.getRange(row, COL.ID).setValue(row - 1);
  }

  // ステータスを処理中に変更
  sheet.getRange(row, COL.STATUS).setValue('⏳ 処理中...');
  SpreadsheetApp.flush();

  try {
    // 親の文脈を取得
    var parentCtx = getParentContext(sheet, parentId);

    // 直前のサマリーを取得
    var latestSummary = getLatestSummary(sheet, row);

    // AIへのプロンプトを組み立て
    var prompt = buildPrompt(input, role, parentCtx, latestSummary);

    // AI呼び出し
    var response = dispatchAI(aiChoice, prompt);

    // 結果を書き込む
    sheet.getRange(row, COL.RESPONSE).setValue(response);
    sheet.getRange(row, COL.STATUS).setValue('✅ 完了');
    sheet.getRange(row, COL.CREATED_AT).setValue(Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss'));

    // 全体文脈サマリーを更新
    updateContextSummary(sheet, row, input, response, latestSummary, role, aiChoice);

    SpreadsheetApp.getUi().alert('✅ AIの回答が完了しました！\n（F列に回答、I列にサマリーが記入されました）');

  } catch (e) {
    sheet.getRange(row, COL.STATUS).setValue('❌ エラー');
    sheet.getRange(row, COL.RESPONSE).setValue('【エラー】' + e.message);
    SpreadsheetApp.getUi().alert('❌ エラーが発生しました:\n\n' + e.message);
  }
}

// ============================================================
// AIへのディスパッチ（AI名から呼び出し先を選ぶ）
// ============================================================
function dispatchAI(aiChoice, prompt) {
  var lower = aiChoice.toLowerCase();
  if (lower.indexOf('chatgpt') >= 0 || lower.indexOf('openai') >= 0 || lower.indexOf('gpt') >= 0) {
    return callChatGPT(prompt, 'gpt-4o');
  }
  if (lower.indexOf('claude') >= 0 || lower.indexOf('anthropic') >= 0) {
    return callClaude(prompt);
  }
  if (lower.indexOf('gemini') >= 0 || lower.indexOf('google') >= 0) {
    return callGemini(prompt);
  }
  throw new Error(
    '「' + aiChoice + '」は認識できないAI名です。\n' +
    '「ChatGPT」「Claude」「Gemini」のいずれかを入力してください。'
  );
}

// ============================================================
// プロンプト組み立て
// ============================================================
function buildPrompt(input, role, parentCtx, latestSummary) {
  var roleMap = {
    '企画': 'あなたはビジネス企画の専門家です。創造的で実現可能なアイデアや事業プランを具体的に提案してください。',
    '批判': 'あなたは厳格なビジネスアナリストです。提案のリスク・収益性の問題・実現上の障壁を率直かつ具体的に指摘してください。',
    '調査': 'あなたは市場調査の専門家です。関連する事例・データ・市場動向を踏まえた分析を提供してください。',
    '統合': 'あなたは経験豊富なファシリテーターです。これまでの議論を整理し、合意点・対立点・次のアクションを明確にまとめてください。'
  };

  var roleDesc = roleMap[role] || ('あなたは「' + (role || 'ビジネス') + '」の専門家です。');
  var parts = [roleDesc, ''];

  if (latestSummary) {
    parts.push('【これまでの議論の全体サマリー】');
    parts.push(latestSummary);
    parts.push('');
  }

  if (parentCtx) {
    parts.push('【直前の発言（参考）】');
    parts.push('入力: ' + parentCtx.input);
    parts.push('回答: ' + parentCtx.response);
    parts.push('');
  }

  parts.push('【あなたへの依頼】');
  parts.push(input);
  parts.push('');
  parts.push('上記の文脈と役割を踏まえて、具体的・実践的に回答してください。');

  return parts.join('\n');
}

// ============================================================
// 親行の文脈を取得（親IDで検索）
// ============================================================
function getParentContext(sheet, parentId) {
  if (!parentId) return null;

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;

  var data = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][COL.ID - 1]) === parentId) {
      return {
        input: String(data[i][COL.INPUT - 1] || ''),
        response: String(data[i][COL.RESPONSE - 1] || '')
      };
    }
  }
  return null;
}

// ============================================================
// 直前のサマリーを取得（現在行より前の最新のもの）
// ============================================================
function getLatestSummary(sheet, currentRow) {
  for (var r = currentRow - 1; r >= 2; r--) {
    var val = sheet.getRange(r, COL.SUMMARY).getValue();
    if (val && String(val).trim()) {
      return String(val).trim();
    }
  }
  return '';
}

// ============================================================
// 全体文脈サマリーを更新（Chief AI処理）
// ============================================================
function updateContextSummary(sheet, row, input, response, prevSummary, role, aiName) {
  var summaryPrompt = [
    'あなたはAI取締役会の議事録係です。',
    '以下の情報をもとに、全体文脈サマリーを800〜1200字で更新してください。',
    '',
    '【前回のサマリー】',
    prevSummary || '（初回のためサマリーはまだありません）',
    '',
    '【今回追加された発言】',
    'AI: ' + aiName + ' ／ 役割: ' + role,
    '入力: ' + input,
    '回答: ' + response,
    '',
    '【出力形式】以下の項目を含む新しいサマリーを800〜1200字で作成してください:',
    '■ 現在の議題',
    '■ これまでの主要な意見',
    '■ 決定事項',
    '■ 未解決論点',
    '■ 重要な反論・リスク',
    '■ 次に検証すべきこと',
    '',
    '※ 文字数を800〜1200字に収めること。'
  ].join('\n');

  try {
    var props = PropertiesService.getScriptProperties();
    var newSummary = '';

    // コスト節約のため、サマリー更新はgpt-4o-miniを優先使用
    if (props.getProperty('OPENAI_API_KEY')) {
      newSummary = callChatGPT(summaryPrompt, 'gpt-4o-mini');
    } else if (props.getProperty('ANTHROPIC_API_KEY')) {
      newSummary = callClaude(summaryPrompt);
    } else if (props.getProperty('GEMINI_API_KEY')) {
      newSummary = callGemini(summaryPrompt);
    }

    if (newSummary) {
      sheet.getRange(row, COL.SUMMARY).setValue(newSummary);
    }
  } catch (e) {
    // サマリー更新失敗はログのみ（メイン処理の成功には影響させない）
    console.log('サマリー更新エラー: ' + e.message);
    sheet.getRange(row, COL.SUMMARY).setValue('サマリー更新エラー: ' + e.message);
  }
}

// ============================================================
// ChatGPT API呼び出し（OpenAI）
// ============================================================
function callChatGPT(prompt, model) {
  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty('OPENAI_API_KEY');
  if (!apiKey) {
    throw new Error('OpenAI API Keyが未設定です。メニュー「APIキー設定」から登録してください。');
  }

  var payload = {
    model: model || 'gpt-4o',
    messages: [{ role: 'user', content: prompt }],
    max_tokens: 2000,
    temperature: 0.7
  };

  var options = {
    method: 'post',
    headers: {
      'Authorization': 'Bearer ' + apiKey,
      'Content-Type': 'application/json'
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  var res = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', options);
  var json = JSON.parse(res.getContentText());

  if (json.error) {
    throw new Error('OpenAI APIエラー: ' + json.error.message);
  }
  return json.choices[0].message.content;
}

// ============================================================
// Claude API呼び出し（Anthropic）
// ============================================================
function callClaude(prompt) {
  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty('ANTHROPIC_API_KEY');
  if (!apiKey) {
    throw new Error('Anthropic API Keyが未設定です。メニュー「APIキー設定」から登録してください。');
  }

  var payload = {
    model: 'claude-sonnet-4-6',
    max_tokens: 2000,
    messages: [{ role: 'user', content: prompt }]
  };

  var options = {
    method: 'post',
    headers: {
      'x-api-key': apiKey,
      'anthropic-version': '2023-06-01',
      'Content-Type': 'application/json'
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', options);
  var json = JSON.parse(res.getContentText());

  if (json.error) {
    throw new Error('Anthropic APIエラー: ' + json.error.message);
  }
  return json.content[0].text;
}

// ============================================================
// Gemini API呼び出し（Google）
// ============================================================
function callGemini(prompt) {
  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('Gemini API Keyが未設定です。メニュー「APIキー設定」から登録してください。');
  }

  var url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=' + apiKey;
  var payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: { maxOutputTokens: 2000, temperature: 0.7 }
  };

  var options = {
    method: 'post',
    headers: { 'Content-Type': 'application/json' },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  var res = UrlFetchApp.fetch(url, options);
  var json = JSON.parse(res.getContentText());

  if (json.error) {
    throw new Error('Gemini APIエラー: ' + json.error.message);
  }
  return json.candidates[0].content.parts[0].text;
}
