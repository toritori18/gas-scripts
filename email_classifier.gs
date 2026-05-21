/**
 * email_classifier.gs
 * 「要処理」ラベルの未読メールをClaude APIで分類し、スプレッドシートへ記録・Slack通知する
 */

// 定数
var LABEL_TODO      = '要処理';
var LABEL_DONE      = '処理済み';
var SHEET_MAIL_LOG  = 'メールログ';
var SHEET_ERROR_LOG = 'エラーログ';
var CLAUDE_MODEL    = 'claude-haiku-4-5-20251001';
var CLAUDE_API_URL  = 'https://api.anthropic.com/v1/messages';

// -------------------------------------------------------
// メイン処理
// -------------------------------------------------------
function classifyEmails() {
  var props       = PropertiesService.getScriptProperties();
  var claudeApiKey  = props.getProperty('CLAUDE_API_KEY');
  var slackWebhook  = props.getProperty('SLACK_WEBHOOK_URL');

  // APIキーが未設定の場合は処理を中断する
  if (!claudeApiKey) {
    logError(null, 'CLAUDE_API_KEY がスクリプトプロパティに設定されていません。');
    return;
  }
  if (!slackWebhook) {
    logError(null, 'SLACK_WEBHOOK_URL がスクリプトプロパティに設定されていません。');
    return;
  }

  // 「要処理」ラベルを取得する
  var todoLabel = GmailApp.getUserLabelByName(LABEL_TODO);
  if (!todoLabel) {
    logError(null, 'ラベル「' + LABEL_TODO + '」が見つかりません。Gmailで作成してください。');
    return;
  }

  // 「処理済み」ラベルを取得または作成する
  var doneLabel = GmailApp.getUserLabelByName(LABEL_DONE);
  if (!doneLabel) {
    doneLabel = GmailApp.createLabel(LABEL_DONE);
    Logger.log('ラベル「' + LABEL_DONE + '」を新規作成しました。');
  }

  // 「要処理」ラベルのスレッド一覧を取得する
  var threads = todoLabel.getThreads();
  if (threads.length === 0) {
    Logger.log('処理対象のメールはありません。');
    return;
  }

  Logger.log('処理対象スレッド数：' + threads.length);

  threads.forEach(function(thread) {
    // スレッド内の未読メッセージのみを対象にする
    var messages = thread.getMessages().filter(function(msg) {
      return msg.isUnread();
    });

    messages.forEach(function(message) {
      try {
        processMessage(message, thread, todoLabel, doneLabel, claudeApiKey, slackWebhook);
      } catch (e) {
        logError(message, 'メッセージ処理中にエラーが発生しました：' + e.message);
      }
    });
  });

  Logger.log('classifyEmails の処理がすべて完了しました。');
}

// -------------------------------------------------------
// 1件のメッセージを処理する
// -------------------------------------------------------
function processMessage(message, thread, todoLabel, doneLabel, claudeApiKey, slackWebhook) {
  var subject  = message.getSubject();
  var sender   = message.getFrom();
  var body     = message.getPlainBody();
  var receivedAt = message.getDate();

  Logger.log('処理中：' + subject);

  // 本文が長すぎる場合は先頭2000文字に切り詰める（APIコスト節約）
  var truncatedBody = body.length > 2000 ? body.substring(0, 2000) + '…（以下省略）' : body;

  // Claude API でメールを分類・要約する
  var result = classifyWithClaude(truncatedBody, subject, claudeApiKey);

  // スプレッドシートのメールログに記録する
  logToSheet(SHEET_MAIL_LOG, [
    Utilities.formatDate(receivedAt, Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm'),
    sender,
    subject,
    result.category,
    result.summary
  ]);

  // Slack に通知する
  notifySlack(slackWebhook, sender, subject, result.category, result.summary);

  // 「処理済み」ラベルを追加し「要処理」ラベルを外す
  thread.addLabel(doneLabel);
  thread.removeLabel(todoLabel);

  // 既読にする
  message.markRead();

  Logger.log('処理完了：' + subject + ' → ' + result.category);
}

// -------------------------------------------------------
// Claude API を呼び出してメールを分類・要約する
// 戻り値：{ category: '分類', summary: '要約' }
// -------------------------------------------------------
function classifyWithClaude(body, subject, apiKey) {
  var prompt = [
    'あなたはメール分類アシスタントです。以下のメールを読み、2つの情報を返してください。',
    '',
    '【分類ルール】',
    '次の4つのカテゴリのうち最も適切なものを1つ選んでください：',
    '- クレーム：苦情・不満・クレームに関するメール',
    '- 質問：問い合わせ・確認・質問に関するメール',
    '- 注文：商品・サービスの注文・申込みに関するメール',
    '- その他：上記以外のメール',
    '',
    '【出力形式】必ず以下のJSON形式のみで返してください。説明文は不要です。',
    '{"category":"分類結果","summary":"メール内容の要約（50文字以内）"}',
    '',
    '件名：' + subject,
    '本文：',
    body
  ].join('\n');

  var payload = {
    model: CLAUDE_MODEL,
    max_tokens: 256,
    messages: [
      { role: 'user', content: prompt }
    ]
  };

  var options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': apiKey,
      'anthropic-version': '2023-06-01'
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  var response = UrlFetchApp.fetch(CLAUDE_API_URL, options);
  var statusCode = response.getResponseCode();

  if (statusCode !== 200) {
    throw new Error('Claude API エラー (HTTP ' + statusCode + ')：' + response.getContentText());
  }

  var responseJson = JSON.parse(response.getContentText());
  var text = responseJson.content[0].text.trim();

  // JSONブロック（```json ... ```）で返ってきた場合も考慮して抽出する
  var jsonMatch = text.match(/\{[\s\S]*\}/);
  if (!jsonMatch) {
    throw new Error('Claude API のレスポンスからJSONを抽出できませんでした：' + text);
  }

  var result = JSON.parse(jsonMatch[0]);

  // 想定外のカテゴリが返ってきた場合は「その他」に補正する
  var validCategories = ['クレーム', '質問', '注文', 'その他'];
  if (validCategories.indexOf(result.category) === -1) {
    result.category = 'その他';
  }

  return {
    category: result.category,
    summary:  result.summary || ''
  };
}

// -------------------------------------------------------
// Slack Incoming Webhook で通知する
// -------------------------------------------------------
function notifySlack(webhookUrl, sender, subject, category, summary) {
  // カテゴリに応じて絵文字を変える
  var emoji = { 'クレーム': ':rotating_light:', '質問': ':question:', '注文': ':package:', 'その他': ':email:' };
  var icon  = emoji[category] || ':email:';

  var text = [
    icon + ' *新着メール通知*',
    '*件名：* ' + subject,
    '*送信者：* ' + sender,
    '*分類：* ' + category,
    '*要約：* ' + summary
  ].join('\n');

  var payload = { text: text };

  var options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  var response = UrlFetchApp.fetch(webhookUrl, options);
  if (response.getResponseCode() !== 200) {
    throw new Error('Slack 通知エラー (HTTP ' + response.getResponseCode() + ')：' + response.getContentText());
  }

  Logger.log('Slack 通知を送信しました：' + subject);
}

// -------------------------------------------------------
// スプレッドシートの指定シートに1行追記する
// sheetName が存在しない場合は自動作成してヘッダーを付ける
// -------------------------------------------------------
function logToSheet(sheetName, rowData) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    // メールログ用ヘッダーを設定する
    if (sheetName === SHEET_MAIL_LOG) {
      var header = sheet.getRange(1, 1, 1, 5);
      header.setValues([['受信日時', '送信者', '件名', '分類', '要約']]);
      header.setFontWeight('bold');
      header.setBackground('#34A853');
      header.setFontColor('#FFFFFF');
    }
    // エラーログ用ヘッダーを設定する
    if (sheetName === SHEET_ERROR_LOG) {
      var errHeader = sheet.getRange(1, 1, 1, 3);
      errHeader.setValues([['発生日時', '件名', 'エラー内容']]);
      errHeader.setFontWeight('bold');
      errHeader.setBackground('#EA4335');
      errHeader.setFontColor('#FFFFFF');
    }
  }

  sheet.appendRow(rowData);
}

// -------------------------------------------------------
// エラーをエラーログシートに記録する
// -------------------------------------------------------
function logError(message, errorText) {
  Logger.log('[ERROR] ' + errorText);

  var subject = message ? message.getSubject() : '（メール取得前のエラー）';
  var now     = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm:ss');

  logToSheet(SHEET_ERROR_LOG, [now, subject, errorText]);
}

// -------------------------------------------------------
// 5分おきに classifyEmails を実行するトリガーを登録する
// ※ GASエディタでこの関数を一度だけ手動実行してください。
//   以降は5分おきに自動でメール分類処理が走ります。
// -------------------------------------------------------
function setIntervalTrigger() {
  // 同名トリガーが重複しないよう既存トリガーを先に削除する
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'classifyEmails') {
      ScriptApp.deleteTrigger(trigger);
      Logger.log('既存トリガーを削除しました。');
    }
  });

  // 5分おきのタイムベーストリガーを登録する
  ScriptApp.newTrigger('classifyEmails')
    .timeBased()
    .everyMinutes(5)
    .create();

  Logger.log('5分おきのトリガーを登録しました。');
}
