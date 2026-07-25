/**
 * 塾の受講予約 受付スクリプト (Google Apps Script)
 *
 * 【事前準備】
 * 1. このスクリプトを新しいGoogleスプレッドシートの「拡張機能 > Apps Script」に貼り付ける
 * 2. 下の CONFIG を自分の値に書き換える
 * 3. 「デプロイ > 新しいデプロイ」→ 種類「ウェブアプリ」
 *    - 実行するユーザー: 自分
 *    - アクセスできるユーザー: 全員
 *    → 発行されたURLをLIFF側のフォームから呼び出す
 */

const CONFIG = {
  // LINE Messaging APIチャネルの「チャネルアクセストークン(長期)」
  LINE_CHANNEL_ACCESS_TOKEN: 'YOUR_CHANNEL_ACCESS_TOKEN',

  // 通知を受け取りたい管理者のLINEユーザーID(自分宛にBotから1度メッセージを送ると
  // Webhookのeventで確認できます。もしくはLINE公式アカウントの管理画面から確認)
  ADMIN_LINE_USER_ID: 'ADMIN_USER_ID',

  // ログを書き込むシート名(存在しない場合は自動作成)
  SHEET_NAME: '予約受付ログ',
};

/**
 * LIFFフォームからのPOSTを受け取るエンドポイント
 * リクエストボディ例:
 * {
 *   "studentName": "山田太郎",
 *   "lineUserId": "U1234...",
 *   "date": "2026-07-28",
 *   "time": "16:00",
 *   "course": "数学 個別指導"
 * }
 */
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    // 1. スプレッドシートに記録
    appendToSheet(data);

    // 2. 管理者にLINE通知
    notifyAdmin(data);

    return ContentService
      .createTextOutput(JSON.stringify({ result: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ result: 'error', message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function appendToSheet(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    sheet.appendRow(['受付日時', '生徒名', 'LINE ID', '希望日', '希望時間', 'コース']);
  }

  sheet.appendRow([
    new Date(),
    data.studentName || '',
    data.lineUserId || '',
    data.date || '',
    data.time || '',
    data.course || '',
  ]);
}

function notifyAdmin(data) {
  const message =
    '📩 新しい受講予約が入りました\n' +
    `生徒名: ${data.studentName || '未入力'}\n` +
    `希望日: ${data.date || '未入力'}\n` +
    `希望時間: ${data.time || '未入力'}\n` +
    `コース: ${data.course || '未入力'}`;

  const url = 'https://api.line.me/v2/bot/message/push';
  const payload = {
    to: CONFIG.ADMIN_LINE_USER_ID,
    messages: [{ type: 'text', text: message }],
  };

  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + CONFIG.LINE_CHANNEL_ACCESS_TOKEN,
    },
    payload: JSON.stringify(payload),
  });
}
