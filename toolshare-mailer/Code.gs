function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const { type, email, name, itemName, returnDate, howto, photoUrl } = data; // scheduledReturnDate は doPost では不要になったため削除

    if (!email || !name || !itemName) {
      throw new Error('必要なパラメータが不足しています。');
    }

    switch (type) {
      case 'borrow':
        sendBorrowEmail(email, name, returnDate, itemName, howto, photoUrl);
        break;
      case 'return':
        sendReturnEmail(email, name, itemName);
        break;
      // case 'reminder': は日次トリガー関数に移行したため削除
      default:
        throw new Error(`不明なtype: ${type}`);
    }

    return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ error: error.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function sendBorrowEmail(email, name, returnDate, itemName, howto, photoUrl) {
  const body = `${name}さん\n\n機材「${itemName}」を貸出しました。\n返却期日は ${new Date(returnDate).toLocaleDateString()} です。\n\n使い方：${howto}\n写真：${photoUrl}\n\nよろしくお願いします。`;
  GmailApp.sendEmail(email, '【貸出確認】機材貸出完了のお知らせ', body);
}

function sendReturnEmail(email, name, itemName) {
  const body = `${name}さん\n\n機材「${itemName}」の返却を確認しました。\n\nご利用ありがとうございました。`;
  GmailApp.sendEmail(email, '【返却確認】機材返却のお知らせ', body);
}

// 新しい関数: 返却期日前日通知メール
function sendUpcomingReturnReminderEmail(email, name, scheduledReturnDate, itemName) {
  const body = `${name}さん\n\n機材「${itemName}」の返却期日が明日（${scheduledReturnDate.toLocaleDateString()}）に迫っています。\nお忘れなく返却をお願いします。\n\nご協力よろしくお願いいたします。`;
  GmailApp.sendEmail(email, '【返却リマインダー】機材返却期日のご案内 (明日まで)', body);
}

// リネームされた関数: 返却期日超過通知メール
function sendOverdueReminderEmail(email, name, scheduledReturnDate, itemName) {
  const body = `${name}さん\n\n機材「${itemName}」の返却期限（${scheduledReturnDate.toLocaleDateString()}）を過ぎています。\nお手数ですが速やかに返却をお願いします。\n\nご協力よろしくお願いいたします。`;
  GmailApp.sendEmail(email, '【返却催促】機材返却期日のご案内 (期限超過)', body);
}

// 以下は、Apps Scriptの管理画面から「トリガー」を開き、sendDailyReturnRemindersを毎日決まった時間（例: 毎朝9時）に実行するよう設定してください。
function sendDailyReturnReminders() {
  const sheetId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || 'YOUR_SPREADSHEET_ID';
  const ss = SpreadsheetApp.openById(sheetId);
  const year = new Date().getFullYear();
  const historySheet = ss.getSheetByName(`貸出履歴_${year}`);
  if (!historySheet) return;

  const data = historySheet.getDataRange().getValues();
  const headers = data[0];
  const returnDateCol = headers.indexOf('返却期日');
  const returnDateActualCol = headers.indexOf('返却日'); // 実際の返却日
  const emailCol = headers.indexOf('メールアドレス');
  const nameCol = headers.indexOf('氏名');
  const itemCol = headers.indexOf('品名');
  const statusCol = headers.indexOf('ステータス');

  // 今日の日付を深夜0時に設定
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  // 明日の日付を深夜0時に設定
  const tomorrow = new Date(today);
  tomorrow.setDate(today.getDate() + 1);
  tomorrow.setHours(0, 0, 0, 0);

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const scheduledReturnDate = new Date(row[returnDateCol]);
    // 比較のため、返却期日も深夜0時に設定
    scheduledReturnDate.setHours(0, 0, 0, 0);

    const actualReturnDate = row[returnDateActualCol]; // 返却されていれば日付が入る
    const status = row[statusCol]; // '貸出中'など

    // '貸出中'で、かつまだ返却されていない（返却日が空欄）項目のみを処理
    if (status === '貸出中' && !actualReturnDate) {
      const email = row[emailCol];
      const name = row[nameCol];
      const itemName = row[itemCol];

      // 返却期日が明日の場合（前日通知）
      if (scheduledReturnDate.getTime() === tomorrow.getTime()) {
        sendUpcomingReturnReminderEmail(email, name, scheduledReturnDate, itemName);
      }

      // 返却期日が今日より前の場合（期日超過通知）
      if (scheduledReturnDate.getTime() < today.getTime()) {
        sendOverdueReminderEmail(email, name, scheduledReturnDate, itemName);
      }
    }
  }
}