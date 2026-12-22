// Google Apps Script: 備品貸出システム

// --- グローバル定数の定義 ---
// スプレッドシートのID (あなたのIDに置き換えてください)
// 設定値（GASの「プロジェクトの設定 > スクリプト プロパティ」での設定を推奨）
const SCRIPT_PROPS = PropertiesService.getScriptProperties();
const SPREADSHEET_ID = SCRIPT_PROPS.getProperty('SPREADSHEET_ID') || 'YOUR_SPREADSHEET_ID';
const MAILER_WEBHOOK_URL = SCRIPT_PROPS.getProperty('MAILER_WEBHOOK_URL') || 'YOUR_MAILER_WEBHOOK_URL';
const ALLOWED_DOMAIN = SCRIPT_PROPS.getProperty('ALLOWED_DOMAIN') || '@example.ac.jp';
// 管理者（教務補佐員・教員等）のメールアドレス一覧（スクリプトプロパティ ADMIN_EMAILS にカンマ区切りでも設定可）
const ADMIN_EMAILS = (SCRIPT_PROPS.getProperty('ADMIN_EMAILS') || 'admin@example.ac.jp')
  .split(',')
  .map(e => e.trim())
  .filter(Boolean);

// シート名
const EQ_SHEET_PREFIX_L = '機材リスト_L';
const EQ_SHEET_PREFIX_S = '機材リスト_S';

// カラム名の定義（これらはスプレッドシートのヘッダー名と完全に一致させる必要があります）
// ★重要: ウェブアプリで直接利用する、かつ必須のカラムのみを定義。
const EQUIPMENT_COLUMNS = {
 ID: 'ID',
 STATUS: 'ステータス',
 NAME: '機材名',
 RENTAL_PERIOD: '貸出期間', // ★★★ ここを '貸出期間' に再修正 ★★★
 HOW_TO_USE: '使い方',
 PHOTO_URL: '写真',
 QR_CODE: 'QRコード'
 // 機材シートの '保管場所' と 'カテゴリ' はウェブアプリで直接利用しないため、ここでは定義しない
};

// 履歴シートのカラム名の定義 - ★あなたのシートに合わせて正確な名称を確認してください！
// ★重要: 履歴に記録する本当に必要な情報のみを定義。
const HISTORY_COLUMNS = {
 TIMESTAMP: 'タイムスタンプ',
 RETURN_PERIOD: '返却期日', // ★このカラムに返却予定日を記録します
 LOCK_FLAG: 'ロックフラグ',
 RESPONSIBLE: '担当者',
 RETURN_DATE: '返却日', // ★このカラムは返却日を記録するものです
 EMAIL: 'メールアドレス',
 NAME: '氏名',
 ID: 'ID',
 ITEM_NAME: '品名',
 STATUS: 'ステータス',
 HOW_TO_USE: '使い方',
 PHOTO: '写真',        
 QR_CODE: 'QRコード'   
};

// 貸出期間の許容される表記（全角・半角混在を考慮）
const RENTAL_PERIOD_ONE_WEEK_VARIANTS = ['１週間', '1週間'];
const RENTAL_PERIOD_ONE_DAY_VARIANTS = ['１日', '1日'];


// --- 汎用ヘルパー関数 ---

/**
* 指定されたシートからヘッダー行とデータ行を取得します。
* シート名に基づいてヘッダーの行インデックスを固定します。
* @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象のシートオブジェクト
* @returns {{headers: string[], dataRows: any[][], headerRowIndex: number}} ヘッダー、データ行、ヘッダーの行インデックス
* @throws {Error} ヘッダー行にデータが存在しない場合
*/
function getSheetDataFixedHeaders(sheet) {
 const sheetName = sheet.getName();
 let headerRowIndex;

 // ★機材シートのヘッダー行インデックスは 1 (2行目) です
 if (sheetName.startsWith('貸出履歴_')) {
   headerRowIndex = 0; // 履歴シートは1行目 (インデックス0)
 } else if (sheetName.startsWith(EQ_SHEET_PREFIX_L) || sheetName.startsWith(EQ_SHEET_PREFIX_S)) {
   headerRowIndex = 1; // 機材シートは2行目 (インデックス1)
 } else {
   throw new Error(`未知のシートタイプ: ${sheetName}。ヘッダーの行を特定できません。`);
 }

 const allValues = sheet.getDataRange().getValues();

 if (allValues.length <= headerRowIndex) {
   throw new Error(`シート '${sheetName}' に十分な行がありません。ヘッダー行 ${headerRowIndex + 1} が存在しません。`);
 }

 // ヘッダー行の値を取得。結合セルの場合、最初のセルに値があり、他は空になることを考慮し、トリムする
 const headers = allValues[headerRowIndex].map(h => typeof h === 'string' ? h.trim() : h);
 const dataRows = allValues.slice(headerRowIndex + 1);
  return { headers, dataRows, headerRowIndex };
}

/**
* カラムインデックスのマップを作成します。
* @param {string[]} headers - ヘッダーの配列
* @param {object} columnDefinitions - 期待されるカラム名の定義オブジェクト (例: EQUIPMENT_COLUMNS)
* @returns {object} カラム名とそのインデックスのマッピング
* @throws {Error} 必須カラムが見つからない場合
*/
function getColumnIndices(headers, columnDefinitions) {
 const indices = {};
 const missingColumns = [];

 for (const key in columnDefinitions) {
   const colName = columnDefinitions[key];
   const index = headers.indexOf(colName);
   if (index === -1) {
     missingColumns.push(colName);
   }
   indices[key] = index;
 }

 if (missingColumns.length > 0) {
   throw new Error(`シートの必要なカラムが見つかりません: ${missingColumns.join(', ')}。ヘッダーを確認してください。`);
 }
 return indices;
}

/**
* 貸出期間の文字列を解析し、ルールに基づいて調整された返却日を計算します。
* @param {string} loanPeriod - 機材シートの「貸出期間」の文字列
* @param {Date} startDate - 計算の基準となる日付 (通常は現在時刻)
* @returns {Date | null} 計算・調整された返却日、またはnull
*/
function calculateReturnDateFromPeriod(loanPeriod, startDate) {
 const now = new Date(startDate);
 let returnDate = new Date(now);
 let periodFound = false;

 if (typeof loanPeriod === 'string') {
   const trimmedPeriod = loanPeriod.trim();

   if (RENTAL_PERIOD_ONE_DAY_VARIANTS.some(v => trimmedPeriod === v)) {
     returnDate.setDate(returnDate.getDate() + 1);
     periodFound = true;
   } else if (RENTAL_PERIOD_ONE_WEEK_VARIANTS.some(v => trimmedPeriod === v)) {
     returnDate.setDate(returnDate.getDate() + 7);
     periodFound = true;
   } else {
       const dayMatch = trimmedPeriod.match(/(\d+|[０-９]+)\s*日/);
       const weekMatch = trimmedPeriod.match(/(\d+|[０-９]+)\s*週間/);

       if (dayMatch && dayMatch[1]) {
           const numStr = convertFullWidthToHalfWidth(dayMatch[1]);
           const num = parseInt(numStr, 10);
           if (!isNaN(num)) {
               returnDate.setDate(returnDate.getDate() + num);
               periodFound = true;
           }
       } else if (weekMatch && weekMatch[1]) {
           const numStr = convertFullWidthToHalfWidth(weekMatch[1]);
           const num = parseInt(numStr, 10);
           if (!isNaN(num)) {
               returnDate.setDate(returnDate.getDate() + (num * 7));
               periodFound = true;
           }
       }
   }
 }

 // 期間が認識された場合のみ、日付調整関数を呼び出す
 return periodFound ? adjustReturnDate(returnDate) : null;
}

/**
* 返却日をルール（17時、非週末、非祝日）に従って調整する新しい補助関数
* @param {Date} date - 調整対象の日付オブジェクト
* @returns {Date} 調整後の日付オブジェクト
*/
function adjustReturnDate(date) {
  // 日本の祝日カレンダーを取得
  const calendarId = 'ja.japanese#holiday@group.v.calendar.google.com';
  const calendar = CalendarApp.getCalendarById(calendarId);

  // まず時刻を17:00:00に設定
  date.setHours(17, 0, 0, 0);

  // その日が土日または祝日である限り、1日ずつ前にずらす
  while (true) {
    const dayOfWeek = date.getDay(); // 0=日曜, 6=土曜
    const isWeekend = (dayOfWeek === 0 || dayOfWeek === 6);
    const isHoliday = (calendar.getEventsForDay(date).length > 0);

    if (isWeekend || isHoliday) {
      // 日付を1日前に設定
      date.setDate(date.getDate() - 1);
    } else {
      // 平日になったらループを抜ける
      break;
    }
  }
  return date;
}

// 全角数字を半角数字に変換するヘルパー関数
function convertFullWidthToHalfWidth(str) {
 return str.replace(/[０-９]/g, function(s) {
   return String.fromCharCode(s.charCodeAt(0) - 0xFEE0);
 });
}


// --- ここからメイン関数定義 ---

// function doGet(e) {
//  const page = e.parameter.page;

//  if (page === 'terms') {
//    return HtmlService.createHtmlOutputFromFile('terms')
//      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
//  }

//  const t = HtmlService.createTemplateFromFile('index');
//  t.message = 'Toolshare';
//  t.id = e.parameter.id || '';
//  return t.evaluate()
//    .addMetaTag('viewport', 'width=device-width')
//    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
// }

 function doGet(e) {
   const page = e.parameter.page;
 
   if (page === 'terms') {
     return HtmlService.createHtmlOutputFromFile('terms')
       .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
   }
 
   const t = HtmlService.createTemplateFromFile('index');
   t.message = 'Toolshare';
   t.id = e.parameter.id || '';
   t.termsUrl = ScriptApp.getService().getUrl() + '?page=terms';
   return t.evaluate()
     .addMetaTag('viewport', 'width=device-width')
     .setXFrameOptionsMode(HtmlService.XFrameOptionsMode. ALLOWALL);
 }

// PeopleAPI（デプロイ時、実行者をユーザーにする）
function getUserInfo() {
 try {
   const email = Session.getActiveUser().getEmail();
   if (!email.endsWith(ALLOWED_DOMAIN)) {
     throw new Error('not authorized');
   }

   const profile = People.People.get("people/me", { personFields: "names,emailAddresses" });
   const name = (profile.names && profile.names.length > 0)
     ? profile.names[0].displayName
     : "氏名未登録";

   const isOwner = ADMIN_EMAILS.includes(email);

   return { email, name, isOwner };
 } catch (e) {
   return {
     error: `【重要】このページは、学内アカウントでログインしているブラウザでのみ使用できます。Chromeで「xxxx${ALLOWED_DOMAIN}」にログインしてから読み込んでください。`
   };
 }
}

/**
* 指定された機材IDのデータを取得し、返却期日を計算して返します。
* @param {string} id - 機材ID
* @returns {Object} { sheetName: string, headers: string[], rowData: Object, headerRowIndex: number, calculatedReturnDate: string } または { error: string }
*/
function getEquipmentData(id) {
 // ★追加: idが渡されているか最初にチェック
 if (!id) {
   return { error: '機材IDが指定されていません。QRコードを再度読み込んでください。' };
 }
 Logger.log('getEquipmentData が受け取ったID: ' + id);

 const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

 const prefix = id.charAt(0);
 const sheetName = prefix === 'L' ? EQ_SHEET_PREFIX_L : (prefix === 'S' ? EQ_SHEET_PREFIX_S : null);

 Logger.log('取得ID: ' + id);
 Logger.log('対象シート: ' + sheetName);

 if (!sheetName) return { error: '無効なIDです。' };

 const sheet = ss.getSheetByName(sheetName);
 Logger.log(`DEBUG: Attempting to get sheet by name: ${sheetName}`);
 if (!sheet) {
     Logger.log(`DEBUG: Sheet '${sheetName}' not found. Returning error.`);
     return { error: `機材シート '${sheetName}' が見つかりません。` };
 }
  try {
   Logger.log(`DEBUG: Sheet '${sheet.getName()}' found. Proceeding to getSheetDataFixedHeaders.`);
   const { headers, dataRows, headerRowIndex } = getSheetDataFixedHeaders(sheet);
   // 機材シートのカラムインデックスを取得 (必須カラムのみチェック)
   const eqIndices = getColumnIndices(headers, EQUIPMENT_COLUMNS);

   // デバッグログ追加
   Logger.log('取得されたヘッダー: ' + JSON.stringify(headers));
   Logger.log('EQUIPMENT_COLUMNSのインデックス: ' + JSON.stringify(eqIndices));
   Logger.log('貸出期間のインデックス (eqIndices.RENTAL_PERIOD): ' + eqIndices.RENTAL_PERIOD);


   const row = dataRows.find(r => r[eqIndices.ID] === id);

   if (!row) {
     Logger.log('該当IDの行が見つかりません: ' + id);
     return { error: '該当IDが見つかりません。' };
   }

   const rowData = {};
   for (const key in EQUIPMENT_COLUMNS) {
       // eqIndices[key] が -1 でないことを確認してから値を設定
       if (eqIndices[key] !== -1) {
           rowData[EQUIPMENT_COLUMNS[key]] = row[eqIndices[key]];
       } else {
           // スプレッドシートに存在しないカラムは空で埋める (またはエラーをログ)
           rowData[EQUIPMENT_COLUMNS[key]] = '';
           Logger.log(`Warning: EQUIPMENT_COLUMNSに定義されたカラム '${EQUIPMENT_COLUMNS[key]}' がスプレッドシートヘッダーに見つかりませんでした。`);
       }
   }
  
   Logger.log('取得データ: ' + JSON.stringify(rowData));
   // デバッグログ追加
   Logger.log('rowData[EQUIPMENT_COLUMNS.RENTAL_PERIOD]: ' + rowData[EQUIPMENT_COLUMNS.RENTAL_PERIOD]);
   Logger.log('rowData[EQUIPMENT_COLUMNS.STATUS]: ' + rowData[EQUIPMENT_COLUMNS.STATUS]);


   const currentStatus = rowData[EQUIPMENT_COLUMNS.STATUS];

   // ステータスが「貸出可」「貸出中」以外の場合は、統一されたエラーを返して処理を中断
   if (currentStatus !== '貸出可' && currentStatus !== '貸出中') {
       return { error: 'この機材は現在、貸出できません。' };
   }

   // ステータスに応じた返却期日の決定ロジック
   if (currentStatus === '貸出中') {
     Logger.log('ステータスは「貸出中」です。履歴から返却期日を取得します。'); // ★追加
     const historyReturnDateResult = getReturnDateFromHistory(id);
     Logger.log('getReturnDateFromHistory の結果: ' + JSON.stringify(historyReturnDateResult)); // ★追加

     if (historyReturnDateResult.returnDate) {
         calculatedReturnDate = Utilities.formatDate(historyReturnDateResult.returnDate, Session.getScriptTimeZone(), 'yyyy-MM-dd 17:00');
         Logger.log('貸出中 - calculatedReturnDate (履歴から): ' + calculatedReturnDate); // ★追加
     } else {
         Logger.log(`Warning: 貸出中だが履歴から返却期日が取得できませんでした (ID: ${id})`);
         calculatedReturnDate = '貸出中のため履歴確認';
         Logger.log('貸出中 - calculatedReturnDate (履歴なし): ' + calculatedReturnDate); // ★追加
     }
   } else { // 貸出可の場合、デフォルトの返却期日を計算
     Logger.log('ステータスは「貸出可」です。貸出期間から返却期日を計算します。'); // ★追加
     const loanPeriod = rowData[EQUIPMENT_COLUMNS.RENTAL_PERIOD];
     const returnDateObj = calculateReturnDateFromPeriod(loanPeriod, new Date());
     Logger.log('calculateReturnDateFromPeriod の結果: ' + returnDateObj); // ★追加
    
     if (returnDateObj) {
         calculatedReturnDate = Utilities.formatDate(returnDateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd 17:00');
         Logger.log('貸出可 - calculatedReturnDate (計算): ' + calculatedReturnDate); // ★追加
     } else {
         calculatedReturnDate = '貸出期間不明';
         Logger.log(`Warning: 貸出期間が認識できませんでした (ID: ${id}, 期間: ${loanPeriod})`);
         Logger.log('貸出可 - calculatedReturnDate (計算失敗): ' + calculatedReturnDate); // ★追加
     }
   }

   let borrowerName = '';
   let borrowerEmail = '';

   if (currentStatus === '貸出中') {
     const { headers: histHeaders, dataRows: histDataRows } = getSheetDataFixedHeaders(ss.getSheetByName(`貸出履歴_${new Date().getFullYear()}`));
     const histColIndices = getColumnIndices(histHeaders, HISTORY_COLUMNS);

     for (let i = histDataRows.length - 1; i >= 0; i--) {
       const row = histDataRows[i];
       if (
         row[histColIndices.ID] === id &&
         row[histColIndices.STATUS] === '貸出中' &&
         !row[histColIndices.RETURN_DATE]
       ) {
         borrowerName = row[histColIndices.NAME] || '';
         borrowerEmail = row[histColIndices.EMAIL] || '';
         break;
       }
     }
   }

   return { sheetName, headers, rowData, headerRowIndex, calculatedReturnDate, borrowerName, borrowerEmail };
 } catch (e) {
     Logger.log('getEquipmentData エラー: ' + e.message);
     return { error: `機材シートデータの取得エラー: ${e.message}` };
 }

}

/**
* 貸出中の機材の返却期日を履歴シートから取得します。
* @param {string} id 機材ID
* @returns {object} 返却期日を含むオブジェクト、またはエラー
*/
function getReturnDateFromHistory(id) {
 const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
 const year = new Date().getFullYear();
 const historySheet = ss.getSheetByName(`貸出履歴_${year}`);

 if (!historySheet) {
   Logger.log('貸出履歴シートが見つかりません。');
   return { error: '貸出履歴が見つかりません。', returnDate: null };
 }

 try {
   const { headers: histHeaders, dataRows: histDataRows } = getSheetDataFixedHeaders(historySheet);
   const histColIndices = getColumnIndices(histHeaders, HISTORY_COLUMNS);

   for (let i = histDataRows.length - 1; i >= 0; i--) {
     const row = histDataRows[i];
     // IDが一致し、かつ返却日が空のレコードを探す (最新の貸出中のレコード)
     if (row[histColIndices.ID] === id && row[histColIndices.STATUS] === '貸出中' && !row[histColIndices.RETURN_DATE]) {
       return { returnDate: row[histColIndices.RETURN_PERIOD] }; // RETURN_PERIOD (返却期日) を返す
     }
   }
   return { returnDate: null };
 } catch (e) {
     Logger.log('getReturnDateFromHistory エラー: ' + e.message);
     return { error: '貸出履歴の取得中にエラーが発生しました。', returnDate: null };
 }
}


function ensureHistorySheet(year) {
 const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
 const sheetName = `貸出履歴_${year}`;
 let sheet = ss.getSheetByName(sheetName);

 if (!sheet) {
   sheet = ss.insertSheet(sheetName);
   // 新規作成時の履歴シートヘッダーは1行目 (インデックス0)
   // HISTORY_COLUMNS に定義されたカラムのみを設定
   const headers = Object.values(HISTORY_COLUMNS);
   sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
 }

 return sheetName;
}

/**
* 履歴シートにログを記録する関数 (共通化)
* @param {string} equipmentId - 機材ID
* @param {string} action - アクション（例: '貸出', '返却', 'ロック解除'）
* @param {string} userEmail - 操作を行ったユーザーのメールアドレス
* @param {string} userName - 操作を行ったユーザーの氏名
* @param {string} [selectedReturnDate=null] - ユーザーが選択した返却予定日 (貸出アクション時のみ)
*/
function logHistory(equipmentId, action, userEmail, userName, selectedReturnDate = null) {
 const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

 const year = new Date().getFullYear();
 const historySheetName = ensureHistorySheet(year);
 const historySheet = ss.getSheetByName(historySheetName);
  if (!historySheet) {
   throw new Error(`履歴シート (貸出履歴_${year}) が見つかりません。`);
 }
  try {
   const { headers: historyHeader, dataRows: historyDataRows, headerRowIndex: histHeaderRowIdx } = getSheetDataFixedHeaders(historySheet);
   // 履歴シートのカラムインデックスを取得 (全てのHISTORY_COLUMNSを必須としてチェック)
   const histColIndices = getColumnIndices(historyHeader, HISTORY_COLUMNS);

   const rowData = new Array(historyHeader.length).fill('');
   const now = new Date();

   rowData[histColIndices.TIMESTAMP] = Utilities.formatDate(now, "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss");
   rowData[histColIndices.ID] = equipmentId;

   // getEquipmentData は表示用の返却期日も取得するが、ここでは機材データそのものが必要
   const equipmentDetails = getEquipmentData_NoReturnDateCalc(equipmentId); // 新しいヘルパー関数を呼び出す
   if (equipmentDetails.error) {
       Logger.log(`機材情報取得エラー (logHistory): ${equipmentDetails.error} - ログは不完全になる可能性があります。`);
       // エラーがあっても処理を続行するために空のオブジェクトを割り当てる
       equipmentDetails.rowData = {};
   }
   const item = equipmentDetails.rowData; // 取得できた機材データ
  
   // 履歴シートに記録する機材関連情報を埋める
   rowData[histColIndices.ITEM_NAME] = item[EQUIPMENT_COLUMNS.NAME] || '';
   rowData[histColIndices.HOW_TO_USE] = item[EQUIPMENT_COLUMNS.HOW_TO_USE] || '';
   rowData[histColIndices.PHOTO] = item[EQUIPMENT_COLUMNS.PHOTO_URL] || '';
   rowData[histColIndices.QR_CODE] = item[EQUIPMENT_COLUMNS.QR_CODE] || '';

   switch (action) {
     case '貸出':
       rowData[histColIndices.EMAIL] = userEmail;
       rowData[histColIndices.NAME] = userName;
       rowData[histColIndices.RESPONSIBLE] = ''; // 貸出時は担当者なし
       rowData[histColIndices.STATUS] = '貸出中';
       rowData[histColIndices.LOCK_FLAG] = 'Y';

       // ユーザーが選択した返却日がある場合はそれを使用し、ルールに基づいて調整
       if (selectedReturnDate) {
           // タイムゾーンの曖昧さをなくすため、文字列をパースして日付を作成
           const dateParts = selectedReturnDate.split('-');
           const year = parseInt(dateParts[0], 10);
           const month = parseInt(dateParts[1], 10) - 1; // JavaScriptの月は0から始まるため
           const day = parseInt(dateParts[2], 10);
           const userSelectedDate = new Date(year, month, day);

           rowData[histColIndices.RETURN_PERIOD] = Utilities.formatDate(adjustReturnDate(userSelectedDate), "Asia/Tokyo", "yyyy-MM-dd");
       } else {
           // 選択がない場合は、貸出期間から計算した調整済みの返却日を使用
           const loanPeriodForHistory = item[EQUIPMENT_COLUMNS.RENTAL_PERIOD];
           const calculatedReturnDateForHistory = calculateReturnDateFromPeriod(loanPeriodForHistory, now);
           if (calculatedReturnDateForHistory) {
             rowData[histColIndices.RETURN_PERIOD] = Utilities.formatDate(calculatedReturnDateForHistory, "Asia/Tokyo", "yyyy-MM-dd");
           } else {
             Logger.log(`Warning: 貸出ログ記録時に貸出期間を認識できませんでした。ID: ${equipmentId}, 期間: ${loanPeriodForHistory}`);
             rowData[histColIndices.RETURN_PERIOD] = '不明';
           }
       }
      
       // ★★★ 追加修正: 貸出時は「返却日」を確実に空にする ★★★
       rowData[histColIndices.RETURN_DATE] = ''; // または null

       historySheet.appendRow(rowData);
       break;

     case '返却':
       let foundRecordToUpdate = false;
       // 最新の未返却の貸出レコードを探して更新
       for (let i = historyDataRows.length - 1; i >= 0; i--) {
         const row = historyDataRows[i];
         // IDが一致し、かつ返却日が空のレコードを探す (最新の貸出中のレコード)
         // ★★★ 修正: メールアドレスの条件を削除 ★★★
         if (
           row[histColIndices.ID] === equipmentId &&
           row[histColIndices.STATUS] === '貸出中' &&
           !row[histColIndices.RETURN_DATE]
         ) {
           const actualSheetRow = histHeaderRowIdx + 1 + i + 1; // スプレッドシートの物理的な行番号
           historySheet.getRange(actualSheetRow, histColIndices.RETURN_DATE + 1).setValue(Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss"));
           historySheet.getRange(actualSheetRow, histColIndices.STATUS + 1).setValue('貸出可');
           historySheet.getRange(actualSheetRow, histColIndices.LOCK_FLAG + 1).setValue('N');
           // ★修正: 担当者欄は返却操作では更新しない
           // if (!row[histColIndices.RESPONSIBLE]) {
           //   historySheet.getRange(actualSheetRow, histColIndices.RESPONSIBLE + 1).setValue(userName);
           // }
           foundRecordToUpdate = true;
           break;
         }
       }
       if (!foundRecordToUpdate) {
           Logger.log(`Warning: 未返却の機材ID ${equipmentId} の履歴が見つかりませんでした。新しい返却ログを記録します。`);
           // ここで新しい返却ログが作成されますが、通常は既存レコードを更新すべき
           // システム設計によっては、これは異常系のログとして扱い、手動で履歴を修正する運用もあり
           rowData[histColIndices.EMAIL] = userEmail;
           rowData[histColIndices.NAME] = userName;
           rowData[histColIndices.RESPONSIBLE] = userName; // 新規返却ログの場合の担当者
           rowData[histColIndices.STATUS] = '貸出可';
           rowData[histColIndices.LOCK_FLAG] = 'N';
           rowData[histColIndices.RETURN_DATE] = now;
           historySheet.appendRow(rowData);
       }
       break;

     default:
       Logger.log('不明なアクションです: ' + action);
       break;
   }
 } catch (e) {
     Logger.log('logHistory エラー: ' + e.message);
     throw new Error(`履歴ログ記録エラー: ${e.message}`);
 }
}

/**
* logHistoryから呼び出され、機材情報のみを取得するヘルパー関数
* getEquipmentDataとの違いは、返却日を計算しない点
* @param {string} id - 機材ID
* @returns {Object} { sheetName: string, headers: string[], rowData: Object, headerRowIndex: number } または { error: string }
*/
function getEquipmentData_NoReturnDateCalc(id) {
 const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
 const prefix = id.charAt(0);
 const sheetName = prefix === 'L' ? EQ_SHEET_PREFIX_L : (prefix === 'S' ? EQ_SHEET_PREFIX_S : null);

 if (!sheetName) return { error: '無効なIDです。' };

 const sheet = ss.getSheetByName(sheetName);
 if (!sheet) {
     return { error: `機材シート '${sheetName}' が見つかりません。` };
 }
  try {
   const { headers, dataRows, headerRowIndex } = getSheetDataFixedHeaders(sheet);
   const eqIndices = getColumnIndices(headers, EQUIPMENT_COLUMNS);

   const row = dataRows.find(r => r[eqIndices.ID] === id);

   if (!row) {
     return { error: '該当IDが見つかりません。' };
   }

   const rowData = {};
   for (const key in EQUIPMENT_COLUMNS) {
       if (eqIndices[key] !== -1) {
           rowData[EQUIPMENT_COLUMNS[key]] = row[eqIndices[key]];
       } else {
           rowData[EQUIPMENT_COLUMNS[key]] = '';
       }
   }
   return { sheetName, headers, rowData, headerRowIndex };
 } catch (e) {
     Logger.log('getEquipmentData_NoReturnDateCalc エラー: ' + e.message);
     return { error: `機材シートデータの取得エラー: ${e.message}` };
 }
}


function updateStatusAndLog(id, status, email, name, selectedReturnDate = null) { // Add selectedReturnDate parameter
 const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
 const prefix = id.charAt(0);
 const sheetName = prefix === 'L' ? EQ_SHEET_PREFIX_L : EQ_SHEET_PREFIX_S;
 const sheet = ss.getSheetByName(sheetName);
  try {
   const { headers, dataRows, headerRowIndex } = getSheetDataFixedHeaders(sheet);
   const eqIndices = getColumnIndices(headers, EQUIPMENT_COLUMNS);

   const rowIndex = dataRows.findIndex(r => r[eqIndices.ID] === id);
   if (rowIndex < 0) return { error: 'IDが見つかりません。' };
   const sheetRow = headerRowIndex + 1 + rowIndex + 1;

   const currentStatusInSheet = dataRows[rowIndex][eqIndices.STATUS]; // シート上の現在のステータス
   const currentLockStatus = getEquipmentLockStatus(id);

   if (status === '貸出中' && currentStatusInSheet === '貸出中') {
     if (currentLockStatus === 'Y') {
       return { error: 'この機材は現在ロックされており、他のユーザーが利用中です。ロック解除が必要です。' };
     }
   }

   // ★機材シートのステータスを更新
   sheet.getRange(sheetRow, eqIndices.STATUS + 1).setValue(status);
   sheet.getRange(sheetRow, eqIndices.STATUS + 1).setFontColor(status === '貸出中' ? 'red' : 'green');
   sheet.getRange(sheetRow, eqIndices.STATUS + 1).setFontWeight(status === '貸出中' ? 'bold' : 'normal');

   // ログ記録とメール送信
   if (status === '貸出中') {
     logHistory(id, '貸出', email, name, selectedReturnDate); // Pass selectedReturnDate
    
     const item = dataRows[rowIndex];
     // Use selectedReturnDate for email if available, otherwise fallback
     const returnDateForEmail = selectedReturnDate || calculateReturnDateFromPeriod(item[eqIndices.RENTAL_PERIOD], new Date());
    
     if (returnDateForEmail) {
       sendBorrowEmail(email, name, returnDateForEmail, item[eqIndices.NAME], item[eqIndices.HOW_TO_USE], item[eqIndices.PHOTO_URL]);
     } else {
       Logger.log(`Warning: 貸出メール送信時に返却期日を認識できませんでした。ID: ${id}`);
       sendBorrowEmail(email, name, '期間不明', item[eqIndices.NAME], item[eqIndices.HOW_TO_USE], item[eqIndices.PHOTO_URL]);
     }

   } else { // status === '貸出可' (返却処理)
     // 返却処理の場合、操作者が借り主本人か管理者であるかを確認
     const currentUserInfo = getUserInfo(); // 現在のユーザー情報を取得
     const activeBorrower = getActiveBorrowerInfo(id); // 現在の借り主情報を取得

     if (!currentUserInfo.isOwner && (!activeBorrower || currentUserInfo.email !== activeBorrower.email)) {
       // 管理者ではなく、かつ借り主本人でもない場合
       return { error: 'この機材の返却は、借り主本人または管理者のみが行えます。' };
     }

     logHistory(id, '返却', email, name);
    
     const item = dataRows[rowIndex];
     sendReturnEmail(email, name, item[eqIndices.NAME]);
   }

   // ★★★ 修正箇所：更新後の最新データを取得し直して返す ★★★
   // これにより、フロントエンドは最新のUI表示に必要な情報を確実に取得できる
   const updatedEquipmentData = getEquipmentData(id); // getEquipmentDataを再利用して最新の状態を取得
   const newLockStatus = getEquipmentLockStatus(id); // ★追加：最新のロック状態を明示的に取得
  
   return {
     success: true,
     lockFlag: newLockStatus, // ★修正：取得した最新のロックフラグを返す
     // ★追加: 更新後の機材のrowDataとcalculatedReturnDateをそのまま返す
     updatedRowData: updatedEquipmentData.rowData,
     updatedCalculatedReturnDate: updatedEquipmentData.calculatedReturnDate
   };
 } catch (e) {
     Logger.log('updateStatusAndLog エラー: ' + e.message);
     return { error: `ステータス更新エラー: ${e.message}` };
 }
}


/**
* 指定された機材のロック状態を履歴シートから取得します。
* 最新の「貸出中」レコードのロックフラグを返します。
* @param {string} id 機材ID
* @returns {string} 'Y' (ロック中) または 'N' (ロックなし)
*/
function getEquipmentLockStatus(id) {
 const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
 const year = new Date().getFullYear();
 const historySheet = ss.getSheetByName(`貸出履歴_${year}`);

 if (!historySheet) {
   Logger.log('貸出履歴シートが見つかりません。');
   return 'N';
 }

 try {
   const { headers: histHeaders, dataRows: histDataRows } = getSheetDataFixedHeaders(historySheet);
   const histColIndices = getColumnIndices(histHeaders, HISTORY_COLUMNS);

   for (let i = histDataRows.length - 1; i >= 0; i--) {
     const row = histDataRows[i];
     // 貸出中で、かつ返却日が設定されていない最新のレコードを探す
     if (row[histColIndices.ID] === id && row[histColIndices.STATUS] === '貸出中' && !row[histColIndices.RETURN_DATE]) {
       return row[histColIndices.LOCK_FLAG] === 'Y' ? 'Y' : 'N';
     }
   }
   return 'N';
 } catch (e) {
     Logger.log('getEquipmentLockStatus エラー: ' + e.message);
     return 'N';
 }
}

/**
* 機材のロック状態を解除する（管理者が使用）
* この関数は履歴シートの最新の貸出中レコードのロックフラグを'N'に更新するだけです。
* 機材自体のステータスは変更しません。
* @param {string} equipmentId - 機材のID
* @param {string} userEmail - ロック解除を実行したユーザーのメールアドレス
* @param {string} userName - ロック解除を実行したユーザーの氏名
* @return {object} 成功またはエラーメッセージ
*/
function unlockEquipment(equipmentId, userEmail, userName) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const year = new Date().getFullYear();
  const historySheetName = `貸出履歴_${year}`;
  const historySheet = ss.getSheetByName(historySheetName);

  if (!historySheet) {
    return { error: `履歴シート (${historySheetName}) が見つかりません。` };
  }

  try {
    const { headers, dataRows, headerRowIndex } = getSheetDataFixedHeaders(historySheet);
    const histColIndices = getColumnIndices(headers, HISTORY_COLUMNS);

    // 最新の未返却の貸出レコードを探して更新
    for (let i = dataRows.length - 1; i >= 0; i--) {
      const row = dataRows[i];
      if (
        row[histColIndices.ID] === equipmentId &&
        row[histColIndices.STATUS] === '貸出中' &&
        !row[histColIndices.RETURN_DATE]
      ) {
        const currentLockFlag = row[histColIndices.LOCK_FLAG];
        if (currentLockFlag !== 'Y') {
          return { error: 'この機材は既にロック解除されているか、ロック対象外です。' };
        }

        const actualSheetRow = headerRowIndex + 1 + i + 1;
        // ロックフラグを 'N' に更新し、担当者（ロック解除者）を記録
        historySheet.getRange(actualSheetRow, histColIndices.LOCK_FLAG + 1).setValue('N');
        historySheet.getRange(actualSheetRow, histColIndices.RESPONSIBLE + 1).setValue(userName);
        
        return { success: true };
      }
    }

    return { error: 'ロック解除の対象となる貸出中のレコードが見つかりませんでした。' };
  } catch (e) {
    Logger.log('unlockEquipment エラー: ' + e.message);
    return { error: `ロック解除処理中にエラーが発生しました: ${e.message}` };
  }
}

// sendBorrowEmail関数
function sendBorrowEmail(email, name, returnDate, itemName, howto, photoUrl) {
 const url = MAILER_WEBHOOK_URL;
 const payload = {
   type: 'borrow',
   email,
   name,
   returnDate: returnDate instanceof Date ? returnDate.getTime() : returnDate, // Dateオブジェクトか文字列を考慮
   itemName: itemName,
   howto: howto,
   photoUrl: photoUrl
 };

 UrlFetchApp.fetch(url, {
   method: 'post',
   contentType: 'application/json',
   payload: JSON.stringify(payload),
   muteHttpExceptions: true
 });
}

// sendReturnEmail関数
function sendReturnEmail(email, name, itemName) {
 const url = MAILER_WEBHOOK_URL;
 const payload = {
   type: 'return',
   email,
   name,
   itemName: itemName
 };

 UrlFetchApp.fetch(url, {
   method: 'post',
   contentType: 'application/json',
   payload: JSON.stringify(payload),
   muteHttpExceptions: true
 });
}

function getHolidays(year) {
  const calendarId = 'ja.japanese#holiday@group.v.calendar.google.com';
  const calendar = CalendarApp.getCalendarById(calendarId);
  const holidays = [];
  const startDate = new Date(year, 0, 1);
  const endDate = new Date(year, 11, 31);
  const events = calendar.getEvents(startDate, endDate);

  events.forEach(event => {
    holidays.push(Utilities.formatDate(event.getStartTime(), Session.getScriptTimeZone(), 'yyyy-MM-dd'));
  });
  return holidays;
}

/**
* 指定された機材IDの現在の借り主の情報を取得します。
* @param {string} equipmentId - 機材ID
* @returns {{email: string, name: string} | null} 借り主のメールと氏名、または貸出中でない場合はnull
*/
function getActiveBorrowerInfo(equipmentId) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const year = new Date().getFullYear();
  const historySheet = ss.getSheetByName(`貸出履歴_${year}`);

  if (!historySheet) {
    Logger.log('getActiveBorrowerInfo: 貸出履歴シートが見つかりません。');
    return null;
  }

  try {
    const { headers: histHeaders, dataRows: histDataRows } = getSheetDataFixedHeaders(historySheet);
    const histColIndices = getColumnIndices(histHeaders, HISTORY_COLUMNS);

    for (let i = histDataRows.length - 1; i >= 0; i--) {
      const row = histDataRows[i];
      // 貸出中で、かつ返却日が設定されていない最新のレコードを探す
      if (row[histColIndices.ID] === equipmentId && row[histColIndices.STATUS] === '貸出中' && !row[histColIndices.RETURN_DATE]) {
        return {
          email: row[histColIndices.EMAIL],
          name: row[histColIndices.NAME]
        };
      }
    }
    return null; // 貸出中のレコードが見つからない場合
  } catch (e) {
    Logger.log('getActiveBorrowerInfo エラー: ' + e.message);
    return null;
  }
}
