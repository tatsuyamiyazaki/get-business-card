function processBusinessCards() {
  // スクリプトプロパティから各設定値を読み込み
  const scriptProperties = PropertiesService.getScriptProperties();
  const GEMINI_API_KEY = scriptProperties.getProperty('GEMINI_API_KEY');
  const SPREADSHEET_ID = scriptProperties.getProperty('SPREADSHEET_ID');
  const SOURCE_FOLDER_ID = scriptProperties.getProperty('SOURCE_FOLDER_ID');
  const ARCHIVE_FOLDER_ID = scriptProperties.getProperty('ARCHIVE_FOLDER_ID');

  if (!GEMINI_API_KEY || !SPREADSHEET_ID || !SOURCE_FOLDER_ID || !ARCHIVE_FOLDER_ID) {
    Logger.log("エラー: スクリプトプロパティが正しく設定されていません。設定を確認してください。");
    return;
  }

  const sourceFolder = DriveApp.getFolderById(SOURCE_FOLDER_ID);
  const archiveFolder = DriveApp.getFolderById(ARCHIVE_FOLDER_ID);
  
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheets()[0];
  const data = sheet.getDataRange().getValues();
  
  const filesIterator = sourceFolder.getFiles();
  let processedCount = 0;

  while (filesIterator.hasNext()) {
    const file = filesIterator.next();
    const mimeType = file.getMimeType();
    
    // ★変更点：画像ファイルに加えて、PDFファイルも処理対象とする
    if (mimeType.startsWith('image/') || mimeType === 'application/pdf') {
      const cardInfo = extractInfoWithGemini(file, GEMINI_API_KEY);
      
      if (cardInfo && cardInfo['氏名']) {
        const fileUrl = file.getUrl(); // ファイルのリンクURLを取得
        
        // スプレッドシートに追記または上書き（URLも渡す）
        upsertToSheet(sheet, data, cardInfo, fileUrl);
        
        // 処理済みのファイルをアーカイブフォルダに移動
        file.moveTo(archiveFolder);
        
        processedCount++;
      }
    }
  }
  
  if(processedCount > 0) {
    Logger.log(`${processedCount}件の名刺データ（画像/PDF）を処理しました。`);
  }
}

// Gemini APIを呼び出して名刺情報をJSONで取得
function extractInfoWithGemini(file, apiKey) {
  const base64Data = Utilities.base64Encode(file.getBlob().getBytes());
  const mimeType = file.getMimeType();
  
  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash:generateContent?key=${apiKey}`;
  
  // ★変更点：抽出するキーをスプレッドシートに合わせて増やし、PDF対応の文言とフリガナ推測の指示を追加
  const promptText = "提供された名刺の画像またはPDFから情報を読み取り、以下のキーを持つJSON形式で出力してください。情報がない項目は空文字にしてください。フリガナの記載がない場合は、氏名から推測してカタカナで出力してください。\n" +
                     "キー: '氏名', 'フリガナ', '会社名', '部署', '役職', '電話番号', '携帯番号', 'メールアドレス', '郵便番号', '住所', 'URL'";

  const payload = {
    contents: [{
      parts: [
        { text: promptText },
        { inlineData: { mimeType: mimeType, data: base64Data } }
      ]
    }],
    generationConfig: {
      responseMimeType: "application/json"
    }
  };
  
  const options = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };
  
  try {
    const response = UrlFetchApp.fetch(url, options);
    const json = JSON.parse(response.getContentText());
    
    // エラーが返ってきた場合のハンドリング
    if (json.error) {
      Logger.log("APIエラー詳細: " + JSON.stringify(json.error));
      return null;
    }
    
    const resultText = json.candidates[0].content.parts[0].text;
    return JSON.parse(resultText);
  } catch (e) {
    Logger.log("Gemini API エラー: " + e);
    return null;
  }
}

// スプレッドシートの重複チェックと更新処理
function upsertToSheet(sheet, data, cardInfo, fileUrl) {
  // 実行時の日時を「YYYY/MM/DD HH:mm:ss」形式で取得
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm:ss');
  
  // ★変更点：スプレッドシートのA列〜M列の順番に合わせて配列を作成
  const newRowData = [
    timestamp,                 // A列: 登録日時
    cardInfo['氏名'] || '',      // B列: 氏名
    cardInfo['フリガナ'] || '',    // C列: フリガナ
    cardInfo['会社名'] || '',     // D列: 会社名
    cardInfo['部署'] || '',       // E列: 部署
    cardInfo['役職'] || '',       // F列: 役職
    cardInfo['電話番号'] || '',    // G列: 電話番号
    cardInfo['携帯番号'] || '',    // H列: 携帯番号
    cardInfo['メールアドレス'] || '', // I列: メールアドレス
    cardInfo['郵便番号'] || '',    // J列: 郵便番号
    cardInfo['住所'] || '',       // K列: 住所
    cardInfo['URL'] || '',       // L列: URL
    fileUrl                    // M列: 名刺画像（DriveのURL）
  ];

  let targetRowIndex = -1;

  // 2行目以降の既存データをチェックして重複を探す
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const existingEmail = row[8]; // I列(インデックス8): メールアドレス
    const existingCompany = row[3]; // D列(インデックス3): 会社名
    const existingName = row[1]; // B列(インデックス1): 氏名

    // メールアドレスが一致、または「会社名＋氏名」が一致する場合は同一人物とみなす
    if ((cardInfo['メールアドレス'] && existingEmail === cardInfo['メールアドレス']) || 
        (cardInfo['会社名'] && cardInfo['氏名'] && existingCompany === cardInfo['会社名'] && existingName === cardInfo['氏名'])) {
      targetRowIndex = i + 1; // スプレッドシートの行番号は1始まりのため +1
      break;
    }
  }

  if (targetRowIndex !== -1) {
    // 既存データがある場合は上書き（登録日時と画像URLも最新のものに更新されます）
    sheet.getRange(targetRowIndex, 1, 1, newRowData.length).setValues([newRowData]);
    // 重複更新時、N列（14列目）のセルの値を削除（クリア）する
    sheet.getRange(targetRowIndex, 14).clearContent();
  } else {
    // 新規データの場合は最終行に追加
    sheet.appendRow(newRowData);
  }
}