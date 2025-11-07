/**
 * OCR処理機能（完全無料版）
 * Google Driveの無料OCR機能を使用
 */

/**
 * Google DriveのOCR機能を使って画像からテキストを抽出
 * @param {Blob} imageBlob - 画像のBlob
 * @param {string} fileName - ファイル名
 * @return {string} 抽出されたテキスト
 */
function performOCR(imageBlob, fileName) {
  try {
    Logger.log('OCR処理開始: ' + fileName);

    // 一時フォルダを取得または作成
    const tempFolder = getTempFolder();

    // 画像をDriveにアップロード
    const imageFile = tempFolder.createFile(imageBlob);
    imageFile.setName('temp_' + new Date().getTime() + '_' + fileName);

    Logger.log('画像をアップロードしました: ' + imageFile.getId());

    // 画像をGoogleドキュメントに変換してOCR実行
    const resource = {
      title: imageFile.getName(),
      mimeType: MimeType.GOOGLE_DOCS
    };

    // Drive API v2を使用してOCR変換
    const ocrDoc = Drive.Files.copy(resource, imageFile.getId(), {
      ocr: true,
      ocrLanguage: 'ja'  // 日本語を優先
    });

    Logger.log('OCR変換完了: ' + ocrDoc.id);

    // 変換されたドキュメントからテキストを取得
    const doc = DocumentApp.openById(ocrDoc.id);
    const text = doc.getBody().getText();

    Logger.log('テキスト抽出完了: ' + text.length + '文字');

    // 一時ファイルを削除
    cleanupTempFiles(imageFile, doc);

    return text;

  } catch (error) {
    Logger.log('OCRエラー: ' + error.toString());

    // エラー時はフォールバック処理
    return performOCRFallback(imageBlob, fileName);
  }
}

/**
 * フォールバックOCR処理（Drive APIが使えない場合）
 * @param {Blob} imageBlob - 画像のBlob
 * @param {string} fileName - ファイル名
 * @return {string} 抽出されたテキスト
 */
function performOCRFallback(imageBlob, fileName) {
  try {
    Logger.log('フォールバックOCR処理開始');

    // 一時フォルダを取得
    const tempFolder = getTempFolder();

    // 画像をPDFに変換してアップロード
    const pdfBlob = imageBlob.setName(fileName);
    const pdfFile = tempFolder.createFile(pdfBlob);

    // PDFをGoogleドキュメントとして開く（OCR実行）
    const url = 'https://docs.google.com/document/d/' +
                DriveApp.createFile(pdfBlob).getId() +
                '/export?format=txt';

    const response = UrlFetchApp.fetch(url, {
      headers: {
        Authorization: 'Bearer ' + ScriptApp.getOAuthToken()
      }
    });

    const text = response.getContentText();

    // 一時ファイルを削除
    pdfFile.setTrashed(true);

    Logger.log('フォールバックOCR完了: ' + text.length + '文字');
    return text;

  } catch (error) {
    Logger.log('フォールバックOCRエラー: ' + error.toString());

    // 最終フォールバック：空のテキストを返す
    Logger.log('警告: OCRに失敗しました。手動入力が必要です。');
    return '';
  }
}

/**
 * 一時フォルダを取得または作成
 * @return {Folder} 一時フォルダ
 */
function getTempFolder() {
  const folderName = 'レシートOCR_一時フォルダ';

  // 既存のフォルダを検索
  const folders = DriveApp.getFoldersByName(folderName);

  if (folders.hasNext()) {
    return folders.next();
  } else {
    // フォルダを新規作成
    const newFolder = DriveApp.createFolder(folderName);
    Logger.log('一時フォルダを作成しました: ' + folderName);
    return newFolder;
  }
}

/**
 * 一時ファイルをクリーンアップ
 * @param {File} imageFile - 画像ファイル
 * @param {Document} doc - ドキュメント
 */
function cleanupTempFiles(imageFile, doc) {
  try {
    if (imageFile) {
      DriveApp.getFileById(imageFile.getId()).setTrashed(true);
      Logger.log('一時画像ファイルを削除しました');
    }

    if (doc) {
      DriveApp.getFileById(doc.getId()).setTrashed(true);
      Logger.log('一時ドキュメントを削除しました');
    }
  } catch (error) {
    Logger.log('クリーンアップエラー: ' + error.toString());
  }
}

/**
 * 古い一時ファイルを定期的に削除
 * トリガーで1日1回実行することを推奨
 */
function cleanupOldTempFiles() {
  try {
    const tempFolder = getTempFolder();
    const files = tempFolder.getFiles();
    const oneDayAgo = new Date();
    oneDayAgo.setDate(oneDayAgo.getDate() - 1);

    let deletedCount = 0;

    while (files.hasNext()) {
      const file = files.next();
      const createdDate = file.getDateCreated();

      if (createdDate < oneDayAgo) {
        file.setTrashed(true);
        deletedCount++;
      }
    }

    Logger.log('古い一時ファイルを' + deletedCount + '個削除しました');

  } catch (error) {
    Logger.log('一時ファイル削除エラー: ' + error.toString());
  }
}

/**
 * OCR処理のクオリティを向上させるための画像前処理
 * @param {Blob} imageBlob - 元の画像Blob
 * @return {Blob} 処理後の画像Blob
 */
function preprocessImage(imageBlob) {
  // Google Apps Scriptでは画像処理が制限されているため、
  // 基本的にはそのまま返す
  // 将来的にImgAppライブラリなどを使用して
  // - コントラスト調整
  // - リサイズ
  // - 回転補正
  // などを実装可能

  return imageBlob;
}

/**
 * テスト用関数 - サンプル画像でOCRテスト
 */
function testOCRWithSample() {
  try {
    // Drive内の既存の画像ファイルを使用してテスト
    const ui = SpreadsheetApp.getUi();
    const response = ui.prompt(
      'OCRテスト',
      '画像ファイルのIDを入力してください:',
      ui.ButtonSet.OK_CANCEL
    );

    if (response.getSelectedButton() === ui.Button.OK) {
      const fileId = response.getResponseText();
      const file = DriveApp.getFileById(fileId);
      const blob = file.getBlob();

      ui.alert('OCR処理を開始します...');

      const text = performOCR(blob, file.getName());

      ui.alert(
        'OCR結果',
        'テキスト長: ' + text.length + '文字\n\n' +
        '最初の200文字:\n' + text.substring(0, 200),
        ui.ButtonSet.OK
      );

      Logger.log('OCR結果: ' + text);
    }

  } catch (error) {
    Logger.log('OCRテストエラー: ' + error.toString());
    SpreadsheetApp.getUi().alert('エラー', error.toString(), SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Drive APIの有効化をチェック
 * @return {boolean} Drive APIが有効かどうか
 */
function checkDriveAPI() {
  try {
    // Drive APIを使用するテスト
    Drive.Files.list({
      maxResults: 1
    });

    Logger.log('Drive API: 有効');
    return true;

  } catch (error) {
    Logger.log('Drive API: 無効 - ' + error.toString());
    Logger.log('Apps Scriptエディタで「サービス」からDrive APIを追加してください');
    return false;
  }
}
