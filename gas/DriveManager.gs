/**
 * Google Drive管理機能
 */

/**
 * レシート画像をGoogle Driveに保存
 * @param {Blob} imageBlob - 画像のBlob
 * @param {string} fileName - ファイル名
 * @param {string} date - 日付（YYYY/MM/DD形式）
 * @return {string} 保存した画像のURL
 */
function saveImageToDrive(imageBlob, fileName, date) {
  try {
    // 年月でフォルダを作成/取得
    const dateObj = new Date(date);
    const yearMonth = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM');

    const folder = getMonthFolder(yearMonth);

    // タイムスタンプ付きのファイル名を生成
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
    const extension = getFileExtension(fileName);
    const newFileName = 'receipt_' + timestamp + '.' + extension;

    // ファイルを保存
    const file = folder.createFile(imageBlob);
    file.setName(newFileName);
    file.setDescription('レシート画像 - ' + date);

    // 共有設定（リンクを知っている全員が閲覧可能）
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    // URLを取得
    const url = file.getUrl();

    Logger.log('画像を保存しました: ' + newFileName + ' -> ' + url);
    return url;

  } catch (error) {
    Logger.log('画像保存エラー: ' + error.toString());
    return '';
  }
}

/**
 * 月別フォルダを取得または作成
 * @param {string} yearMonth - 年月（YYYY-MM形式）
 * @return {Folder} フォルダ
 */
function getMonthFolder(yearMonth) {
  const rootFolder = getDriveFolder();

  // 既存のフォルダを検索
  const folders = rootFolder.getFoldersByName(yearMonth);

  if (folders.hasNext()) {
    return folders.next();
  } else {
    // フォルダを新規作成
    const newFolder = rootFolder.createFolder(yearMonth);
    Logger.log('月別フォルダを作成しました: ' + yearMonth);
    return newFolder;
  }
}

/**
 * ルートフォルダ「レシート画像」を取得または作成
 * @return {Folder} ルートフォルダ
 */
function getDriveFolder() {
  const folderName = 'レシート画像';

  // 既存のフォルダを検索
  const folders = DriveApp.getFoldersByName(folderName);

  if (folders.hasNext()) {
    return folders.next();
  } else {
    // フォルダを新規作成
    const newFolder = DriveApp.createFolder(folderName);
    Logger.log('ルートフォルダを作成しました: ' + folderName);
    return newFolder;
  }
}

/**
 * ファイル拡張子を取得
 * @param {string} fileName - ファイル名
 * @return {string} 拡張子（小文字）
 */
function getFileExtension(fileName) {
  const parts = fileName.split('.');
  if (parts.length > 1) {
    return parts[parts.length - 1].toLowerCase();
  }
  return 'jpg'; // デフォルト
}

/**
 * 古い画像ファイルを削除（オプション機能）
 * 指定した日数より古いファイルを削除する
 * @param {number} days - 保持日数
 */
function deleteOldImages(days) {
  if (!days || days < 30) {
    Logger.log('保持日数は30日以上を指定してください');
    return;
  }

  try {
    const rootFolder = getDriveFolder();
    const cutoffDate = new Date();
    cutoffDate.setDate(cutoffDate.getDate() - days);

    let deletedCount = 0;

    // すべてのサブフォルダを検索
    const subFolders = rootFolder.getFolders();

    while (subFolders.hasNext()) {
      const folder = subFolders.next();
      const files = folder.getFiles();

      while (files.hasNext()) {
        const file = files.next();
        const createdDate = file.getDateCreated();

        if (createdDate < cutoffDate) {
          Logger.log('古いファイルを削除: ' + file.getName() + ' (' + createdDate + ')');
          file.setTrashed(true);
          deletedCount++;
        }
      }
    }

    Logger.log(deletedCount + '個のファイルを削除しました');

  } catch (error) {
    Logger.log('削除エラー: ' + error.toString());
  }
}

/**
 * Driveの使用状況を確認
 * @return {Object} 使用状況
 */
function checkDriveUsage() {
  try {
    const rootFolder = getDriveFolder();
    let totalSize = 0;
    let fileCount = 0;

    // すべてのサブフォルダを検索
    const subFolders = rootFolder.getFolders();

    while (subFolders.hasNext()) {
      const folder = subFolders.next();
      const files = folder.getFiles();

      while (files.hasNext()) {
        const file = files.next();
        totalSize += file.getSize();
        fileCount++;
      }
    }

    const usageInfo = {
      fileCount: fileCount,
      totalSize: totalSize,
      totalSizeMB: (totalSize / (1024 * 1024)).toFixed(2),
      totalSizeGB: (totalSize / (1024 * 1024 * 1024)).toFixed(2)
    };

    Logger.log('Drive使用状況: ' + JSON.stringify(usageInfo, null, 2));
    return usageInfo;

  } catch (error) {
    Logger.log('使用状況確認エラー: ' + error.toString());
    return null;
  }
}

/**
 * テスト用関数 - フォルダ構造のテスト
 */
function testDriveFolder() {
  const folder = getDriveFolder();
  Logger.log('ルートフォルダ: ' + folder.getName());
  Logger.log('フォルダID: ' + folder.getId());
  Logger.log('フォルダURL: ' + folder.getUrl());

  const monthFolder = getMonthFolder('2025-11');
  Logger.log('月別フォルダ: ' + monthFolder.getName());
  Logger.log('月別フォルダURL: ' + monthFolder.getUrl());
}

/**
 * テスト用関数 - 使用状況の確認
 */
function testCheckUsage() {
  const usage = checkDriveUsage();

  if (usage) {
    const ui = SpreadsheetApp.getUi();
    const message = 'レシート画像の使用状況\n\n' +
                   'ファイル数: ' + usage.fileCount + '個\n' +
                   '合計サイズ: ' + usage.totalSizeMB + ' MB (' + usage.totalSizeGB + ' GB)\n\n' +
                   'Google Driveの無料容量は15GBです。';

    ui.alert('Drive使用状況', message, ui.ButtonSet.OK);
  }
}
