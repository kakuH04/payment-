/**
 * スプレッドシート管理機能
 */

/**
 * 支出データをスプレッドシートに追加
 * @param {Object} data - レシートから抽出したデータ
 */
function addToSpreadsheet(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('支出管理');

  // シートが存在しない場合は作成
  if (!sheet) {
    sheet = createExpenseSheet(ss);
  }

  // データを追加
  const row = [
    data.date,
    data.store,
    data.category,
    data.amount,
    data.memo,
    data.imageUrl || ''
  ];

  sheet.appendRow(row);

  // 追加した行に書式を適用
  const lastRow = sheet.getLastRow();
  formatExpenseRow(sheet, lastRow);

  Logger.log('スプレッドシートにデータを追加しました: ' + JSON.stringify(data));
}

/**
 * 支出管理シートを作成
 * @param {Spreadsheet} ss - スプレッドシート
 * @return {Sheet} 作成したシート
 */
function createExpenseSheet(ss) {
  const sheet = ss.insertSheet('支出管理');

  // ヘッダー行を作成
  const headers = ['日付', '店舗名', 'カテゴリ', '金額', 'メモ', 'レシート画像'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  // ヘッダー行の書式設定
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#4285f4');
  headerRange.setFontColor('#ffffff');
  headerRange.setFontWeight('bold');
  headerRange.setHorizontalAlignment('center');

  // 列幅の設定
  sheet.setColumnWidth(1, 100);  // 日付
  sheet.setColumnWidth(2, 150);  // 店舗名
  sheet.setColumnWidth(3, 100);  // カテゴリ
  sheet.setColumnWidth(4, 100);  // 金額
  sheet.setColumnWidth(5, 200);  // メモ
  sheet.setColumnWidth(6, 100);  // レシート画像

  // シートを固定
  sheet.setFrozenRows(1);

  Logger.log('支出管理シートを作成しました');
  return sheet;
}

/**
 * 行に書式を適用
 * @param {Sheet} sheet - シート
 * @param {number} rowIndex - 行番号
 */
function formatExpenseRow(sheet, rowIndex) {
  // 日付列の書式
  sheet.getRange(rowIndex, 1).setNumberFormat('yyyy/MM/dd');

  // 金額列の書式（3桁区切り）
  sheet.getRange(rowIndex, 4).setNumberFormat('#,##0');

  // 全体の書式
  sheet.getRange(rowIndex, 1, 1, 6).setVerticalAlignment('middle');

  // 画像URLがある場合、ハイパーリンクとして設定
  const imageUrl = sheet.getRange(rowIndex, 6).getValue();
  if (imageUrl) {
    sheet.getRange(rowIndex, 6).setFormula('=HYPERLINK("' + imageUrl + '", "画像を開く")');
  }
}

/**
 * 月次集計を更新
 * @param {Object} data - レシートデータ
 */
function updateMonthlySummary(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('月次集計');

  // シートが存在しない場合は作成
  if (!sheet) {
    sheet = createSummarySheet(ss);
  }

  // 年月を取得（例: 2025/11）
  const dateObj = new Date(data.date);
  const yearMonth = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy/MM');

  // 既存の年月行を検索
  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();

  let rowIndex = -1;
  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === yearMonth) {
      rowIndex = i + 1; // 1-indexed
      break;
    }
  }

  // カテゴリ列のインデックスを取得
  const headers = values[0];
  const categoryIndex = headers.indexOf(data.category);

  if (rowIndex === -1) {
    // 新しい月の行を追加
    const newRow = [yearMonth];
    for (let i = 1; i < headers.length; i++) {
      newRow.push(0);
    }
    sheet.appendRow(newRow);
    rowIndex = sheet.getLastRow();

    // 書式を適用
    formatSummaryRow(sheet, rowIndex);
  }

  // カテゴリ列に金額を加算
  if (categoryIndex > 0) {
    const cell = sheet.getRange(rowIndex, categoryIndex + 1);
    const currentValue = cell.getValue() || 0;
    cell.setValue(currentValue + (parseInt(data.amount) || 0));
  }

  // 合計列を更新
  updateSummaryTotal(sheet, rowIndex);

  Logger.log('月次集計を更新しました: ' + yearMonth + ', ' + data.category);
}

/**
 * 月次集計シートを作成
 * @param {Spreadsheet} ss - スプレッドシート
 * @return {Sheet} 作成したシート
 */
function createSummarySheet(ss) {
  const sheet = ss.insertSheet('月次集計');

  // ヘッダー行を作成（カテゴリ）
  const headers = ['年月', '食費', '外食', '交通費', '日用品', '娯楽', '衣類', '医療', '光熱費', '通信費', 'その他', '合計'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  // ヘッダー行の書式設定
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#34a853');
  headerRange.setFontColor('#ffffff');
  headerRange.setFontWeight('bold');
  headerRange.setHorizontalAlignment('center');

  // 列幅の設定
  sheet.setColumnWidth(1, 80);  // 年月
  for (let i = 2; i <= headers.length; i++) {
    sheet.setColumnWidth(i, 90);
  }

  // シートを固定
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);

  Logger.log('月次集計シートを作成しました');
  return sheet;
}

/**
 * 集計行に書式を適用
 * @param {Sheet} sheet - シート
 * @param {number} rowIndex - 行番号
 */
function formatSummaryRow(sheet, rowIndex) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  // 年月列の書式
  sheet.getRange(rowIndex, 1).setNumberFormat('yyyy/MM');

  // 金額列の書式（3桁区切り）
  for (let i = 2; i <= headers.length; i++) {
    sheet.getRange(rowIndex, i).setNumberFormat('#,##0');
  }

  // 全体の書式
  sheet.getRange(rowIndex, 1, 1, headers.length).setVerticalAlignment('middle');
  sheet.getRange(rowIndex, 1, 1, headers.length).setHorizontalAlignment('right');

  // 年月列は左寄せ
  sheet.getRange(rowIndex, 1).setHorizontalAlignment('center');

  // 合計列は太字
  sheet.getRange(rowIndex, headers.length).setFontWeight('bold');
  sheet.getRange(rowIndex, headers.length).setBackground('#f3f3f3');
}

/**
 * 合計列を更新
 * @param {Sheet} sheet - シート
 * @param {number} rowIndex - 行番号
 */
function updateSummaryTotal(sheet, rowIndex) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const totalColumn = headers.length;

  // 合計列の1つ前までを合計（年月列を除く）
  const formula = '=SUM(B' + rowIndex + ':' + getColumnLetter(totalColumn - 1) + rowIndex + ')';
  sheet.getRange(rowIndex, totalColumn).setFormula(formula);
}

/**
 * 列番号をアルファベットに変換
 * @param {number} column - 列番号（1-indexed）
 * @return {string} 列のアルファベット（A, B, C, ...）
 */
function getColumnLetter(column) {
  let letter = '';
  while (column > 0) {
    const remainder = (column - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    column = Math.floor((column - 1) / 26);
  }
  return letter;
}

/**
 * テスト用関数 - スプレッドシートへの追加テスト
 */
function testAddToSpreadsheet() {
  const testData = {
    date: '2025/11/07',
    store: 'テストスーパー',
    category: '食費',
    amount: 3280,
    memo: 'テストデータ',
    imageUrl: 'https://example.com/image.jpg'
  };

  addToSpreadsheet(testData);
  updateMonthlySummary(testData);

  Logger.log('テスト完了');
}
