/**
 * レシート処理ロジック
 */

/**
 * レシートを処理してスプレッドシートに記録
 * @param {Blob} fileBlob - アップロードされた画像のBlob
 * @param {string} fileName - ファイル名
 * @return {Object} 処理結果
 */
function processReceipt(fileBlob, fileName) {
  try {
    Logger.log('レシート処理開始: ' + fileName);

    // Base64データをデコード（フロントエンドからBase64で送られてくる場合）
    let imageBlob;
    if (typeof fileBlob === 'string' && fileBlob.includes('base64,')) {
      const base64Data = fileBlob.split('base64,')[1];
      const decoded = Utilities.base64Decode(base64Data);

      // MIMEタイプを取得
      const mimeType = fileBlob.match(/data:([^;]+);/)[1];
      imageBlob = Utilities.newBlob(decoded, mimeType, fileName);
    } else {
      imageBlob = fileBlob;
    }

    // 1. Google DriveにアップロードしてOCR実行
    Logger.log('OCR処理開始');
    const ocrText = performOCR(imageBlob, fileName);
    Logger.log('OCR結果: ' + ocrText.substring(0, 100) + '...');

    // 2. テキストから情報を抽出
    const extractedData = extractReceiptData(ocrText);
    Logger.log('抽出データ: ' + JSON.stringify(extractedData));

    // 3. 画像をDriveに保存
    const imageUrl = saveImageToDrive(imageBlob, fileName, extractedData.date);
    extractedData.imageUrl = imageUrl;

    // 4. スプレッドシートに記録
    addToSpreadsheet(extractedData);

    // 5. 月次集計を更新
    updateMonthlySummary(extractedData);

    return {
      success: true,
      message: '処理が完了しました',
      data: extractedData
    };

  } catch (error) {
    Logger.log('エラー: ' + error.toString());
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * OCRテキストからレシート情報を抽出
 * @param {string} text - OCRで抽出したテキスト
 * @return {Object} 抽出された情報
 */
function extractReceiptData(text) {
  const data = {
    date: '',
    store: '',
    amount: '',
    category: '',
    memo: ''
  };

  // 改行で分割
  const lines = text.split('\n').map(line => line.trim()).filter(line => line.length > 0);

  // 日付の抽出（複数のパターンに対応）
  const datePatterns = [
    /(\d{4})[年/-](\d{1,2})[月/-](\d{1,2})[日]?/,  // 2025年11月7日 or 2025/11/7
    /(\d{2})[年/-](\d{1,2})[月/-](\d{1,2})[日]?/,  // 25年11月7日
    /(\d{1,2})[月/-](\d{1,2})[日]/                  // 11月7日
  ];

  for (const line of lines) {
    for (const pattern of datePatterns) {
      const match = line.match(pattern);
      if (match) {
        if (pattern === datePatterns[2]) {
          // 年なしの場合は現在の年を使用
          const now = new Date();
          data.date = now.getFullYear() + '/' + match[1].padStart(2, '0') + '/' + match[2].padStart(2, '0');
        } else if (match[1].length === 2) {
          // 2桁年の場合は20xxとして扱う
          data.date = '20' + match[1] + '/' + match[2].padStart(2, '0') + '/' + match[3].padStart(2, '0');
        } else {
          data.date = match[1] + '/' + match[2].padStart(2, '0') + '/' + match[3].padStart(2, '0');
        }
        break;
      }
    }
    if (data.date) break;
  }

  // 日付が見つからない場合は今日の日付を使用
  if (!data.date) {
    const today = new Date();
    data.date = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy/MM/dd');
  }

  // 合計金額の抽出
  const amountKeywords = ['合計', '小計', '計', '総額', 'total', 'sum', '￥', '¥'];
  let maxAmount = 0;

  for (const line of lines) {
    // キーワードを含む行、または数字が大きい行から金額を抽出
    const hasKeyword = amountKeywords.some(keyword => line.toLowerCase().includes(keyword.toLowerCase()));

    // 金額のパターン（カンマ区切り、円マーク付きなど）
    const amountPatterns = [
      /[￥¥]\s*([0-9,]+)/,           // ￥1,234
      /([0-9,]+)\s*円/,              // 1,234円
      /([0-9,]+)$/,                  // 行末の数字
    ];

    for (const pattern of amountPatterns) {
      const match = line.match(pattern);
      if (match) {
        const amount = parseInt(match[1].replace(/,/g, ''));
        if (!isNaN(amount) && (hasKeyword || amount > maxAmount)) {
          if (hasKeyword) {
            data.amount = amount;
            break;
          } else if (amount > maxAmount && amount < 1000000) { // 100万円以下
            maxAmount = amount;
          }
        }
      }
    }

    if (data.amount) break;
  }

  if (!data.amount && maxAmount > 0) {
    data.amount = maxAmount;
  }

  // 店舗名の抽出（最初の数行から推測）
  const storeKeywords = ['株式会社', '有限会社', '店', 'store', 'shop', 'mart', 'market'];
  const firstLines = lines.slice(0, Math.min(5, lines.length));

  for (const line of firstLines) {
    // キーワードを含む、または長すぎず短すぎない行を店舗名候補とする
    if (line.length >= 3 && line.length <= 30) {
      const hasStoreKeyword = storeKeywords.some(keyword => line.toLowerCase().includes(keyword.toLowerCase()));

      if (hasStoreKeyword || (!data.store && !line.match(/[0-9]{4}/) && !line.match(/[0-9]+円/))) {
        data.store = line;
        if (hasStoreKeyword) break;
      }
    }
  }

  // カテゴリの自動判定
  data.category = categorizeReceipt(text, data.store);

  // メモ（必要に応じて追加情報を記録）
  data.memo = 'OCR自動処理';

  return data;
}

/**
 * テキストと店舗名からカテゴリを自動判定
 * @param {string} text - OCRテキスト
 * @param {string} store - 店舗名
 * @return {string} カテゴリ
 */
function categorizeReceipt(text, store) {
  const lowerText = (text + ' ' + store).toLowerCase();

  // カテゴリキーワードマッピング
  const categoryMap = {
    '食費': ['スーパー', 'コンビニ', '野菜', '肉', '魚', '果物', 'ローソン', 'セブン', 'ファミマ', 'イオン', 'マックスバリュ', 'サミット', 'まいばすけっと'],
    '外食': ['レストラン', '飲食', 'カフェ', '居酒屋', 'マクドナルド', 'スタバ', 'すき家', '吉野家', 'サイゼリヤ'],
    '交通費': ['電車', 'バス', 'タクシー', 'ガソリン', '駐車場', 'suica', 'pasmo', 'icoca'],
    '日用品': ['ドラッグストア', '薬局', '日用品', 'マツモトキヨシ', 'ウエルシア', 'サンドラッグ', 'ココカラファイン'],
    '娯楽': ['映画', 'カラオケ', 'ゲーム', '書籍', 'dvd', 'ブルーレイ'],
    '衣類': ['服', '洋服', 'ユニクロ', 'gu', 'しまむら', 'zara', 'h&m'],
    '医療': ['病院', '薬', 'クリニック', '歯科', '処方'],
    '光熱費': ['電気', 'ガス', '水道', '電力'],
    '通信費': ['携帯', 'スマホ', 'インターネット', 'wifi', 'docomo', 'au', 'softbank'],
  };

  for (const [category, keywords] of Object.entries(categoryMap)) {
    if (keywords.some(keyword => lowerText.includes(keyword.toLowerCase()))) {
      return category;
    }
  }

  return 'その他';
}

/**
 * テスト用関数 - OCR処理のテスト
 */
function testOCR() {
  // テスト用のサンプルテキスト
  const sampleText = `
    スーパーABC
    東京都渋谷区
    2025年11月7日 15:30

    野菜サラダ        ¥380
    お肉パック        ¥1,280
    果物セット        ¥620
    ---------------------------
    小計             ¥2,280
    消費税            ¥228
    合計             ¥2,508

    お預かり         ¥3,000
    お釣り            ¥492
  `;

  const result = extractReceiptData(sampleText);
  Logger.log('テスト結果: ' + JSON.stringify(result, null, 2));
}
