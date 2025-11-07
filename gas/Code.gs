/**
 * レシート自動処理システム - メインエントリーポイント
 * 完全無料版（Google Workspace標準機能のみ使用）
 */

/**
 * Webアプリの表示（GET リクエスト）
 */
function doGet() {
  return HtmlService.createHtmlOutput(getHtmlContent())
    .setTitle('レシート自動処理システム')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * レシート画像のアップロード処理（POST リクエスト）
 */
function doPost(e) {
  try {
    // アップロードされたファイルを取得
    const fileBlob = e.parameter.file;
    const fileName = e.parameter.filename || 'receipt.jpg';

    if (!fileBlob) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'ファイルがアップロードされていません'
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // レシート処理を実行
    const result = processReceipt(fileBlob, fileName);

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    Logger.log('Error in doPost: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      error: 'エラーが発生しました: ' + error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * テスト用関数 - スプレッドシートのメニューから実行可能
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('レシート処理')
    .addItem('Webアプリを開く', 'openWebApp')
    .addItem('設定を確認', 'checkSettings')
    .addToUi();
}

/**
 * WebアプリのURLを表示
 */
function openWebApp() {
  const url = ScriptApp.getService().getUrl();
  const ui = SpreadsheetApp.getUi();
  ui.alert('WebアプリのURL', url, ui.ButtonSet.OK);
}

/**
 * 設定の確認
 */
function checkSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  // シートの存在確認
  const expenseSheet = ss.getSheetByName('支出管理');
  const summarySheet = ss.getSheetByName('月次集計');

  let message = '【設定確認】\n\n';
  message += 'スプレッドシートID: ' + ss.getId() + '\n';
  message += '支出管理シート: ' + (expenseSheet ? '✓ あり' : '✗ なし（作成が必要）') + '\n';
  message += '月次集計シート: ' + (summarySheet ? '✓ あり' : '✗ なし（作成が必要）') + '\n\n';

  // Driveフォルダの確認
  try {
    const folder = getDriveFolder();
    message += 'Driveフォルダ: ✓ あり (' + folder.getName() + ')\n';
  } catch (e) {
    message += 'Driveフォルダ: ✗ なし（自動作成されます）\n';
  }

  ui.alert('設定確認', message, ui.ButtonSet.OK);
}

/**
 * HTMLコンテンツの生成
 */
function getHtmlContent() {
  return `
<!DOCTYPE html>
<html>
<head>
  <base target="_top">
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>レシート自動処理システム</title>
  <style>
    * {
      margin: 0;
      padding: 0;
      box-sizing: border-box;
    }

    body {
      font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
      background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
      min-height: 100vh;
      display: flex;
      justify-content: center;
      align-items: center;
      padding: 20px;
    }

    .container {
      background: white;
      border-radius: 20px;
      box-shadow: 0 20px 60px rgba(0, 0, 0, 0.3);
      padding: 40px;
      max-width: 500px;
      width: 100%;
    }

    h1 {
      color: #333;
      text-align: center;
      margin-bottom: 10px;
      font-size: 24px;
    }

    .subtitle {
      text-align: center;
      color: #666;
      margin-bottom: 30px;
      font-size: 14px;
    }

    .upload-area {
      border: 3px dashed #667eea;
      border-radius: 15px;
      padding: 40px;
      text-align: center;
      cursor: pointer;
      transition: all 0.3s;
      margin-bottom: 20px;
    }

    .upload-area:hover {
      border-color: #764ba2;
      background: #f8f9ff;
    }

    .upload-area.dragover {
      border-color: #764ba2;
      background: #f0f0ff;
    }

    .upload-icon {
      font-size: 48px;
      margin-bottom: 10px;
    }

    input[type="file"] {
      display: none;
    }

    .button {
      width: 100%;
      padding: 15px;
      background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
      color: white;
      border: none;
      border-radius: 10px;
      font-size: 16px;
      font-weight: bold;
      cursor: pointer;
      transition: transform 0.2s;
      margin-top: 10px;
    }

    .button:hover {
      transform: translateY(-2px);
    }

    .button:disabled {
      opacity: 0.5;
      cursor: not-allowed;
      transform: none;
    }

    .preview {
      margin: 20px 0;
      text-align: center;
    }

    .preview img {
      max-width: 100%;
      max-height: 300px;
      border-radius: 10px;
      box-shadow: 0 5px 15px rgba(0, 0, 0, 0.2);
    }

    .status {
      margin-top: 20px;
      padding: 15px;
      border-radius: 10px;
      text-align: center;
      font-weight: bold;
    }

    .status.success {
      background: #d4edda;
      color: #155724;
      border: 1px solid #c3e6cb;
    }

    .status.error {
      background: #f8d7da;
      color: #721c24;
      border: 1px solid #f5c6cb;
    }

    .status.processing {
      background: #d1ecf1;
      color: #0c5460;
      border: 1px solid #bee5eb;
    }

    .loader {
      border: 4px solid #f3f3f3;
      border-top: 4px solid #667eea;
      border-radius: 50%;
      width: 40px;
      height: 40px;
      animation: spin 1s linear infinite;
      margin: 20px auto;
    }

    @keyframes spin {
      0% { transform: rotate(0deg); }
      100% { transform: rotate(360deg); }
    }

    .result-details {
      background: #f8f9fa;
      padding: 15px;
      border-radius: 10px;
      margin-top: 15px;
      text-align: left;
    }

    .result-details p {
      margin: 5px 0;
      color: #333;
    }
  </style>
</head>
<body>
  <div class="container">
    <h1>📸 レシート自動処理</h1>
    <p class="subtitle">完全無料 - Google Workspace版</p>

    <div class="upload-area" id="uploadArea">
      <div class="upload-icon">📄</div>
      <p>レシート画像をドラッグ＆ドロップ</p>
      <p style="color: #999; font-size: 14px; margin-top: 10px;">または</p>
      <input type="file" id="fileInput" accept="image/*" capture="environment">
      <button class="button" onclick="document.getElementById('fileInput').click()">
        ファイルを選択
      </button>
    </div>

    <div id="preview" class="preview"></div>

    <button id="uploadBtn" class="button" style="display: none;">
      アップロードして処理
    </button>

    <div id="status"></div>
  </div>

  <script>
    let selectedFile = null;

    const uploadArea = document.getElementById('uploadArea');
    const fileInput = document.getElementById('fileInput');
    const preview = document.getElementById('preview');
    const uploadBtn = document.getElementById('uploadBtn');
    const status = document.getElementById('status');

    // ドラッグ＆ドロップの処理
    uploadArea.addEventListener('dragover', (e) => {
      e.preventDefault();
      uploadArea.classList.add('dragover');
    });

    uploadArea.addEventListener('dragleave', () => {
      uploadArea.classList.remove('dragover');
    });

    uploadArea.addEventListener('drop', (e) => {
      e.preventDefault();
      uploadArea.classList.remove('dragover');

      const files = e.dataTransfer.files;
      if (files.length > 0) {
        handleFile(files[0]);
      }
    });

    // ファイル選択の処理
    fileInput.addEventListener('change', (e) => {
      if (e.target.files.length > 0) {
        handleFile(e.target.files[0]);
      }
    });

    // ファイル処理
    function handleFile(file) {
      if (!file.type.startsWith('image/')) {
        showStatus('画像ファイルを選択してください', 'error');
        return;
      }

      selectedFile = file;

      // プレビュー表示
      const reader = new FileReader();
      reader.onload = (e) => {
        preview.innerHTML = '<img src="' + e.target.result + '" alt="Preview">';
        uploadBtn.style.display = 'block';
        status.innerHTML = '';
      };
      reader.readAsDataURL(file);
    }

    // アップロード処理
    uploadBtn.addEventListener('click', async () => {
      if (!selectedFile) return;

      uploadBtn.disabled = true;
      showStatus('処理中...', 'processing');
      status.innerHTML += '<div class="loader"></div>';

      try {
        // 画像をBase64に変換
        const base64 = await fileToBase64(selectedFile);

        // Google Apps Scriptに送信
        const formData = new FormData();
        formData.append('file', base64);
        formData.append('filename', selectedFile.name);

        const response = await fetch(window.location.href, {
          method: 'POST',
          body: formData
        });

        const result = await response.json();

        if (result.success) {
          showStatus('✓ 処理完了！スプレッドシートに記録しました', 'success');
          if (result.data) {
            showResultDetails(result.data);
          }

          // リセット
          setTimeout(() => {
            resetForm();
          }, 5000);
        } else {
          showStatus('✗ エラー: ' + result.error, 'error');
          uploadBtn.disabled = false;
        }
      } catch (error) {
        showStatus('✗ エラーが発生しました: ' + error.message, 'error');
        uploadBtn.disabled = false;
      }
    });

    // ファイルをBase64に変換
    function fileToBase64(file) {
      return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result);
        reader.onerror = reject;
        reader.readAsDataURL(file);
      });
    }

    // ステータス表示
    function showStatus(message, type) {
      status.className = 'status ' + type;
      status.innerHTML = message;
    }

    // 結果詳細の表示
    function showResultDetails(data) {
      const details = document.createElement('div');
      details.className = 'result-details';
      details.innerHTML = '<p><strong>抽出された情報：</strong></p>' +
                         '<p>日付: ' + (data.date || '不明') + '</p>' +
                         '<p>店舗: ' + (data.store || '不明') + '</p>' +
                         '<p>金額: ' + (data.amount || '不明') + '</p>' +
                         '<p>カテゴリ: ' + (data.category || '不明') + '</p>';
      status.appendChild(details);
    }

    // フォームをリセット
    function resetForm() {
      selectedFile = null;
      preview.innerHTML = '';
      uploadBtn.style.display = 'none';
      uploadBtn.disabled = false;
      status.innerHTML = '';
      fileInput.value = '';
    }
  </script>
</body>
</html>
  `;
}
