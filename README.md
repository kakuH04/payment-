# レシート自動処理システム（Google Workspace版）

レシート写真をアップロードするだけで、自動的にOCR処理を行い、Google Sheetsの支出管理表に追加・集計するシステムです。

## 特徴

✨ **完全無料** - Google Workspaceの無料機能のみを使用（追加料金なし）

## 機能

- 📸 **レシート画像アップロード**: Webインターフェースから簡単アップロード
- 🔍 **自動OCR処理**: Google Driveの無料OCR機能でテキスト抽出
- 📊 **自動スプレッドシート更新**: 日付、店舗名、金額、カテゴリを自動記録
- 💾 **画像自動保存**: Google Driveに月別フォルダで整理保存
- 📈 **自動集計**: 月次・カテゴリ別の支出を自動計算
- 💰 **完全無料**: 外部APIや有料サービス不要

## システム構成

```
レシート写真アップロード
    ↓
Google Apps Script Webアプリ
    ↓
Google Drive OCR（無料）
    ↓
データ解析・抽出
    ↓
Google Sheets更新 + Google Drive保存
```

## 必要な環境

- Googleアカウント（無料）
- Google Sheets（無料）
- Google Drive（無料・15GB）
- Google Apps Script（無料）

**追加費用は一切かかりません！**

## セットアップ

詳細なセットアップ手順は以下のドキュメントを参照してください：

1. [スプレッドシートのテンプレート設定](docs/sheet-template.md)
2. [デプロイメントガイド](docs/deployment-guide.md)

## クイックスタート

### 1. Google Sheetsの準備

1. 新しいスプレッドシートを作成
2. `docs/sheet-template.md` に従ってシートを設定

### 2. Apps Scriptのデプロイ

1. Google Sheetsから `拡張機能` → `Apps Script` を開く
2. `gas/` フォルダ内の各ファイル（.gs）をコピー
3. Webアプリとしてデプロイ

**APIキーの設定は不要です！**

## ファイル構成

```
payment-/
├── README.md                 # このファイル
├── gas/                      # Google Apps Script コード
│   ├── Code.gs              # メインエントリーポイント
│   ├── ReceiptProcessor.gs  # レシート処理ロジック
│   ├── SheetManager.gs      # スプレッドシート操作
│   ├── DriveManager.gs      # Drive操作
│   ├── OCRProcessor.gs      # 無料OCR処理
│   └── appsscript.json      # Apps Script設定
└── docs/                     # ドキュメント
    ├── sheet-template.md    # スプレッドシートテンプレート
    └── deployment-guide.md  # デプロイメントガイド
```

## 使用方法

1. デプロイされたWebアプリのURLにアクセス
2. レシート写真をアップロード
3. 自動的にOCR処理が実行され、スプレッドシートに記録される
4. 必要に応じて内容を手動で修正可能

## スプレッドシートの形式

| 日付 | 店舗名 | カテゴリ | 金額 | メモ | レシート画像URL |
|------|--------|----------|------|------|-----------------|
| 2025/11/07 | スーパーA | 食費 | 3,280 | 野菜・肉 | [リンク] |

## セキュリティ

- Webアプリは認証されたユーザーのみアクセス可能に設定
- アップロードされた画像は個人のGoogle Driveに保存
- 外部サービスへのデータ送信なし

## ライセンス

MIT License

## 注意事項

- Google Driveの無料ストレージは15GBまで
- OCRの精度は画像品質に依存します（明るく鮮明な写真を推奨）
- 個人情報を含むレシートの取り扱いには注意してください
- レシート画像は縦向き・高解像度がOCR精度向上に有効です
