# Collection Database GAS Project

Google Apps Script (GAS) プロジェクトです。

## セットアップ

### 1. 依存関係のインストール
```bash
npm install
```

### 2. claspの認証とプロジェクトの同期
```bash
npm run setup
```

## 使用方法

### ファイルの監視と自動プッシュ
```bash
npm run watch
```

### 手動でのプッシュ
```bash
npm run push
```

### リモートからのプル
```bash
npm run pull
```

### スクリプトエディタを開く
```bash
npm run open
```

### ログの確認
```bash
npm run logs
```

### デプロイ
```bash
npm run deploy
```

## ファイル構成

- `src/main.gs` - メイン処理
- `src/menu.gs` - UIメニュー管理
- `src/config.gs` - 設定管理
- `src/util.gs` - ユーティリティ関数
- `.clasp.json` - clasp設定
- `appsscript.json` - GASマニフェスト

## 機能

- スプレッドシートのカスタムメニュー
- 設定管理（PropertiesService）
- エラーハンドリング
- ログ出力
- リトライ機能
- ユーティリティ関数 