# Contributing

GuanttScope への Issue / Pull Request は歓迎します。

## 開発の前提

- Node.js / npm
- Rust ツールチェーン
- Windows では Microsoft C++ Build Tools / WebView2

## セットアップ

```bash
npm install
npm run tauri:dev
```

## 変更方針

- UI 文言は日本語を基本とします。
- Angular 21 を前提にします。
- ガント描画には `frappe-gantt` を使用します。
- 既存の CSV / Excel 入出力互換性を大きく壊す変更は、README の更新も合わせて行ってください。

## Pull Request

- 変更内容の概要
- 画面変更がある場合はスクリーンショット
- 既知の制約や未確認事項

を記載してください。
