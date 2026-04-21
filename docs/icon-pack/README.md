# GuanttScope icon pack

このディレクトリには、GuanttScope で利用しているアイコン関連ファイルをまとめています。

## 主な配置先

- `src-tauri/icons/` : Tauri アプリ / インストーラー用アイコン
- `src/assets/app-icons/` : WebView 側の favicon / apple touch icon
- `docs/icon-pack/source/` : 元画像
- `docs/icon-pack/optional/` : 任意利用の派生ファイル

## 含まれる主なファイル

- `source/app-icon-source.png` : 1024x1024 透過 PNG
- `source/app-icon-source.svg` : 編集用 SVG
- `src-tauri/icons/icon.ico`
- `src-tauri/icons/icon.png`
- `src-tauri/icons/32x32.png`
- `src-tauri/icons/128x128.png`
- `src-tauri/icons/128x128@2x.png`
- `src/assets/app-icons/favicon.ico`
- `src/assets/app-icons/favicon-16x16.png`
- `src/assets/app-icons/favicon-32x32.png`
- `src/assets/app-icons/apple-touch-icon.png`

## Tauri 設定

`src-tauri/tauri.conf.json` の `bundle.icon` で `src-tauri/icons/` 配下を参照しています。
