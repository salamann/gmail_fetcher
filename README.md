# gmail_fetch

Google Apps Script で Gmail の特定メールを抽出し、Google スプレッドシートに記録するスクリプトです。

## 概要

- `rakuten_shoken.js` に複数のメール取り込み処理を実装
- `appsscript.json` は GAS プロジェクト設定
- `local_config.js` はローカル固有の設定を格納し、`.gitignore` で管理対象外にしています

## 使い方

1. このリポジトリをクローン
2. `clasp` を使って GAS プロジェクトにデプロイ
3. `rakuten_shoken.js` 内の関数を Google Apps Script から実行

### ローカル設定

`local_config.js` には公開したくないローカル設定を入れます。

このファイルは `.gitignore` で無視されています。

## 主要ファイル

- `rakuten_shoken.js`: Gmail から特定メールを検索してスプレッドシートに書き込む処理
- `appsscript.json`: Google Apps Script プロジェクトの構成
- `local_config.js`: ローカル限定の設定値
- `.gitignore`: `local_config.js` と `.clasp.json` を無視

## 注意

- このリポジトリには実行時のメール本文や個人情報を含めないでください
- `local_config.js` には必ず機密情報や個人名を格納し、GitHub には公開しないでください
