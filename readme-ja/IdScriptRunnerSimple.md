# ExtendScript ファイルを選んで実行（最小構成）

[![Direct](https://img.shields.io/badge/Direct%20Link-IdScriptRunnerSimple.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/runner/IdScriptRunnerSimple.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdScriptRunnerSimple.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

ExtendScript ファイルを 1 つ選んで実行するだけの最小構成のランチャーです。

### 主な機能

- ファイル選択ダイアログから実行するスクリプトを指定
- 選択されたファイルをそのまま実行

### 使い方

1. スクリプトを実行する
2. 実行したい ExtendScript ファイルを選ぶ

### 制限事項・メモ

- エラー処理や拡張子チェックはありません。必要な場合は IdScriptRunner.jsx を使ってください。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/runner/IdScriptRunnerSimple.jsx` |
| バージョン | v1.0.1 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-04-17 |
| 最終更新 | 2026-09-30 |

### 更新履歴
- v1.0.4（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.0.1（2026-09-30）

- ローカライズとファイル選択の処理を共通の書き方に統一（動作は同じ）

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
