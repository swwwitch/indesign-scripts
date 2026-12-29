# 文字の水平・垂直比率を 100% に戻す

[![Direct](https://img.shields.io/badge/Direct%20Link-IdResetHorizontalVerticalScale.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/text/IdResetHorizontalVerticalScale.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdResetHorizontalVerticalScale.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

ドキュメント内すべてのストーリー（表セル・入れ子の表を含む）を走査し、文字の水平・垂直比率を 100% に戻します。

### 主な機能

- 水平比率・垂直比率のいずれかが 100% でない文字範囲をリセット
- 表セル内の文字も、入れ子の表を含めて再帰的に処理
- 変更した文字範囲の件数を最後に表示

### 使い方

1. 対象のドキュメントを開く
2. スクリプトを実行する

### 制限事項・メモ

- 処理全体が 1 回の取り消しにまとまります。
- 対象はアクティブドキュメント内のすべてのストーリーです。範囲は指定できません。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/text/IdResetHorizontalVerticalScale.jsx` |
| バージョン | v1.0.1 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-07-19 |
| 最終更新 | 2026-09-30 |

### 更新履歴
- v1.0.4（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.0.1（2026-09-30）

- ローカライズの処理を共通部品に統一（動作は同じ）

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
