# 段落の開始位置を「次の段」に設定

[![Direct](https://img.shields.io/badge/Direct%20Link-IdKeepOptionNextColumn.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/text/IdKeepOptionNextColumn.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdKeepOptionNextColumn.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

選択した段落の「段落の開始位置」を「次の段（フレーム）」に設定します。

### 主な機能

- `startParagraph` に `NEXT_COLUMN` を設定
- 段落開始位置を設定できない選択の場合はメッセージを表示

### 使い方

1. 対象の段落にカーソルを置くか、段落を選択する
2. スクリプトを実行する

### 制限事項・メモ

- テキストフレームの最終行などを次の段や次のフレームへ送りたいときに使います。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/text/IdKeepOptionNextColumn.jsx` |
| バージョン | v1.0.1 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-06-27 |
| 最終更新 | 2026-09-30 |

### 更新履歴
- v1.0.4（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.0.1（2026-09-30）

- ローカライズの処理を共通部品に統一（動作は同じ）

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
