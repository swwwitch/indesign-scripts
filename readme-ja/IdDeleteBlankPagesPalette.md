# 白ページを削除

[![Direct](https://img.shields.io/badge/Direct%20Link-IdDeleteBlankPagesPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdDeleteBlankPagesPalette.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdDeleteBlankPagesPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

現在のドキュメントで、親ページのオブジェクトのほかにオブジェクトがないページをパレットに一覧し、選んだページに移動してから削除します。ノンブルや柱だけが表示されているページも対象です。

### 主な機能

- 対象のページがあればパレットに一覧する。無ければメッセージだけ
- 一覧で選んだページに移動する（開いたときは先頭のページに移動）
- ［削除］：選んでいるページに移動してから削除し、次のページに移動する
- ［すべて削除］：一覧のページをまとめて削除する（確認の既定のボタンは［いいえ］）
- ［更新］：アクティブなドキュメントのページを読み直す
- 削除は1ページごと（［すべて削除］は1回）の取り消しで元に戻せる

### 使い方

1. ドキュメントを開く
2. スクリプトを実行する
3. 一覧でページを選んで確かめ、［削除］をクリックする（次のページに移動するので、続けて［削除］で消せる）
4. 終わったら［閉じる］（または Esc）

### 制限事項・メモ

- 親ページのオブジェクトは、オーバーライドしたものも数えません。オーバーライドしたテキストフレームに文字があっても、ページごと削除します。
- 非表示・ロックしたレイヤーのオブジェクトも数えます。
- 空のテキストフレームも、オブジェクトとして数えます。
- ペーストボードにオブジェクトがある見開きは、すべてのページが対象でも一覧に入れません（ページを削除すると見開きごとペーストボードのオブジェクトが消えるため）。
- すべてのページが対象のときは、先頭のページを一覧に入れません。
- パレットを開いている間にオブジェクトを置いたページは、削除する直前に確かめて残します。
- 見開きのドキュメントでは、削除したあとのページの左右が入れ替わることがあります。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/page/IdDeleteBlankPagesPalette.jsx` |
| バージョン | v1.1.0 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-12-13 |
| 最終更新 | 2026-12-13 |

### 更新履歴
- v1.1.0（2026-12-13）対象のページをパレットに一覧し、選んだページに移動してから1ページずつ削除できるようにした。オーバーライドした親ページのオブジェクトも数えないようにした（ファイル名を IdDeleteBlankPagesPalette.jsx に変更）
- v1.0.0（2026-12-13）初回リリース

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
