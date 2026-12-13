# 白ページを削除

[![Direct](https://img.shields.io/badge/Direct%20Link-IdDeleteBlankPages.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdDeleteBlankPages.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdDeleteBlankPages.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

現在のドキュメントで、親ページのオブジェクトのほかにオブジェクトがないページを削除します。ノンブルや柱だけが表示されているページも対象です。

### 主な機能

- 親ページのオブジェクトのほかにオブジェクトがないページを探して削除する
- 削除する前に、ページ数とページ番号を確認に表示する（既定のボタンは［いいえ］）
- 1回の取り消しで元に戻せる

### 使い方

1. ドキュメントを開く
2. スクリプトを実行する
3. 確認で［はい］を選ぶ

### 制限事項・メモ

- オーバーライドした親ページのオブジェクトは、ページのオブジェクトとして数えます（そのページは残します）。
- 非表示・ロックしたレイヤーのオブジェクトも数えます。
- 空のテキストフレームも、オブジェクトとして数えます。
- ペーストボードにオブジェクトがある見開きは、すべてのページが対象でも残します（ページを削除すると見開きごとペーストボードのオブジェクトが消えるため）。
- すべてのページが対象のときは、先頭のページを残します。
- 見開きのドキュメントでは、削除したあとのページの左右が入れ替わることがあります。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/page/IdDeleteBlankPages.jsx` |
| バージョン | v1.0.0 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-12-13 |
| 最終更新 | 2026-12-13 |

### 更新履歴
- v1.0.0（2026-12-13）初回リリース

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
