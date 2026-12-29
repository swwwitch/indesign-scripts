# アンカー画像の高さを文字サイズに合わせる

[![Direct](https://img.shields.io/badge/Direct%20Link-IdFitAnchoredImageHeight.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/frame/IdFitAnchoredImageHeight.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdFitAnchoredImageHeight.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

インラインアンカーされた画像フレームの高さを、同じ段落の文字サイズに合わせて縦横比を保ったまま調整します。

### 主な機能

- GREP（`~a`）でアンカーオブジェクトを含む段落を検索
- 画像以外の最大文字サイズを基準に高さを決定
- `resize()` を使うため、フレームだけでなく中の画像も一緒に拡大縮小
- 処理範囲をドキュメント／ストーリー／選択範囲から選択（スクリプト冒頭の設定）

### 使い方

1. 対象のドキュメントを開く（ストーリー／選択範囲を対象にする場合はテキストを選択）
2. スクリプトを実行する

### 制限事項・メモ

- 画像のみの段落（前後に文字なし）は対象外です。
- 単位は処理中だけ mm に変更し、終了時に必ず元へ戻します。
- 処理範囲は `SEARCH_SCOPE` で変更できます（既定は `"document"`）。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/frame/IdFitAnchoredImageHeight.jsx` |
| バージョン | v1.0.1 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-06-01 |
| 最終更新 | 2026-09-30 |

### 更新履歴
- v1.0.4（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.0.1（2026-09-30）

- ローカライズの処理を共通部品に統一（動作は同じ）

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
