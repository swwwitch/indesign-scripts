# Markdown 記法を検索・置換してスタイルを適用

[![Direct](https://img.shields.io/badge/Direct%20Link-IdFindChangeByListMarkdown.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/text/IdFindChangeByListMarkdown.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdFindChangeByListMarkdown.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

Markdown 記法をまとめて検索・置換し、対応する段落スタイルと文字スタイルを適用します。InDesign 付属の FindChangeByList.jsx をベースにしています。

### 主な機能

- 見出し・箇条書き・番号リスト・引用・コードブロック・表組み・画像などに対応
- HTML / MS Word のスタイル名プリセットを切り替え可能
- スコープをドキュメント／ストーリー／選択範囲から選択
- 行頭・行末スペース、連続する空行、HTML コメント、水平線のクリーンアップ

### 使い方

1. 変換したい Markdown テキストを含むドキュメントを開く
2. スクリプトを実行する
3. スコープと形式、各項目のスタイルを指定して［実行］

### 制限事項・メモ

- 変換順序は依存関係を考慮して固定されています（コードブロック→番号リスト→見出し…）。
- すべての置換は 1 回の取り消しで元に戻せます。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/text/IdFindChangeByListMarkdown.jsx` |
| バージョン | v1.0.7 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-03-17 |
| 最終更新 | 2026-11-20 |
| 紹介記事 | https://note.com/dtp_tranist/n/n8c0211d92c96 |

### 更新履歴
- v1.0.9（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.8（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.7（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.0.6（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.0.5（2026-10-19）ダイアログボックスのボタン行の下に余白を追加し、［キャンセル］［OK］だけの行を中央に置く幅の上限を 240px に変更（共通部品の更新）
- v1.0.4（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.0.3（2026-10-01）

- 右側のボタンだけの行は、ダイアログの内側の幅（左右の余白を除く）が 200px 以内なら中央、それより広ければ右揃えに変更

#### v1.0.2（2026-09-30）

- ボタン行・余白・ローカライズの処理を共通部品に統一。ボタンが右のみの行は中央に配置

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
