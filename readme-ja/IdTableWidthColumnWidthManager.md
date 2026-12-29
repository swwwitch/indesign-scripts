# 表全体の幅と列幅をまとめて調整

[![Direct](https://img.shields.io/badge/Direct%20Link-IdTableWidthColumnWidthManager.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/table/IdTableWidthColumnWidthManager.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdTableWidthColumnWidthManager.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

選択位置から対象の表を特定し、表全体の幅と列の幅をプレビュー付きでまとめて調整します。

### 主な機能

- 表全体の幅は「変更しない／自動調整／親フレームいっぱいに／指定」
- 列の幅は「均等に／自動調整／自動調整を維持／最終列のみ調整／指定」
- 常時プレビューと、実行前の選択状態の復元
- 指定値は定規の単位で入力でき、ステップボタン（∧∨）と ↑↓ キーで増減（Shift: 次の10の倍数へ、Option: ±0.1）

### 使い方

1. 表内にカーソルを置く
2. スクリプトを実行する
3. 表全体の幅と列の幅を指定して［OK］

### 制限事項・メモ

- 列の幅で「指定」を選んだ場合、表全体の幅より列の幅が優先され、表全体の幅は「列の幅 × 列数」で自動更新されます。
- 「自動調整を維持」は、自動調整で得た各列幅を基準に、表全体の幅の増減差分を列数で均等配分します。
- 「最終列のみ調整」は、最終列以外の現在の幅を維持したまま最終列だけを調整します。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/table/IdTableWidthColumnWidthManager.jsx` |
| バージョン | v1.3.4 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-04-18 |
| 最終更新 | 2026-11-20 |

### 更新履歴
- v1.3.6（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.3.5（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.3.4（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.3.3（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.3.2（2026-10-19）ダイアログボックスのボタン行の下に余白を追加し、［キャンセル］［OK］だけの行を中央に置く幅の上限を 240px に変更（共通部品の更新）
- v1.3.1（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.3.0（2026-09-30）

- 単語や段落などのテキスト選択からも表を特定できるように変更
- 画面モードの切り替えボタンの表記を、他のスクリプトと同じ「押すと切り替わる先」に統一
- ボタン行・表の選択・ローカライズの処理を共通部品に統一

#### v1.2.0（2026-09-27）

- ［指定］の数値欄にステップボタン（∧∨）を追加。↑↓キーもステップボタンと同じ処理で増減するように変更（次の整数へ、shift＋で次の10の倍数へ、option＋で0.1ずつ）

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
