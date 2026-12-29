# 表の罫線をプレビュー付きで描画・消去

[![Direct](https://img.shields.io/badge/Direct%20Link-IdSmartBorderBuilder.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/table/IdSmartBorderBuilder.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdSmartBorderBuilder.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

選択した表セルに対して、モード・線幅・カラー・濃淡を指定しながら罫線をプレビュー付きで描画・消去します。

### 主な機能

- モードは「すべて／外枠のみ／内側のみ／水平線のみ／垂直線のみ／下端のみ／右端のみ／見出し行／見出し列／左右の外枠を消去／すべて消去」
- モード切り替えのショートカットキー（A/E/I/H/V/B/U/L/R/C）に対応
- 線幅はドキュメントの線幅単位に追従し、プリセット選択とステップボタン（∧∨）・↑↓ キーでの増減が可能
- スウォッチによるカラー指定と、0〜100 の濃淡（Tint）調整
- ［標準モード］／［プレビュー］トグルボタンで画面モードを切り替え
- 前回 OK で確定した設定を記憶し、次回起動時に復元

### 使い方

1. 罫線を設定したい表セルを選択する
2. スクリプトを実行する
3. モード・線幅・カラー・濃淡を指定して［OK］

### 制限事項・メモ

- 表の一部を選択した場合も、選択範囲の矩形からセルを再構築して処理します。矩形に一部でも掛かる結合セルも対象に含めます。
- 「既存の罫線を消してから引く」を OFF にすると既存の罫線を残したまま上書きできます。
- ダイアログ終了後は実行前の選択状態を復元します。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/table/IdSmartBorderBuilder.jsx` |
| バージョン | v1.7.6 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-04-11 |
| 最終更新 | 2026-11-20 |
| 紹介記事 | https://note.com/dtp_tranist/n/n8c1bcb9a2844 |

### 更新履歴
- v1.7.8（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.7.7（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.7.6（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.7.5（2026-11-06）起動時に「dlg is undefined」のエラーで止まる不具合を修正
- v1.7.4（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.7.3（2026-10-19）ダイアログボックスのボタン行の下に余白を追加し、［キャンセル］［OK］だけの行を中央に置く幅の上限を 240px に変更（共通部品の更新）
- v1.7.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.7.1（2026-09-30）

- ボタン行・プレビュー画面モードの切り替え・ローカライズの処理を共通部品に統一

#### v1.7.0（2026-09-27）

- 線幅・濃淡の欄にステップボタン（∧∨）を追加。↑↓キーもステップボタンと同じ処理で増減するように変更（線幅は0.1ずつ、濃淡は次の整数へ。shift＋で次の10の倍数へ）

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
