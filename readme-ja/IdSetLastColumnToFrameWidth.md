# 最終列を伸縮させて表幅をフレーム幅に合わせる

[![Direct](https://img.shields.io/badge/Direct%20Link-IdSetLastColumnToFrameWidth.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/table/IdSetLastColumnToFrameWidth.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdSetLastColumnToFrameWidth.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

カーソルのある表の最終列幅を調整し、表全体の幅を親テキストフレームの幅に合わせます。

### 主な機能

- 最終列以外の列幅を保ったまま、最終列だけを伸縮
- 表を含むテキストフレームの幅を基準にする

### 使い方

1. 表内にカーソルを置く
2. スクリプトを実行する

### 制限事項・メモ

- 表がテキストフレーム内にある必要があります。
- 最終列以外の合計が親フレーム幅を超える場合、最終列の幅は負の値になり得ます。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/table/IdSetLastColumnToFrameWidth.jsx` |
| バージョン | v1.0.1 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-04-17 |
| 最終更新 | 2026-09-30 |

### 更新履歴
- v1.0.4（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.0.1（2026-09-30）

- セル内の文字を選んでいるときに、別の表を取ったり表が見つからなかったりした問題を修正
- 表の選択とローカライズの処理を共通部品に統一

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
