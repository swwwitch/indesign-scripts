# 行送りを自動行送り（％指定）に切り替える

[![Direct](https://img.shields.io/badge/Direct%20Link-IdAutoLeadingCalc.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/text/IdAutoLeadingCalc.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdAutoLeadingCalc.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

選択テキストの現在の行送り（絶対値）と文字サイズから行送り％を段落ごとに逆算し、自動行送りに切り替えます。

### 主な機能

- 段落ごとに「行送り ÷ 文字サイズ」で％を逆算し、自動行送り量として設定
- 行送りを「自動」に切り替え、基準位置を仮想ボディの上／右に設定
- テキスト範囲選択・テキストフレーム選択・グループ（ネスト含む）に対応
- 処理後に選択を選び直して文字パネルの表示を更新

### 使い方

1. 対象のテキストまたはテキストフレームを選択する
2. スクリプトを実行する

### 制限事項・メモ

- すでに自動行送りの段落は逆算できないためスキップします。
- ダイアログは表示せず、実行するとその場で適用します。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/text/IdAutoLeadingCalc.jsx` |
| バージョン | v1.0.1 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-07-09 |
| 最終更新 | 2026-09-30 |

### 更新履歴
- v1.0.4（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.0.1（2026-09-30）

- ローカライズとテキスト選択の判定を共通の書き方に統一（動作は同じ）

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
