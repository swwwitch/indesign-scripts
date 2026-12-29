# 近接するオブジェクトを行・列単位でグループ化

[![Direct](https://img.shields.io/badge/Direct%20Link-IdSmartGroup.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/group/IdSmartGroup.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdSmartGroup.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

選択したオブジェクトを水平方向（行）または垂直方向（列）の近さでまとめてグループ化します。ダイアログ表示中はグループ範囲を赤い枠のプレビューで確認できます。

### 主な機能

- 方向（水平／垂直）をラジオボタンで切り替え
- 許容値をスライダーで 0〜50 の範囲で調整（単位は定規の単位）
- グループ化される範囲を最上位の非印刷レイヤーに赤い枠でリアルタイム表示（［プレビューを表示］でオン／オフ）
- ダイアログを閉じるとプレビューは自動的に削除

### 使い方

1. グループ化したいオブジェクトを選択する
2. スクリプトを実行する
3. 方向と許容値を調整し、プレビューを確認して［OK］

### 制限事項・メモ

- プレビューは "SmartGroup Preview" という非印刷レイヤーに描かれ、終了時に削除されます。
- グループ化には 1 つのまとまりに 2 つ以上のオブジェクトが必要です。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/group/IdSmartGroup.jsx` |
| バージョン | v1.1.6 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-04-11 |
| 最終更新 | 2026-11-20 |

### 更新履歴
- v1.1.8（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.1.7（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.1.6（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.1.5（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.1.4（2026-10-19）ダイアログボックスのボタン行の下に余白を追加し、［キャンセル］［OK］だけの行を中央に置く幅の上限を 240px に変更（共通部品の更新）
- v1.1.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.1.2（2026-10-01）

- 右側のボタンだけの行は、ダイアログの内側の幅（左右の余白を除く）が 200px 以内なら中央、それより広ければ右揃えに変更

#### v1.1.1（2026-09-30）

- ボタン行・余白・ローカライズの処理を共通部品に統一（動作は同じ）

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
