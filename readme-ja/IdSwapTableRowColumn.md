# 表の行と列を入れ替え

[![Direct](https://img.shields.io/badge/Direct%20Link-IdSwapTableRowColumn.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/table/IdSwapTableRowColumn.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdSwapTableRowColumn.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

選択した表の行と列を入れ替えます。IdTransposeTableRowsCols.jsx と同じ内容で、ファイル名だけが異なります。

### 主な機能

- テキスト内容に加えて、文字サイズ・フォント・文字色・セルの塗り色・ティントも入れ替え
- セル結合がある場合の扱いをダイアログで選択
- ヘッダー行を転置対象にするかを指定

### 使い方

1. 表、セル、または表内のテキストを選択する
2. スクリプトを実行する
3. ヘッダー行とセル結合の扱いを指定して［OK］

### 制限事項・メモ

- IdTransposeTableRowsCols.jsx と同一の処理です。どちらか一方の利用を推奨します。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/table/IdSwapTableRowColumn.jsx` |
| バージョン | v1.1.5 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2025-11-25 |
| 最終更新 | 2026-11-20 |

### 更新履歴
- v1.1.7（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.1.6（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.1.5（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.1.4（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.1.3（2026-10-19）ダイアログボックスのボタン行の下に余白を追加し、［キャンセル］［OK］だけの行を中央に置く幅の上限を 240px に変更（共通部品の更新）
- v1.1.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.1.1（2026-10-01）

- 右側のボタンだけの行は、ダイアログの内側の幅（左右の余白を除く）が 200px 以内なら中央、それより広ければ右揃えに変更

#### v1.1.0（2026-09-30）

- カーソルがセル内にあるときやセル内の文字を選んでいるときに、表を特定できなかった問題を修正
- フッター行のある表で、転置結果がずれることがある問題を修正
- 行と列の入れ替え処理を IdTransposeTableRowsCols と同じ実装に統一。ボタン行を共通部品に統一し、ボタンを中央に配置

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
