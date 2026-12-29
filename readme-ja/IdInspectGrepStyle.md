# 正規表現スタイルの設定を一覧・書き出し

[![Direct](https://img.shields.io/badge/Direct%20Link-IdInspectGrepStyle.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdInspectGrepStyle.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdInspectGrepStyle.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

ドキュメント内の段落スタイルに設定された正規表現スタイル（GREP スタイル）を一覧表示し、テキストへ書き出します。

### 主な機能

- 段落スタイル／適用される文字スタイル／正規表現を 3 列で表示
- 任意の列でソート
- 一覧全体と、重複を除いた正規表現リストをテキストとして書き出し
- 書き出し先はデスクトップ（ファイル名にドキュメント名とタイムスタンプを付与）

### 使い方

1. 対象のドキュメントを開く
2. スクリプトを実行する
3. 必要に応じて［テキストに書き出し…］

### 制限事項・メモ

- 正規表現スタイルが 1 件も無い場合はメッセージを表示して終了します。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/style/IdInspectGrepStyle.jsx` |
| バージョン | v1.0.5 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-05-04 |
| 最終更新 | 2026-11-20 |

### 更新履歴
- v1.0.7（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.6（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.5（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.0.4（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.0.3（2026-10-19）ダイアログボックスのボタン行の下に余白を追加し、［キャンセル］［OK］だけの行を中央に置く幅の上限を 240px に変更（共通部品の更新）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.0.1（2026-09-30）

- 一覧の並べ替えが遅く、並びが狂うことがある問題を修正
- ボタン行を共通部品に統一し、［テキストに書き出し…］を左、［閉じる］を右に配置

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
