# 段落スタイルの正規表現スタイルを適用・管理

[![Direct](https://img.shields.io/badge/Direct%20Link-IdGrepStyleApplier.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdGrepStyleApplier.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdGrepStyleApplier.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

段落スタイルに正規表現スタイル（GREP スタイル）を適用・管理します。ルールと文字スタイルを選び、複数の段落スタイルへまとめて反映できます。

### 主な機能

- 登録済みルール（箇条書きラベル／言語設定／スマル／目次の数字／インライングラフィック）から選択
- 専用ダイアログでカスタムルールを追加
- 文字スタイルの選択と新規作成（ルールに応じた初期設定を自動適用）
- 適用先の段落スタイルを複数選択（Option/Alt クリックで全選択／全解除）
- 同じ段落スタイル内に同一の正規表現がある場合は上書き

### 使い方

1. 対象のドキュメントを開く
2. スクリプトを実行する
3. ルール・文字スタイル・適用先の段落スタイルを選んで［OK］

### 制限事項・メモ

- 必須項目（段落スタイル／文字スタイル）が未選択のあいだ OK ボタンは無効です。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/style/IdGrepStyleApplier.jsx` |
| バージョン | v1.0.6 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-05-03 |
| 最終更新 | 2026-11-20 |

### 更新履歴
- v1.0.8（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.7（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.6（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.0.5（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.0.4（2026-10-19）ダイアログボックスのボタン行の下に余白を追加し、［キャンセル］［OK］だけの行を中央に置く幅の上限を 240px に変更（共通部品の更新）
- v1.0.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

#### v1.0.2（2026-10-01）

- 右側のボタンだけの行は、ダイアログの内側の幅（左右の余白を除く）が 200px 以内なら中央、それより広ければ右揃えに変更

#### v1.0.1（2026-09-30）

- 英字の言語設定ルールの既定の文字スタイル名が「currentLang-US」になっていた問題を修正（IdStyleSetup と同じ「lang-US」に）
- ボタン行・余白・ローカライズの処理を共通部品に統一。ボタンを中央に配置

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
