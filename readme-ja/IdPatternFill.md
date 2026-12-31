# 選択したオブジェクトに Illustrator のパターンを貼り込む

[![Direct](https://img.shields.io/badge/Direct%20Link-IdPatternFill.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/frame/IdPatternFill.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdPatternFill.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

InDesign で選択したオブジェクトの中に、Illustrator のパターンスウォッチで塗った .ai ファイルをリンクで配置します。InDesign にはないパターンの塗りを、Illustrator のパターンを使って補うスクリプトです。

### 主な機能

- Illustrator で開いているドキュメントから、パターンスウォッチを柄の見本から選択
- 拡大・縮小率、角度、外側の余白を指定
- 選択した複数のオブジェクトにまとめて配置（オブジェクトごとに、その大きさの .ai を作成）
- 長方形・楕円形・多角形など、オブジェクトの形で切り抜き
- リンクで配置するので、.ai を Illustrator で直してリンクを更新すれば反映される
- 配置は1回の取り消しで元に戻せる

### 使い方

1. 使いたいパターンスウォッチのあるドキュメントを Illustrator で開いておく
2. InDesign のドキュメントを保存し、パターンを入れるオブジェクトを選択する
3. スクリプトを実行し、ドキュメントを選び、パターンの見本をクリックする（ダブルクリックで［OK］と同じ）
4. オプションを決めて［OK］をクリックする

### オプション

- 拡大・縮小率：パターンだけを拡大・縮小します（1〜1000%）
- 角度：パターンだけを回転します。オブジェクトが回転しているときは、オブジェクトの向きが基準です
- 外側の余白：オブジェクトより大きめに作る幅です。あとでオブジェクトを少し広げても、柄が足りなくなりません

### 制限事項・メモ

- .ai は、InDesign ドキュメントと同じ階層の「Links」フォルダーに保存します（なければ作成）。以前のファイルは上書きしません。
- ファイル名は英数字とハイフンだけの「ドキュメント名-pattern-01.ai」です。ドキュメント名の日本語などは除き、英数字がなければ「pattern-01.ai」にします。
- 見本は、100%の柄を約42mm四方で切り取ったものです。拡大・縮小率と角度は反映しません。
- 見本を作るのは300個までです。超えた分は、マスにポインターを合わせるか、クリックすると名前で確認できます。
- 取り消しをしても、作成した .ai は残ります。不要なら削除してください。
- すでに画像などが入っているオブジェクトは、確認のうえで中身を置き換えます。
- テキストフレーム、直線、ロックしたオブジェクトは対象外です。
- グループを選ぶと、中のオブジェクトそれぞれに配置します。
- パターンの新規作成はしません。Illustrator の［オブジェクト］メニューの［パターン］→［作成］で作っておいてください。
- InDesign 2027 と Illustrator 2027 で動作を確認しています。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/frame/IdPatternFill.jsx` |
| バージョン | v1.0.0 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-12-31 |
| 最終更新 | 2026-12-31 |

### 更新履歴

- v1.0.0（2026-12-31）初版

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
