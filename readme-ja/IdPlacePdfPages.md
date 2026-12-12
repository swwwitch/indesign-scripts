# PDF を1ページずつ配置

[![Direct](https://img.shields.io/badge/Direct%20Link-IdPlacePdfPages.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdPlacePdfPages.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdPlacePdfPages.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

選択した PDF の各ページを、InDesign のドキュメントの1ページに1つずつ配置します。ページが足りないときは、最後のページと同じ親ページでページを追加します。

### 主な機能

- PDF の1ページ目から最後のページまでを、順にドキュメントの1ページずつに配置
- ドキュメントのページが足りなければ、最後のページと同じ親ページでページを追加
- ダイアログボックスに PDF のページ数と、追加するページ数を表示（開始ページを変えると更新）
- 進捗に「3 / 12 ページを配置中...」のように全体の数を表示
- 開始ページ：1ページ目／現在のページ
- 配置：原寸でページの中央／ページに合わせる（縦横比を保持）
- トリミング：仕上がり・裁ち落とし・メディア・トリミング・アート・バウンディングボックス（表示レイヤーのみ／すべてのレイヤー）。InDesign の［配置］の設定にも残り、次の既定になる
- まとめて1回で取り消せる

### 使い方

1. 配置先のドキュメントを開き、配置先のレイヤーを作業中のレイヤーにする
2. スクリプトを実行し、PDF を選ぶ
3. 開始ページ・配置・トリミングを選んで［OK］

### 制限事項・メモ

- PDF のページ数は、ファイルを直接読んで表示します。PDF 1.5 以降の圧縮した形式など、読めないファイルでは「読み取れません」と出し、配置しながら数えます。
- どこで配置を止めるかは、最後のページを過ぎると InDesign が異なるページを置くことで見分けています（表示のページ数が読み違っていても、配置は PDF のページ数どおり）。
- 作業中のレイヤーがロック・非表示のときは配置しません。
- 既にあるページの上に重ねて配置します（ページの中身は消しません）。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/page/IdPlacePdfPages.jsx` |
| バージョン | v1.0.0 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-12-12 |
| 最終更新 | 2026-12-12 |

### 更新履歴
- v1.0.0（2026-12-12）公開

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
