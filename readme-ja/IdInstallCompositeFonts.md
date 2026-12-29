# Document fonts の合成フォントを環境設定へ

[![Direct](https://img.shields.io/badge/Direct%20Link-IdInstallCompositeFonts.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/font/IdInstallCompositeFonts.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdInstallCompositeFonts.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

開いているドキュメントと同じ階層の「Document fonts」フォルダーにある合成フォントを、InDesign の環境設定の CompositeFont フォルダーへ置きます。パッケージで受け取ったドキュメントの合成フォントを、ほかのドキュメントでも使えるようにするためのスクリプトです。

### 主な機能

- 「Document fonts」の中から合成フォントのファイルだけを探して一覧にする（フォントファイルや AdobeFnt*.lst は対象外）
- 置き方を選べる
  - ［コピー］：「Document fonts」のファイルはそのまま残す
  - ［移動］：「Document fonts」からファイルを取り除く
  - ［シンボリックリンクを作成］：「Document fonts」のファイルを指すリンクを置く
- 一覧には、環境設定にすでに同じ名前のファイルがあるか（［新規］［同名あり（内容が異なる）］［同名あり（同じ内容）］）を表示。［同名あり（同じ内容）］は最初からチェックを外す
- 同じ名前のファイルを置き換えるときは、元のファイルを控えのフォルダーへ移してから置き換える
- 前回選んだ方法を InDesign の終了まで覚える

### 使い方

1. 「Document fonts」と同じ階層に保存されたドキュメントを開く
2. スクリプトを実行する
3. 置く合成フォントにチェックを入れ、方法を選んで［OK］
4. InDesign を再起動する

### 制限事項・メモ

- 合成フォントは InDesign の起動時に読み込まれるため、反映には再起動が必要です。
- 置き先は、スクリプトパネルのフォルダーから求めた `~/Library/Preferences/Adobe InDesign/Version <N>-J/<言語>/CompositeFont` です。
- 置き換えた元のファイルの控えは `~/Library/Application Support/indesign-scripts/IdInstallCompositeFonts/<日時>` にあります。
- シンボリックリンクは、元のファイルを動かしたり消したりすると使えなくなります。Dropbox などの同期フォルダーでは、ファイルがオンラインのみになっていないか確認してください。
- 合成フォントで使っている欧文・和文のフォントは別に有効にしてください。
- macOS 専用です（コピー・移動・リンクにシェルのコマンドを使います）。
- 方法の初期値はスクリプト冒頭の「初期設定」ブロック（`DEFAULT_METHOD`）で変更できます。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/font/IdInstallCompositeFonts.jsx` |
| バージョン | v1.0.0 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-12-13 |
| 最終更新 | 2026-12-13 |

### 更新履歴
- v1.0.1（2026-12-30）InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.0（2026-12-13）初回リリース
