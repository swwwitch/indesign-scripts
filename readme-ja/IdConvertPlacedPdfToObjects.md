# 配置した PDF をオブジェクトに変換

[![Direct](https://img.shields.io/badge/Direct%20Link-IdConvertPlacedPdfToObjects.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/misc/IdConvertPlacedPdfToObjects.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdConvertPlacedPdfToObjects.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README.md)

---

リンク配置した PDF の1ページを Illustrator で読み込み、InDesign のパス・画像・編集できるテキストに置き換えます。位置と見た目は、配置したときと同じにします。Word や PowerPoint の書類も、PDF に書き出してから配置すれば変換できます。

### 主な機能

- **パス**：塗り・線・カラー（CMYK／RGB／グレー／スポット）・複合パス・描画モードを再現
  - 線形・円形グラデーションは、グラデーションスウォッチで再現
  - パターン・フリーグラデーションなど再現できない塗りは、画像にして配置
- **画像**：PDF の中の画像を PNG に書き出してリンクで配置。クリッピングマスクの形も再現
- **テキスト**：編集できるテキストフレームにする
  - フォント・サイズ・トラッキング・行送り・文字色・水平／垂直比率・段落の揃え・インデント・段落前後のアキ・回転を再現
  - 段落スタイル・文字スタイルを作って適用
- **分かれたテキストの結合**：PDF では行・語・1文字ごとに分かれていることが多いテキストを、行や段落にまとめる
- **PowerPoint などから書き出した PDF への対応**
  - 文字化けの読み直し（macOS）：Illustrator で「!"#$」のように化けるテキストを、PDF の文字情報から読み直す
  - 塗りのない重ね描き（太字に見せるためのもの）を除く
  - 康煕部首（⼿・⽤ など）を通常の漢字（手・用）に置き換える
- **位置合わせ**：配置のトリミングが「バウンディングボックス」などで、配置ボックスとページの大きさが異なるときも位置を合わせる。配置画像の拡大・縮小率も再現
- 実行後に、作ったものの数・見つからないフォント・確かめてほしい点を表示

### 使い方

1. InDesign で、PDF をリンク配置したフレームを1つ選択する
2. スクリプトを実行し、オプションを選んで［変換］をクリック
3. Illustrator が起動して PDF を読み込み、InDesign で再構築する（数分かかることがあります）
4. 結果のダイアログボックスで、見つからないフォントや確かめてほしい点を確認する

### オプション

- **ラスタライズ**
  - 線形・円形グラデーションもラスタライズ（初期値オフ）：オンにすると、グラデーションも画像にする
  - 解像度（初期値 300 ppi）：画像にするものと、PDF の中の画像を書き出す解像度
- **テキスト**
  - 分かれたテキストを結合（初期値オン）
  - 横の間隔（初期値 2 × 文字サイズ）：同じ行で、この間隔以下のテキストを1行につなぐ
  - 縦の間隔（初期値 1.5 × 行送り）：縦に並んだ行で、この間隔以下のものを1つの段落にまとめる
  - 間隔の扱い：スペースを入れる（初期値）／詰める
- **変換後**
  - グループ化（初期値オン）
  - 元のフレーム：残す／非表示のレイヤーに移す（初期値）／削除

### 制限事項・メモ

- Illustrator が必要です。InDesign と同じ世代の Illustrator を優先して使います。
- 対象は、リンク配置した PDF だけです。埋め込みの PDF、.ai・EPS には対応していません。パスワードで保護された PDF も対象外です。
- 文字化けの読み直しは macOS だけです。Windows では、文字が化けていそうなときに結果で知らせます。
- 次のものは再現しません。
  - 不透明度・効果（ドロップシャドウなど）・不透明マスク
  - 配置フレームの回転・シアー
  - 破線の開始位置
- 回転したテキストは結合しません。
- Illustrator が縦組みを1文字ずつの横組みとして読む PDF では、縦組みのストーリーにならず、1文字ごとに改行した段落になります。見た目は元と同じです。
- 楕円の円形グラデーションは、円形で近似します。
- 埋め込み画像と画像にしたものは RGB の PNG になります。保存先は `Folder.userData`（Mac は ~/Library/Application Support）の `IdConvertPlacedPdfToObjects` フォルダーで、実行ごとにフォルダーを分けます。
- スポットカラーは、同じ名前のスウォッチがドキュメントにあるときだけ使います。ないときはプロセスカラーにします。
- フォントの名前の対応は、同じフォルダーの `font-map.txt` に控え、次回から使います。

### スクリプト情報

| 項目 | 内容 |
| --- | --- |
| ファイル | `jsx/misc/IdConvertPlacedPdfToObjects.jsx` |
| バージョン | v1.0.0 |
| 作者 | Masahiro Takano (@swwwitch) |
| 初回リリース | 2026-12-12 |
| 最終更新 | 2026-12-12 |

### 更新履歴

- v1.0.0（2026-12-12）：初版

### ライセンス

MIT License — <http://opensource.org/licenses/mit-license.php>
