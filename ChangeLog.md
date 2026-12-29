# Change Log

## 20261230

### 機能追加

- InDesign 以外のアプリで開いたときに「InDesign向けのスクリプトです」と知らせて終了するようにした（共通部品 TargetAppCheck v1.0.0 を追加、全75本、各パッチ+1）

### 修正

- [Markdown の目印を削除してスタイルを適用](readme-ja/IdRemoveMarkerApplyStyle.md) v1.1.10：画像や図形を選んだまま対象を「ストーリー」にして実行すると、案内を出さずにエラーで止まることがある問題を修正
- [目印の文字列を削除して段落スタイルを適用（シンプル版）](readme-ja/IdRemoveMarkerApplyStyleSimple.md) v1.2.7：画像や図形を選んだまま対象を「ストーリー」にして実行すると、案内を出さずにエラーで止まることがある問題を修正
- [フォントの種別・ウエイトをまとめて切り替え](readme-ja/IdFontConverter.md) v1.1.12：段落スタイルも変えたとき、文字が存在しないウエイトのフォントになることがある問題と、文字スタイル・合成フォントのフォントが変わらない問題を修正
- [フォントの種別・ウエイトをまとめて切り替え](readme-ja/IdFontConverter.md) v1.1.11：環境にないフォントの名前を読めないとき、エラーで止まることがある問題を修正
- [選択テキストのサイズでグラフィックフレームを作成](readme-ja/IdCreateFrameFromSelectedText.md) v2.8.4：選択した文字があふれているとき、エラーで止まることがある問題を修正
- [ファイル名をセグメント単位で編集してリネーム・保存](readme-ja/IdFileNameManager.md) v1.3.13：ファイル名に不向きな文字を「-」に置き換える設定なのに「_」になる問題を修正

## 20261214

### 機能追加

- [白ページを削除](readme-ja/IdDeleteBlankPagesPalette.md)（v1.3.0）：［空のテキストフレームを対象にする］を追加。文字が入っていない（改行だけを含む）、ほかのフレームとつながっていないテキストフレーム（塗り・線なし）だけのページも一覧に入れる（初期値はオン）

## 20261213

### 機能追加

- [白ページを削除](readme-ja/IdDeleteBlankPagesPalette.md)（v1.2.1）：［空のスレッドテキストを対象にする］で、改行（段落の改行・強制改行）だけのフレームも対象にした。改行は消えず、ほかのフレームへ送られる
- [白ページを削除](readme-ja/IdDeleteBlankPagesPalette.md)（v1.2.0）：［空のスレッドテキストを対象にする］を追加。文字が入っていない、ほかのフレームとつながったテキストフレーム（塗り・線なし）だけのページも一覧に入れる（初期値はオン、InDesign を終了するまで前回の選択を覚える）
- [白ページを削除](readme-ja/IdDeleteBlankPagesPalette.md)（v1.1.0）：対象のページがあればパレットに一覧し、選んだページに移動する。［削除］で選んでいるページに移動してから削除し、次のページに移動する。［すべて削除］［更新］も。オーバーライドした親ページのオブジェクトも数えないようにした。ファイル名を IdDeleteBlankPagesPalette.jsx に変更（Script-ID・Script-Name は据え置き）

### 新しいスクリプトを追加

- [白ページを削除](readme-ja/IdDeleteBlankPagesPalette.md)：親ページのオブジェクトのほかにオブジェクトがないページを、ページ番号を確認してから削除する。オーバーライドした親ページのオブジェクト・非表示やロックしたレイヤーのオブジェクトがあるページ、ペーストボードにオブジェクトがある見開きは残す。1回の取り消しで戻る
- [Document fonts の合成フォントを環境設定へ](readme-ja/IdInstallCompositeFonts.md)：開いているドキュメントと同じ階層の「Document fonts」にある合成フォントを、環境設定の CompositeFont フォルダーへ［コピー］［移動］［シンボリックリンクを作成］から選んで置く。同じ名前のファイルは Application Support の控えのフォルダーへ移してから置き換える。反映には InDesign の再起動が必要

## 20261208

### 機能追加

- [文字の種類ごとに全角・半角を変換](readme-ja/IdCharacterWidthConverter.md)（v1.7.0）：［対象］に［ドキュメント（横組み）］［ドキュメント（縦組み）］を追加。テキストフレームごとに組み方向を見て、合うフレームの文字だけを変換する

## 20261202

### 調整

- 先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品 ScriptMeta v1.1.0、71本、各パッチ+1）。部品の SCRIPT_META_COPY に SCRIPTMETA の写しを持ち、SCRIPTMETA に無い項目は写しから読む。写しは helpers/sync-scriptmeta.py が書く

## 20261121

### 新しいスクリプトを追加

- [ドキュメント全体を CMYK のモノクロにする（テキストは K100）](readme-ja/IdConvertDocumentToGrayscale.md)：ドキュメントのカラー（RGB・Lab・特色・名前の無いカラーも）を、Lab の明度が同じになる K だけの CMYK プロセスカラーに変換し、段落スタイル・文字スタイル・テキストの塗りと線を K100 にする（白は残す）。透明ブレンド領域を CMYK にし、同じ濃さのスウォッチを「C=0 M=0 Y=0 K=n」にまとめて未使用のスウォッチを削除。ロックしたレイヤー・オブジェクトも対象。1回の取り消しで戻る。Illustrator 版 ConvertDocumentToGrayscale と同じ目的
- [流し込んだタグ付きテキストの記述を書式に変換](readme-ja/IdRecomposeTaggedText.md)：テキストフレームに文字のまま入っているタグ付きテキストの記述を、一時ファイルに書き出して同じ位置に読み込み直し、書式に変換する。選択したフレーム（グループの中も含む）・文字の範囲・セルが対象で、何も選択していないときはタグの記述を含むストーリーすべて。タグの無い段落は元の段落スタイルのまま。表・アンカー付きオブジェクト・脚注などを含むテキストは変換せず件数を表示する。1回の取り消しで戻る。発想は id_recomposeTaggedText_a.jsx（z-、2012）
- [選択したテキストをタグ付きテキストとして編集](readme-ja/IdEditAsTaggedText.md)：選択したテキスト（カーソル・テキストフレームならストーリー全体、セルの中ならそのセル）をタグ付きテキストに書き出してダイアログボックスに表示し、編集した結果を同じ位置に読み込み直す。日本語は文字のまま表示し、1行が1段落、強制改行は `<0x000A>`。段落の先頭の ParaStyle を消しても元の段落スタイルのまま。表・アンカー付きオブジェクト・脚注などを含むテキストは対象外。1回の取り消しで戻る

### 機能追加

- [ドキュメント全体を CMYK のモノクロにする（テキストは K100）](readme-ja/IdConvertDocumentToGrayscale.md) v1.2.0：リンクした TIFF・JPEG も Photoshop で［グレースケール］にして差し替える（TIFF は LZW、JPEG は画質 12 で保存。.tiff・.jpeg は .tif・.jpg で保存）
- [ドキュメント全体を CMYK のモノクロにする（テキストは K100）](readme-ja/IdConvertDocumentToGrayscale.md) v1.1.0：リンクした AI・EPS・PSD を一緒に変換できるようにした（確認で［はい］のとき）。AI・EPS は BridgeTalk で Illustrator に送り Illustrator 版 ConvertDocumentToGrayscale と同じ処理（使っていないシンボルは削除）、PSD は Photoshop で［グレースケール］にしてテキストレイヤーを黒にし、同じフォルダーに「名前_gray」で保存してリンクを差し替える。実行中は進行状況バーを表示。リンクの差し替えとドキュメントの変換は1回の取り消しで戻る。同日に追加した IdGrayscaleLinkedFiles はこのスクリプトに統合して削除

### 調整

- 基本情報の元を先頭の SCRIPTMETA に一本化（70本）。SCRIPTMETA 2.1 の多言語形式（Name[en]・Description の [ja]／[en]・Tags・独自項目 X-com.swwwitch-*）に書き換え、`var SCRIPT_* = "…"` の基本情報ブロックとヘッダーの ### 概要／### Overview を削除。スクリプトは実行時に共通部品 ScriptMeta（スクリプト情報）で SCRIPTMETA を読み、これまでと同じ SCRIPT_NAME・SCRIPT_VERSION などを用意する（設定の保存名・ダイアログの位置は変わらない）。helpers/sync-scriptmeta.py は SCRIPTMETA を元に Name・Tags・Source-URL・部品をそろえるツールに変更
- ［このスクリプトについて］の［Finder に表示］で、Path Finder が起動していれば Path Finder で選択表示（/Applications/OpenInFileViewer.app。無ければこれまでどおり RevealInFinder.app）（共通部品 VersionFooter v1.3.0、各スクリプトのバージョンは据え置き）
- IdScriptLauncher：右の列の説明を SCRIPTMETA の Name から読む

## 20261120

### 機能追加

- [スクリプトをキーワードで絞り込んで実行](readme-ja/IdScriptLauncher.md) v1.4.0：ファイル名のリストを2列にし、右の列に各スクリプトの説明（`SCRIPT_DESCRIPTION_JA`）を表示。説明もキーワード検索の対象にした。見出しの区切り線をドラッグして列幅を変えられる。キーワードボタンを2行にし、1行目にファイル名の英語、2行目に説明からよく出てくる日本語（最大8個）を並べるようにした（Illustrator 版 AiScriptLauncher v1.7.0 と同じ）

### 調整

- 左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を開くようにした（共通部品 VersionFooter v1.2.0、53本、各パッチ+1）。スクリプト名（コピーボタン付き）・機能（README の見出し、日本語の画面だけ）・バージョンの［基本情報］、README・ソースコード・記事（note）を開く［リンク］（URL の無いボタンはディム表示）、［Finder に表示］（RevealInFinder.app があれば選択表示、無ければフォルダーを開く）。スクリプト名のコピーは AppleScript（Windows は VBScript）の doScript
- 「このスクリプトについて」のコピーボタンが［基本情報］パネルの右端に来ていなかったのを修正（表示時に行の幅とボタンの位置を入れる。共通部品 VersionFooter v1.2.1。見た目の調整なので各スクリプトのバージョンは据え置き）

## 20261115

### 機能追加

- [選択テキストのサイズでグラフィックフレームを作成](readme-ja/IdCreateFrameFromSelectedText.md) v2.8.0：ダイアログボックスに作成するフレームの縮小図を追加。ページ・マージン・段・親フレーム・選択したテキストと重ね、配置方法・幅・高さを変えるとその場で描き直す。挿入ポイント・未選択のとき、見開きの左ページでフレームがマージンガイドからずれる不具合を修正
- [現在の親ページを引き継いでページを挿入](readme-ja/IdAddPagesUsingCurrentMaster.md) v1.4.0：ダイアログボックスに挿入後の見開きの縮小図を追加。ページ数を変えるとその場で描き直し、挿入するページは青、現在のページは太枠、親ページの接頭辞も表示

## 20261108

### 調整

- [タイプスケールから段落スタイルを一括適用（本文・見出し・リスト・表）](readme-ja/IdTypeScaleStyleApplier.md) v1.7.5：段落スタイルに当てるフォントのウエイト順の判定を強化（Illustrator の TypefaceSampler v1.4.13 と同じ）。BoldItalic・LtIt のような続き書き、Hv・Dm・SemiLight・UltraBold などの略語・語句、中国語・韓国語のスタイル名、全角の「Ｗ３」を読めるようにし、Ultra Condensed などの幅の語をウエイトと取り違えないようにした。YoOne・FOT-芯・鉛筆・MLチョコレート・Othoro Pro はファミリー独自の順に並べる

## 20261106

### 新しいスクリプトを追加

- [表だけの段落に段落スタイルを適用](readme-ja/IdApplyStyleToTableParagraphs.md)：表だけが入っている段落（セルの中の表も対象）に段落スタイルを適用する。ダイアログボックスで対象（選択範囲・ストーリー・ドキュメント）と適用する段落スタイル（初期値は「p.table」）を選ぶ。手動の書式は消去し、1回の取り消しで戻る
- [カーソル位置やフレームにQRコードを挿入](readme-ja/IdInsertQRCode.md)：カーソル位置（インラインのアンカー付きオブジェクト）・選択したフレーム・ページの中央のいずれかに、大きさ（初期値 20 mm）とカラーを指定して QR コードを挿入する。種類は Web ハイパーリンクとプレーンテキスト。選択したテキストは内容の初期値になる
- [カーソル位置にアンカー付き長方形とテキストアンカーを作成](readme-ja/IdInsertAnchoredRectangle.md) v2.7.6：カーソル位置に 12×12 pt のアンカー付き（位置はカスタム）・プリントしない長方形を、下端を行のベースラインに揃えて入れ、その直前にテキストアンカー（長方形のスクリプトラベルと同じ名前）を作成する。ダイアログボックスで名前（初期値はページ番号と通し番号）、塗り・線（色見本付きのポップアップメニュー、初期値は M100Y100・線なし）、位置（ページの左／右、初期値は左。ページの端とマージンの中間に置く）を指定する。ハイパーリンク・相互参照の行き先に使う。同日追加の IdInsertPageCrossReference（段落のページ番号を「p.番号」の相互参照で挿入、v1.0.0）から改名・差し替え
- [テキストアンカーを一覧して表示](readme-ja/IdTextAnchorListPalette.md)：アクティブなドキュメントのテキストアンカー（ハイパーリンク先）を「ページ｜アンカー名｜テキスト」でページ順に常駐パレットへ一覧する。ダブルクリックでそのアンカーのページを表示し、アンカーのある段落のテキストを選択する（パレットは開いたまま、［更新］で読み直し）

### 機能追加

- [ドキュメント内のQRコードのURLを一覧](readme-ja/IdQRCodeURLList.md) v1.1.0：［編集...］を追加し、QR コードの種類（Web ハイパーリンク／プレーンテキスト）と URL を変更できるようにした（同じフレームに作り直す。複数選択でまとめて変更可、大きさ・位置・回転・カラーは維持、1回の取り消しで戻る）
- [テキストアンカーを一覧して表示](readme-ja/IdTextAnchorListPalette.md) v1.1.0：［削除］を追加し、リストで選んだテキストアンカーを削除できるようにした（複数選択可、段落のテキストは残る、1回の取り消しで戻る）。確認のメッセージで、参照しているハイパーリンク・相互参照の件数を知らせる
- [パネルを検索して表示](readme-ja/IdPanelLauncher.md) v1.1.1：パネルに ♥（よく使う）・♢（あまり使わない）の印を付け、絞り込みのチェックボックス（♥ よく使う／♢ を除く、同時にオン可）で一覧を絞れるようにした。印はリストで選んで左下の ♥・♢ で付け外しし、印と絞り込みは次回も引き継ぐ。セットのボタン（表／テキスト／ブック）で、決まった組み合わせのパネルをまとめて表示できるようにした

### 調整

- 起動時に「dialog is undefined」「dlg is undefined」のエラーで止まる不具合を修正（VersionFooter の追加時に、ダイアログボックスを別の関数で作っているスクリプトで変数名を誤っていた）：[表の行に交互の塗り（縞模様）を適用](readme-ja/IdZebraRowFill.md) v1.4.5、[IdFileNameManager](readme-ja/IdFileNameManager.md) v1.3.9、[IdLayoutGridBuilder](readme-ja/IdLayoutGridBuilder.md) v1.2.4、[IdTypesettingStyleManager](readme-ja/IdTypesettingStyleManager.md) v1.3.6、[IdSmartBorderBuilder](readme-ja/IdSmartBorderBuilder.md) v1.7.5、[IdVerticalTextFormatter](readme-ja/IdVerticalTextFormatter.md) v1.0.2
- 共通部品 VersionFooter v1.2.1：左下のバージョン表示で、小文字の高さ（xハイト）を4ドットから5ドットにした（部品を貼った49本の字形を差し替え。各スクリプトのバージョンは据え置き）
- 共通部品 VersionFooter v1.2.5：左下の表示で、大文字の I に上下の横棒、数字の 1 に下の横棒を付け、小文字の r の右上を1ドット短くし、小文字の v の形を変更した（部品を貼った51本の字形を差し替え。IdInsertAnchoredRectangle 以外のバージョンは据え置き）

## 20261105

### 新しいスクリプトを追加

- [パネルを検索して表示](readme-ja/IdPanelLauncher.md)：［ウィンドウ］メニューのパネルを、サブメニューの中まで展開して1つのリストに並べ、検索欄で絞り込んで表示する。並び順はデフォルト（メニューの並び）とあいうえお順をラジオボタンで切り替える。検索欄に（×）クリアボタン。漢字の名前は読みでも探せる。表示中のパネルには ✓、複数選んでまとめて表示でき、表示中のパネルは開き直して前面に出す
- [キーワードの件数を数えて表記の揺れを統一](readme-ja/IdCountKeywordPalette.md)：最大5つのキーワード（「取引」「取り引き」「取引き」など）の件数を常駐パレットで数え、右のカラムに見つかった文字ごとのページと前後の文字列を一覧表示する。一覧の行は［除外する］で件数と統一の対象から外せる。統一先を選んで［統一する］でまとめて置き換え、一覧で選んだ1か所を［適用］で置き換えることもできる。長いキーワードに含まれる分・前後が改行のもの・目次内を除くオプション付き
- [ドキュメント内のQRコードのURLを一覧](readme-ja/IdQRCodeURLList.md)：アクティブなドキュメントの QR コード（Web ハイパーリンク、URL のプレーンテキスト）の URL をページ順に一覧する。「ページ<タブ>URL」でコピー、選んだ QR コードのフレームを選択できる

### 調整

- バージョンをダイアログボックス・パレットのタイトルバーから外し、左下に小さく薄く表示するようにした。共通部品 VersionFooter を追加（47本、各パッチ+1）。InDesign の ScriptUI は文字サイズの指定を無視するため、ドットフォント Sigi 7px Regular（Rasmus Andersson、CC0）の字形で、左にスクリプト名とバージョン、右に「DTP Transit」を onDraw で描く（小文字は描き足し）

## 20261103

### 新しいスクリプトを追加

- [移動方向でいちばん近いガイド・マージン・ページ・裁ち落としに揃えるパレット](readme-ja/IdAlignToNearestEdgePalette.md)：選択したオブジェクトを、パレットの←→↑↓で選んだ方向へ動かし、その方向でいちばん近いガイド・マージンガイド・ページのエッジ・裁ち落としに辺を揃える。続けて押すと次の線へ進む

### 調整

- [移動方向でいちばん近いガイド・マージン・ページ・裁ち落としに揃えるパレット](readme-ja/IdAlignToNearestEdgePalette.md)（v1.1.0）：ボタンを Illustrator 版 AiAlignToArtboardPalette と同じ絵の3×3＋2つに変更。斜め（2辺）・中央（十字）・水平方向中央・垂直方向中央を追加。［選択をまとめて移動］は選択全体の境界を基準にするように変更
- [移動方向でいちばん近いガイド・マージン・ページ・裁ち落としに揃えるパレット](readme-ja/IdAlignToNearestEdgePalette.md)（v1.2.0）：中央（十字）・水平方向中央・垂直方向中央のボタンを、いちばん近い線ではなく、常にページの中央に揃えるように変更。［中央揃えの基準］（ページ／マージン）を追加し、マージンの内側の中央にも揃えられるようにした。辺を揃えるボタンを Option（Alt）＋クリックすると、いったん中央に移してから揃える。変数 SW_ACTION・SW_FROM_CENTER・SW_MOVE_AS_UNIT・SW_CENTER_BASIS を差し替えると、パレットを出さずに1つのボタンだけ実行する（LayoutKeys などでボタンごとにショートカットを割り当てられる）
- [文字の種類ごとに全角・半角を変換](readme-ja/IdCharacterWidthConverter.md)（v1.6.0）：組み込みのプリセットに「すべてそのまま」を追加（すべての行を「そのまま」、オプションをすべてオフ）

## 20261101

### 新しいスクリプトを追加

- [縦組みの欧文回転・縦中横・数字の書き換えをまとめて適用](readme-ja/IdVerticalTextFormatter.md)：Illustrator 版 VerticalTextFormatter の InDesign 版。選択したテキストを縦組みにし、欧文回転・縦中横・数字の書き換え・禁則・文字組みをまとめて適用する

### 調整

- [文字の種類ごとに全角・半角を変換](readme-ja/IdCharacterWidthConverter.md)（v1.5.0）：［縦組み用］に［2桁の数字は等幅2桁字形にする］［3桁の数字は等幅3桁字形にする］（半角の2桁・3桁の数字に等幅半角・等幅三分の字形を適用）と［数字の直後の単位を組文字にする］（5kg → 5㌕、10m2 → 10㎡）を追加。［句読点］に［ダッシュ］を追加（—（全角ダッシュ）・―（水平バー）・─（罫線）を選んだ字形にそろえる）
- [文字の種類ごとに全角・半角を変換](readme-ja/IdCharacterWidthConverter.md)（v1.4.0）：設定を［横組み］［縦組み］のタブに分け、開いているタブの設定で変換するようにした。［縦組み用］は［縦組み］タブ、［欧文の,.:のあとにスペースを入れる］は［横組み］タブだけに置いた。［縦組み用］に［3桁以上の数字は全角にする］［3文字以内の大文字で構成する英単語は全角にする］を追加。「縦組み用」のプリセットを選ぶと［縦組み］タブ、「欧文組版用」を選ぶと［横組み］タブに切り替える

## 20261031

### 調整

- [文字の種類ごとに全角・半角を変換](readme-ja/IdCharacterWidthConverter.md)（v1.3.0）：［文字種］に［和欧間のスペースを削除］・［欧文の,.:のあとにスペースを入れる］を追加。［句読点］に［...に変換］（・・・／...／。。。を三点リーダーにする）を追加。「縦組み用」のプリセットで和欧間のスペースの削除と三点リーダーへの変換、「欧文組版用」で ... → … と欧文の,.:のあとのスペースをオン

## 20261030

### 新しいスクリプトを追加

- [部ごとに見出しの派生スタイルを当てて、目次の書式を分ける](readme-ja/IdSplitHeadingStylesByPart.md)
- [目次の項目を部ごとの派生スタイルに当て直す](readme-ja/IdApplyTocStylesByPart.md)
- [文字の種類ごとに全角・半角を変換](readme-ja/IdCharacterWidthConverter.md)

## 20261029

### 新しいスクリプトを追加

- [ページ外（ペーストボード上）のオブジェクトを削除](readme-ja/IdCleanupPasteboard.md)

## 20261024

### 調整

- [フォントの種別・ウエイトをまとめて切り替え](readme-ja/IdFontConverter.md)（v1.1.6）：表のセルと脚注のテキストも変換。選択範囲では選択した文字だけを変更。アクティブスプレッドでは連結先の別スプレッドを変えない。ドキュメントでは対象外のフレームの文字を変えない

## 20261021

### 新しいスクリプトを追加

- [派生スタイルのオーバーライドをカラー以外削除](readme-ja/IdResetStyleToBaseKeepColor.md)

### 調整

- [段落境界線をパレットでプレビューしながら設定](readme-ja/IdParagraphRulesPalette.md)（v1.4.1）：［インデント］パネルの名前を［テキストのインデント］に変更

## 20261020

### 調整

- [段落境界線をパレットでプレビューしながら設定](readme-ja/IdParagraphRulesPalette.md)（v1.4.0）：パレット上部にプリセットを追加（保存・上書き保存・名前を付けて保存・削除に対応）。段落の左／右インデントを設定する［インデント］パネルを追加（リンクアイコンで左右を連動）

## 20261019

### 新しいスクリプトを追加

- [段落境界線をパレットでプレビューしながら設定](readme-ja/IdParagraphRulesPalette.md)

### 調整

- ダイアログボックスのボタン行の下に余白（14px）を追加し、ボタンの下をウィンドウの余白と合わせて約30pxにした。［キャンセル］［OK］だけの行を中央に置く幅の上限を 200px から 240px に変更。共通部品 ButtonRow を Illustrator 版（ai-scripts）とそろえた（38本）

## 20261006

### 調整

- 数値欄（共通部品 StepperButtons）で四則演算（+ - * / と括弧）と単位換算に対応。mm の欄に「1in」と入れると「25.4 mm」になる。換算は ExtendScript 標準の UnitValue を使い、Q・H・「1p6」（パイカ＋ポイント）にも対応（14本）
- 削除・上書き・未保存の破棄の確認ダイアログボックスで［いいえ］を既定のボタンにし、Enter キーでは中止されるようにした（2本）
- [同一スタイル間の段落間隔をスタイル定義に設定](readme-ja/IdSetSameParaStyleSpacing.md)（v1.2.0）：長さの入力欄に単位を入れ（「10 mm」の形）、別の単位で入れた値や計算式も欄の単位へ換算するようにした
- 共通部品 StepperButtons：単位を省いて入れた数値に欄の単位を付け足す。setSteppedFieldUnit() で欄の単位を切り替えられるようにした。「ft/in」「c」「ag」「ap」も換算する

## 20261004

### 調整

- 日本語の項目名のコロンを全角「：」から「 :」（半角スペース＋半角コロン）に変更。共通部品 Localization の labelText／labelValueText を更新（51本）

## 20261001

### 調整

- [表の列幅をまとめて調整](readme-ja/IdTableColumnWidthAdjuster.md)（v1.3.1）：折り返しのある列の［自動調整］で左右の余白が二重に足されていた問題、定規の単位が Q・H などのときに文字数の換算がずれていた問題、ダークUIで見出しが黒く表示されていた問題を修正。ツールチップを追加し、コードを整理
- [スクリプトをキーワードで絞り込んで実行](readme-ja/IdScriptLauncher.md)（v1.3.0）：補助アプリ OpenInFileViewer.app があれば、フォルダーを開く・ファイルを表示する処理を Path Finder の起動中は Path Finder で行うようにした。共通部品 OpenInFileViewer を追加
- [段落スタイル・文字スタイルを一括登録](readme-ja/IdStyleSetup.md)（v1.5.0）：継承関係を再編し、`base-font`（すべて）・`base-heading`（見出し系）・`base-text`（本文系）でフォントを一括変更できるように。正規表現スタイルを用途別に設定。表セルを base-table・td-left・th-left を基準に再編。各正規表現の先頭に `(?#欧文)` などの説明を付けるように変更。`page-number` の行揃えを小口揃えに
- [版面・グリッド・区切り線をプレビュー付きで作成](readme-ja/IdLayoutGridBuilder.md)（v1.2.0）：マージンと［列と行の間隔］の［連動］をチェックボックスからリンクアイコンに変更
- 右側のボタンだけの行は、ダイアログの内側の幅（左右の余白を除く）が 200px 以内なら中央、それより広ければ右揃えに変更（26本）
- [目印の文字列を削除して段落スタイルを適用（シンプル版）](readme-ja/IdRemoveMarkerApplyStyleSimple.md)（v1.2.0）：右側に縦に並べていた［OK］［キャンセル］を、ダイアログ下部の標準のボタン行（キャンセル → OK）に変更
- ダイアログの位置指定（center）や不透明度の書き方をほかのスクリプトとそろえた（4本）

## 20260930

### 調整

- ローカライズ・UIレイアウト・ボタン行・ステップボタン・UI の明暗・プレビュー画面モード・表の選択の処理を、共通部品（jsx/_templates）に統一。スクリプトごとに名前や細部が違っていた同じ役割の関数をそろえた。右側のボタンだけの行は中央に配置（53本）
- [表の行に交互の塗り（縞模様）を適用](readme-ja/IdZebraRowFill.md)（v1.4.0）：セル内にカーソルや文字の選択があるときも、そのセルを対象にするように変更
- [表の行の高さをプレビュー付きで設定](readme-ja/IdTableRowHeightManager.md)（v1.4.1）：複数の項目を選んでいるとき、同じ表でも別の表と判定されることがある問題を修正
- [表の列幅をまとめて調整](readme-ja/IdTableColumnWidthAdjuster.md)（v1.3.0）：［全列に適用］で値を反映するときにエラーになっていた問題を修正。画面モードの切り替えボタンの表記を、他のスクリプトと同じ「押すと切り替わる先」に統一
- [表全体の幅と列幅をまとめて調整](readme-ja/IdTableWidthColumnWidthManager.md)（v1.3.0）：単語や段落などのテキスト選択からも表を特定できるように変更。画面モードの切り替えボタンの表記を、他のスクリプトと同じ「押すと切り替わる先」に統一
- [内容が同じセルを自動で結合](readme-ja/IdCellMergeAuto.md)（v1.1.0）：［選択セルのみ］で複数のセルを選んでいても左上の1セルしか対象にならず、結合されなかった問題を修正
- [表の結合セルを解除](readme-ja/IdCellUnmerge.md)（v1.1.0）：表を含むテキストフレームを選んだときは最初の表を、表全体を選んで［選択セルのみ］のときは全セルを対象にするように変更
- [表の行と列を入れ替え](readme-ja/IdSwapTableRowColumn.md)（v1.1.0）：カーソルがセル内にあるときやセル内の文字を選んでいるときに、表を特定できなかった問題を修正。フッター行のある表で、転置結果がずれることがある問題を修正
- [最終列を伸縮させて表幅をフレーム幅に合わせる](readme-ja/IdSetLastColumnToFrameWidth.md)（v1.0.1）：セル内の文字を選んでいるときに、別の表を取ったり表が見つからなかったりした問題を修正
- [表幅を親テキストフレームの幅にそろえる](readme-ja/IdTableColumnEqualizer.md)（v1.0.1）：セル内の単語や段落を選んでいるときに、表が見つからず警告が出た問題を修正
- [目印の文字列を削除して段落スタイルを適用（シンプル版）](readme-ja/IdRemoveMarkerApplyStyleSimple.md)（v1.1.0）：対象箇所が0件のときは［OK］を押せないように変更（スペースだけの検索文字列で本文のスペースを消してしまうおそれがあった）。検索文字列の末尾のスペース・タブを無視するように変更
- [段落スタイルの正規表現スタイルを適用・管理](readme-ja/IdGrepStyleApplier.md)（v1.0.1）：英字の言語設定ルールの既定の文字スタイル名が「currentLang-US」になっていた問題を修正（IdStyleSetup と同じ「lang-US」に）
- [正規表現スタイルの設定を一覧・書き出し](readme-ja/IdInspectGrepStyle.md)（v1.0.1）：一覧の並べ替えが遅く、並びが狂うことがある問題を修正
- [段落スタイルの文字組版設定をまとめて設定](readme-ja/IdTypesettingStyleManager.md)（v1.3.0）：日本語 UI の項目名が「field.autoKerning」のようなキー文字列で表示されていた問題を修正
- [日本語組版設定をマトリックスで一括適用](readme-ja/IdJapaneseParagraphTypesettingManager.md)（v1.3.0）：文字組みが「なし」の段落スタイルに、そのまま OK すると「行末約物半角」が入ってしまう問題を修正（「なし」と表示して保持）。組み込みの文字組みアキ量プリセットを読み取れていなかった問題を修正
- [使われていないスタイルとスウォッチを削除](readme-ja/IdDeleteUnused.md)（v1.1.0）：設定ファイルの値を読むときに前後の空白・改行を除くように修正（Windows の改行で設定が戻らないことがあった）

## 20260929

### 調整

- README を追加：[目印の文字列を削除して段落スタイルを適用（シンプル版）](readme-ja/IdRemoveMarkerApplyStyleSimple.md)、[Word の段落スタイル名を HTML 要素名に変換](readme-ja/IdConvertWordStyleNamesToHtml.md)
- JSX の概要に README と note 記事の URL を追加（47本）
- README の見出しを `###` にそろえ、英語版の節名（Update History / Script info）を統一（全本）

## 20260927

### 調整

- 数値欄にステップボタン（∧∨）を追加。↑↓キーもステップボタンと同じ処理で増減するように変更（次の整数へ、shift＋で次の10の倍数へ、option＋で0.1ずつ）（13本）
  - [現在の親ページを引き継いでページを挿入](readme-ja/IdAddPagesUsingCurrentMaster.md)（v1.3.0）
  - [選択テキストのサイズでグラフィックフレームを作成](readme-ja/IdCreateFrameFromSelectedText.md)（v2.7.0）
  - [画像の縮尺率を変更してフレームを合わせる](readme-ja/IdSetImageScale.md)（v1.4.0）
  - [版面・グリッド・区切り線をプレビュー付きで作成](readme-ja/IdLayoutGridBuilder.md)（v1.1.0）
  - [スクリプトをキーワードで絞り込んで実行](readme-ja/IdScriptLauncher.md)（v1.2.0）
  - [同一スタイル間の段落間隔をスタイル定義に設定](readme-ja/IdSetSameParaStyleSpacing.md)（v1.1.0）
  - [タイプスケールから段落スタイルを一括適用](readme-ja/IdTypeScaleStyleApplier.md)（v1.7.0）
  - [段落スタイルの文字組版設定をまとめて設定](readme-ja/IdTypesettingStyleManager.md)（v1.2.0）：読み込み時にエラーになり起動しなかった不具合も修正
  - [表の罫線をプレビュー付きで描画・消去](readme-ja/IdSmartBorderBuilder.md)（v1.7.0）
  - [表の列幅をまとめて調整](readme-ja/IdTableColumnWidthAdjuster.md)（v1.2.0）
  - [表の行の高さをプレビュー付きで設定](readme-ja/IdTableRowHeightManager.md)（v1.4.0）
  - [表全体の幅と列幅をまとめて調整](readme-ja/IdTableWidthColumnWidthManager.md)（v1.2.0）
  - [表の行に交互の塗り（縞模様）を適用](readme-ja/IdZebraRowFill.md)（v1.3.0）

## 20260926

### 新しいスクリプトを追加

- [画像の縮尺率を変更してフレームを合わせる](readme-ja/IdSetImageScale.md)

## 20260925

### 新しいスクリプトを追加

- [メニューアクションを調べて実行コードをコピー](readme-ja/IdMenuActionsViewer.md)
- [アンカー付きオブジェクトをまとめて解除](readme-ja/IdReleaseAnchoredObjects.md)

### 調整

- [同じ段落スタイルで繰り返すテキストに連番を付ける](readme-ja/IdAppendParagraphNumbering.md)（v1.2.1）：ダイアログのタイトルを「繰り返し段落に連番を追加」に、ボタン名を［番号を追加］［番号を削除］に、パネル名「対象」を「範囲」に変更。「括弧：」の項目名とツールチップを追加。メッセージの文言を実際の動作に合わせて修正
- [ダイアログでテキストを編集して置換・挿入](readme-ja/IdEditTextsByDialog.md)（v0.1.4）：ダイアログのタイトルを「テキストを編集」に、ボタン名を［改行を削除］［@# を追加］に変更。ツールチップを追加。ドキュメントが開いていないときはメッセージを出して終了。1 文字だけの特殊文字を選択して実行するとエラーになる問題を修正
- [版面・グリッド・区切り線をプレビュー付きで作成](readme-ja/IdLayoutGridBuilder.md)（v1.0.0）：ダイアログを［ページ］［額縁・エリア］［実コンテンツ領域］の3つのタブに変更し、タイトルを「版面とグリッドの作成」に。［ページのマージンにも反映］、額縁の［角丸］、マージンの［連動］を追加。［単位］の先頭にドキュメントの定規の単位を表示。線幅・文字サイズ・行送りの単位換算、サンプル文のフォント、項目の有効／無効の連動などの不具合を修正
- [近接するオブジェクトを行・列単位でグループ化](readme-ja/IdSmartGroup.md)（v1.1.0）：ダイアログ名を「スマートグループ」に変更。［プレビューを表示］を追加し、プレビューを最上位のレイヤーに赤い枠線で描くように変更。「許容値」に定規の単位を表示。グループ化できる並びがないときはアラートを表示。終了時にプレビュー用スウォッチを削除し、アクティブレイヤーを元に戻すように変更
- [表の行の高さをプレビュー付きで設定](readme-ja/IdTableRowHeightManager.md)（v1.3.2）：ダイアログを2列構成に変更。［親フレームの調整］ボタンを［フレームを内容に合わせる］チェックボックスに変更（プレビューにも反映）。↑↓キーで0.1ずつ増減したときに端数の誤差が出ないように修正。ツールチップを見直し
- IdGroupHorizontal.jsx を削除（横並びのグループ化は [近接するオブジェクトを行・列単位でグループ化](readme-ja/IdSmartGroup.md) でまかなえるため）
- IdScriptLauncher.jsx を jsx/runner/ へ移動

## 20260924

### 新しいスクリプトを追加

- [使われていないスタイルとスウォッチを削除](readme-ja/IdDeleteUnused.md)

## 20260920

### 新しいスクリプトを追加

- [テキスト・表・オブジェクトのスタイルオーバーライドを一括消去](readme-ja/IdClearStyleOverrides.md)
- [Word の段落スタイル名を HTML 要素名に変換](readme-ja/IdConvertWordStyleNamesToHtml.md)
- [ドキュメントで使用中のフォントを一括置換](readme-ja/IdReplaceDocumentFonts.md)
- [複数のテキストフレームを連結](readme-ja/IdTextFrameLinker.md)

### 調整

- [段落スタイル・文字スタイルを一括登録](readme-ja/IdStyleSetup.md)（v1.4.0）：実行時にダイアログを表示し、スタイル名の体系を［HTML］と［Word 対応］から選べるように変更。［Word 対応］では `Heading 1`〜`Heading 6`、`Normal` などの名前で登録
- [スクリプトをキーワードで絞り込んで実行](readme-ja/IdScriptLauncher.md)（v1.1.0）：件数に関わらず常に出すキーワードボタンを追加（font）。「検索条件を記憶」を追加（ONのあいだ、InDesign のセッション中は前回のキーワードやリストの選択を引き継ぐ）
- [タイプスケールから段落スタイルを一括適用](readme-ja/IdTypeScaleStyleApplier.md)（v1.6.1）：［サイズのみ］の既定をオフに変更。［フォント、スタイルを含める］をチェックボックスにし、［フォント指定オプション］パネルへ移動。フォントファミリーを指定しないままウエイトだけを変更できるように修正。段落前後のアキが mm のドキュメントで約 2.83 倍になっていた問題、文字サイズの単位が pt 以外のとき基準サイズの初期値がずれていた問題を修正
- IdTableBorderFill.jsx を削除

## 20260917

### 調整

- IdAutoParagraphStyleGeneratorV2.jsx を削除（[書式の組み合わせから段落スタイルを自動生成](readme-ja/IdAutoParagraphStyleGenerator.md) と処理内容が同じため）
- IdNestedStyleSetup.jsx を削除（[段落スタイルの正規表現スタイルを適用・管理](readme-ja/IdGrepStyleApplier.md) と同じ内容のため）

## 20260916

### 調整

- [表の結合セルを解除](readme-ja/IdCellUnmerge.md)（v1.0.2）：UI の文言を実際の動作に合わせて変更（「すべてのセルに複製」「元のセルにのみ残す」「解除後のテキスト」）。ダイアログのタイトルと取り消し名を「セルの結合を解除」に変更。表の一部を選択して実行したときは［対象］が「選択セルのみ」で開くように変更。ツールチップを追加
- [表の行に交互の塗り（縞模様）を適用](readme-ja/IdZebraRowFill.md)（v1.2.1）：ダイアログ名を「行の塗りを交互に設定」に、パネル名を「奇数番目の行」「偶数番目の行」に変更。［奇数行と偶数行を入れ替え］と行・列の［スキップ］をパネルにまとめ直した。ツールチップを追加。ボタン行を左右に分割

## 20260915

### 調整

- [表の罫線をプレビュー付きで描画・消去](readme-ja/IdSmartBorderBuilder.md)（v1.6.8）：項目名を変更（「外枠のみ」「内側のみ」「下端のみ」「右端のみ」「既存の罫線を消してから引く」、パネル「線の設定」など）。ツールチップに説明を追加。濃淡欄を↑↓キーで1ずつ、Shift＋↑↓キーで10ずつ増減するように変更

## 20260912

### 調整

- [ファイル名をセグメント単位で編集してリネーム・保存](readme-ja/IdFileNameManager.md)（v1.3.2）：ダイアログを開けなかった不具合を修正。「構成要素の順序」のラジオボタンが排他になっていなかった不具合、「現在のファイル名に準じる」が常に有効になっていた不具合を修正。大文字小文字だけ・濁点の合成違いだけのリネームで、保存したてのファイルをゴミ箱へ送ってしまう事故を修正。.indd 以外の書類ではリネーム・コピーを選べないように変更。v 番号・連番の認識を区切り単位に変更。保存先をダイアログ表示前に確定するよう変更

## 20260910

### 新しいスクリプトを追加

- [目印の文字列を削除して段落スタイルを適用（シンプル版）](readme-ja/IdRemoveMarkerApplyStyleSimple.md)

### 調整

- [Markdown の目印を削除してスタイルを適用](readme-ja/IdRemoveMarkerApplyStyle.md)（v1.1.1）：目印に続く半角／全角スペース・タブも一緒に削除。同じ文字が続く並びの一部（`##` と `### 見出し`）に一致しないように変更。「対象箇所」の件数表示、「正規表現（GREP）で検索」を追加。検索対象をラジオボタンのパネルに分けた。脚注とマスターページを検索対象から外した。検索に失敗したときは検索条件を残さずに中止

## 20260909

### 新しいスクリプトを追加

- [Markdown の目印を削除してスタイルを適用](readme-ja/IdRemoveMarkerApplyStyle.md)

### 調整

- [画像入りフレームを順送りに入れ替え](readme-ja/IdSwapImageFrames.md)（v1.0.1）：ダイアログの文言を見直し（「順送り」であることが分かる表現に、フィットの選択肢は InDesign 標準の用語に）。エラーメッセージに取り消しで戻せることを明記。ツールチップを追加。配置画像そのものを選択したときのフレーム判定を簡素化

## 20260907

### 調整

- [表の行と列を入れ替え](readme-ja/IdTransposeTableRowsCols.md)（v1.0.1）：セルを部分的に選択したときも表全体を対象にするよう修正。フッター行を持つ表で結果がずれる可能性があったのを修正。ダイアログの文言を実際の動作に合わせて変更。ツールチップを追加。セル結合がない表ではセル結合のパネルを無効表示に

## 20260904

### 調整

- [段落ごとに独立したテキストフレームへ分割](readme-ja/IdSplitParagraph.md)（v1.1.1）：縦組みのテキストフレームに対応。連結されたフレーム、アンカー付きフレームやほかのオブジェクトの内側のフレームは、アラートを出して処理しないように変更。分割できる段落がないときは元のフレームを残してアラートを表示。オーバーセットを解消できずに中断したときは、元のフレームの大きさを戻すように修正

## 20260901

### 調整

- [段落スタイル・文字スタイルを一括登録](readme-ja/IdStyleSetup.md)（v1.3.3）：表組み用の段落スタイル `p.table` を追加。`p` の分離禁止などの設定が効かないことがある問題、`body-text` がないと見出しの継承関係が設定されない問題、日本語版以外の InDesign でカーニング方式の設定に失敗して全体が取り消される問題を修正
- IdTypescale.jsx を削除（[タイプスケールから段落スタイルを一括適用](readme-ja/IdTypeScaleStyleApplier.md) に一本化）

## 20260827

### 新しいスクリプトを追加

- [正規表現スタイルの設定を一覧・書き出し](readme-ja/IdInspectGrepStyle.md)

### 調整

- スクリプトのファイル名を「Id」始まりにそろえ、カテゴリー別のフォルダー（document / font / frame / group / page / runner / style / table / text）に整理
- [内容が同じセルを自動で結合](readme-ja/IdCellMergeAuto.md)（v1.0.1）：［選択セルのみ］が使えなかった問題を修正。各パネルにツールチップを追加。ファイル名を `MergeCell-Auto.jsx` から変更
- [表の結合セルを解除](readme-ja/IdCellUnmerge.md)（v1.0.1）：［選択したセルのみ］で結合が解除されなかったり、別のセルのテキストが混ざって入る問題を修正。「テキストを分配」の対象を、その結合セルの解除で生じたセルだけに限定。［表全体］で結合セルを取りこぼすことがあった問題を修正
- [スクリプトをキーワードで絞り込んで実行](readme-ja/IdScriptLauncher.md)（v1.0.1）：キーワード欄にクリア（×）ボタンを追加

## 20260826

### 新しいスクリプトを追加

- [スクリプトをキーワードで絞り込んで実行](readme-ja/IdScriptLauncher.md)

## 20260814

### 調整

- [現在の親ページを引き継いでページを挿入](readme-ja/IdAddPagesUsingCurrentMaster.md)（v1.2.2）：挿入ページ数の欄で全角数字を使えるように変更。数字以外を含む入力はエラーに。レイアウトウィンドウがアクティブでないときや、親ページを表示しているときはアラートを出して中止。現在のページの親ページが［なし］のとき、挿入したページも［なし］にそろえるように修正

## 20260813

### 調整

- [同じ段落スタイルで繰り返すテキストに連番を付ける](readme-ja/IdAppendParagraphNumbering.md)（v1.2.0）：対象に［選択範囲］を追加。親見出しが見つからない段落が対象から漏れていた問題、空段落や1文字の見出しがあると処理されないことがある問題、日本語 UI で［キャンセル］がダイアログを閉じない問題を修正。［OK］を［追加］に変更し、ボタンを左（削除）／右（キャンセル・追加）に配置。解析処理を高速化

## 20260719

### 新しいスクリプトを追加

- [文字の水平・垂直比率を 100% に戻す](readme-ja/IdResetHorizontalVerticalScale.md)

## 20260709

### 新しいスクリプトを追加

- [行送りを自動行送り（％指定）に切り替える](readme-ja/IdAutoLeadingCalc.md)

## 20260705

### 調整

- [カーソル位置から段落末尾までを削除](readme-ja/IdDeleteFromCursorToEnd.md)（v1.2.1）：段落末尾の記号（。！？,.、，．）の直前にカーソルがあるときは、記号1文字だけを削除するように変更

## 20260630

### 新しいスクリプトを追加

- [同一スタイル間の段落間隔をスタイル定義に設定](readme-ja/IdSetSameParaStyleSpacing.md)
- [段落ごとに独立したテキストフレームへ分割](readme-ja/IdSplitParagraph.md)

### 調整

- [現在の親ページを引き継いでページを挿入](readme-ja/IdAddPagesUsingCurrentMaster.md)（v1.2.1）：数値が不正なときのアラートを表示言語に合わせて1つだけ出すように変更。ESC キーでダイアログを閉じられるように。jsx/page/ へ移動
- [同じ段落スタイルで繰り返すテキストに連番を付ける](readme-ja/IdAppendParagraphNumbering.md)（v1.1.2）：対象のラジオボタンが無視される不具合を修正。［削除］を1回の取り消しで戻せるように。jsx/page/ へ移動
- [段落スタイル・文字スタイルを一括登録](readme-ja/IdStyleSetup.md)（v1.3.1）：処理中にプログレスバーを表示。ul-li の「同じスタイルが連続する段落間のスペース」を0に設定。プログレスバー・アラート・取り消しの名前を英語表示に対応

## 20260627

### 新しいスクリプトを追加

- [カーソル位置から段落末尾までを削除](readme-ja/IdDeleteFromCursorToEnd.md)
- [段落の開始位置を「次の段」に設定](readme-ja/IdKeepOptionNextColumn.md)

## 20260617

### 新しいスクリプトを追加

- [フォントの種別・ウエイトをまとめて切り替え](readme-ja/IdFontConverter.md)

## 20260615

### 調整

- [段落スタイル・文字スタイルを一括登録](readme-ja/IdStyleSetup.md)（v1.3.0）：ul-li に正規表現スタイルが引き継がれていなかった問題を修正。既存の同名スタイルを「置き換える」設定を追加（オンにすると全属性と正規表現スタイルを付け直す）。基準スタイルは常に設定するように変更

## 20260614

### 調整

- [段落スタイル・文字スタイルを一括登録](readme-ja/IdStyleSetup.md)（v1.2.5）：basestyle グループ（body-text / heading / base-regex / base-toc）を追加し、本文系・見出し系の継承を再編。見出しに段落分離禁止と「次のスタイル」を設定。リスト・キャプション・コード・表セルの分離禁止などを設定。全体を1回の取り消しで戻せるように。「すべての行を分離禁止」が効かない問題を修正
- [タイプスケールから段落スタイルを一括適用](readme-ja/IdTypeScaleStyleApplier.md)（v1.6.0）：プレビューに「リスト」「テーブル」の行を追加。基準サイズの初期値を段落スタイル「p」→「Normal」の本文サイズから取るように変更。フォント情報は［フォント、スタイルを含める］で読み込むように変更。キャンセルしたときはプレビューで変わった段落スタイルを元に戻し、OK の適用は1回の取り消しで戻せるように変更

## 20260609

### 調整

- [表の行の高さをプレビュー付きで設定](readme-ja/IdTableRowHeightManager.md)（v1.3.1）：［範囲］（ドキュメント／ストーリー／選択範囲）で対象の表が実際に切り替わるように修正

## 20260602

### 新しいスクリプトを追加

- [アンカー付きグラフィックフレームの幅・サイズ・縮尺を一括調整](readme-ja/IdAdjustGraphicFrames.md)

## 20260601

### 新しいスクリプトを追加

- [アンカー画像の高さを文字サイズに合わせる](readme-ja/IdFitAnchoredImageHeight.md)

## 20260529

### 調整

- [ファイル名をセグメント単位で編集してリネーム・保存](readme-ja/IdFileNameManager.md)（v1.3.1）：「半角カナ → 全角」、丸数字や法人略記の「削除する」、連続する区切り記号の圧縮、ファイル名長の事前チェック、Windows 予約名の回避、「時刻も付与」、新セグメント「ページ番号」を追加。リネーム時の元ファイルはゴミ箱へ移動。「バージョンのみ」では整形をかけず v 番号だけ更新

## 20260528

### 調整

- [ファイル名をセグメント単位で編集してリネーム・保存](readme-ja/IdFileNameManager.md)（v1.2.5）：並び順「現在のファイル名に準じる」、サブテキストの「2 階層上のフォルダー」、「クリーンなファイル名」、「丸数字や法人略記など」の変換を追加。バージョン番号の表記を v1 / v01 / v001 の3段階に拡張し、フォルダー内の最大値 +1 を採用。濁点・半濁点の正規化を追加

## 20260527

### 新しいスクリプトを追加

- [ファイル名をセグメント単位で編集してリネーム・保存](readme-ja/IdFileNameManager.md)

## 20260513

### 調整

- [段落スタイル・文字スタイルを一括登録](readme-ja/IdStyleSetup.md)（v1.1.0）：文字スタイル「code-normal」「highlighter」「sumaru」と段落スタイル「toc-title」を追加。基準スタイルの継承を追加。p に正規表現スタイル（文末の2文字＋句読点→sumaru、アンカー付きオブジェクト→inline-graphic）を追加。パネル上の並び順を定義順にそろえるように変更

## 20260507

### 調整

- [段落スタイルの文字組版設定をまとめて設定](readme-ja/IdTypesettingStyleManager.md)（v1.1.1）：プリセットの初期値を見直し（「欧文組版」「グリッド優先」「グリッド無視」）。パネル名「単位」を「単位（環境設定）」に変更

## 20260506

### 新しいスクリプトを追加

- [段落スタイルの文字組版設定をまとめて設定](readme-ja/IdTypesettingStyleManager.md)

### 調整

- [日本語組版設定をマトリックスで一括適用](readme-ja/IdJapaneseParagraphTypesettingManager.md)（v1.2.0）：コンポーザーを日本語版・英語版のどちらの名前でも読み取り・適用できるように修正。欧文のコンポーザーの表示名を「欧文段落コンポーザー」「欧文単数行コンポーザー」に変更

## 20260505

### 新しいスクリプトを追加

- [タイプスケールから段落スタイルを一括適用](readme-ja/IdTypeScaleStyleApplier.md)
- [日本語組版設定をマトリックスで一括適用](readme-ja/IdJapaneseParagraphTypesettingManager.md)

## 20260503

### 新しいスクリプトを追加

- [段落スタイル・文字スタイルを一括登録](readme-ja/IdStyleSetup.md)
- [段落スタイルの正規表現スタイルを適用・管理](readme-ja/IdGrepStyleApplier.md)

## 20260420

### 新しいスクリプトを追加

- [表の行の高さをプレビュー付きで設定](readme-ja/IdTableRowHeightManager.md)

## 20260419

### 新しいスクリプトを追加

- [表の列幅をまとめて調整](readme-ja/IdTableColumnWidthAdjuster.md)

## 20260418

### 新しいスクリプトを追加

- [表全体の幅と列幅をまとめて調整](readme-ja/IdTableWidthColumnWidthManager.md)

## 20260417

### 新しいスクリプトを追加

- [内容が同じセルを自動で結合](readme-ja/IdCellMergeAuto.md)
- [表の結合セルを解除](readme-ja/IdCellUnmerge.md)
- [最終列を伸縮させて表幅をフレーム幅に合わせる](readme-ja/IdSetLastColumnToFrameWidth.md)
- [表幅を親テキストフレームの幅にそろえる](readme-ja/IdTableColumnEqualizer.md)
- [表の行に交互の塗り（縞模様）を適用](readme-ja/IdZebraRowFill.md)
- [ExtendScript ファイルを選んで実行](readme-ja/IdScriptRunner.md)
- [ExtendScript ファイルを選んで実行（最小構成）](readme-ja/IdScriptRunnerSimple.md)

### 調整

- [表の罫線をプレビュー付きで描画・消去](readme-ja/IdSmartBorderBuilder.md)（v1.6.7）：モード「最下辺のみ」「最右辺のみ」を追加。OK で確定した設定を覚えておき、次に開いたときに復元するように変更。［描画前に消去］の初期値を OFF に変更

## 20260413

### 調整

- [表の罫線をプレビュー付きで描画・消去](readme-ja/IdSmartBorderBuilder.md)（v1.6.5）：罫線専用のダイアログに戻し、［塗り］タブを廃止。カラーに濃淡を追加。モードを Option＋クリックすると［描画前に消去］が切り替わるように。「見出し行」「見出し列」は表全体を選んだときだけ使えるように変更。表の一部を選んだときは選択範囲の矩形からセルを組み直して処理。終了後は実行前の選択状態に戻す

## 20260412

### 新しいスクリプトを追加

- [段落背景色の高さに合わせた境界線スペーサーを設定](readme-ja/IdParagraphShadingMatchRule.md)

## 20260411

### 新しいスクリプトを追加

- [表の罫線をプレビュー付きで描画・消去](readme-ja/IdSmartBorderBuilder.md)
- [近接するオブジェクトを行・列単位でグループ化](readme-ja/IdSmartGroup.md)

## 20260328

### 新しいスクリプトを追加

- [画像入りフレームを順送りに入れ替え](readme-ja/IdSwapImageFrames.md)

## 20260317

### 新しいスクリプトを追加

- [選択テキストのサイズでグラフィックフレームを作成](readme-ja/IdCreateFrameFromSelectedText.md)
- [Markdown 記法を検索・置換してスタイルを適用](readme-ja/IdFindChangeByListMarkdown.md)

## 20260315

### 調整

- [版面・グリッド・区切り線をプレビュー付きで作成](readme-ja/IdLayoutGridBuilder.md)（v0.2.0）：区切り線の線種「点線」を「破線」に名称変更し、破線は「破線 (3 & 2)」、ドット点線は「点線 (1 & 1)」の線種で描くように変更。該当する線種がドキュメントにないときは警告を出して実線で描画

## 20260314

### 調整

- [版面・グリッド・区切り線をプレビュー付きで作成](readme-ja/IdLayoutGridBuilder.md)（v0.1.4）：見開きのページで、自動調整に使うページ境界がドキュメントの定規単位とずれる問題を修正。列幅の文字数の自動計算もドキュメントの単位で求めるよう修正
- [書式の組み合わせから段落スタイルを自動生成](readme-ja/IdAutoParagraphStyleGenerator.md)（v3.4）：スタイル名のサイズ表記を環境設定のテキストサイズ単位（pt／Q）に合わせるように変更。サイズと行送りを pt に換算してから比べ、単位換算の誤差で別のスタイルに分かれにくくした

## 20260313

### 新しいスクリプトを追加

- [版面・グリッド・区切り線をプレビュー付きで作成](readme-ja/IdLayoutGridBuilder.md)

## 20260213

### 新しいスクリプトを追加

- [書式の組み合わせから段落スタイルを自動生成](readme-ja/IdAutoParagraphStyleGenerator.md)

## 20251125

### 新しいスクリプトを追加

- [表の行と列を入れ替え](readme-ja/IdSwapTableRowColumn.md)
- [表の行と列を入れ替え](readme-ja/IdTransposeTableRowsCols.md)

## 20250702

### 新しいスクリプトを追加

- [親ページとドキュメントページを切り替え](readme-ja/IdSwitchToMasterOrDocument.md)

### 調整

- [同じ段落スタイルで繰り返すテキストに連番を付ける](readme-ja/IdAppendParagraphNumbering.md)（v1.1.0）：段落スタイルをリストアップし、チェックボックスを外したら対象リストから除外（ディム表示）。［番号を削除］ボタンを追加（クリックすると末尾の番号を削除）。p.img・p.table スタイルの段落を無視。階層判定ロジックを改良

## 20250630

### 新しいスクリプトを追加

- [同じ段落スタイルで繰り返すテキストに連番を付ける](readme-ja/IdAppendParagraphNumbering.md)

## 20250626

### 新しいスクリプトを追加

- [現在の親ページを引き継いでページを挿入](readme-ja/IdAddPagesUsingCurrentMaster.md)

## 20250528

### 新しいスクリプトを追加

- [ダイアログでテキストを編集して置換・挿入](readme-ja/IdEditTextsByDialog.md)
