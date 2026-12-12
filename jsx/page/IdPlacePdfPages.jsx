#target indesign

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.indesign.IdPlacePdfPages
Meta-Default-language=ja
Name=PDF を1ページずつ配置
Name[en]=Place a PDF one page per page
Author=Masahiro Takano (@swwwitch)
Target-App=InDesign
Version=1.0.0
Release-Date=2026-12-12
Tags=page,ページ
X-com.swwwitch-Script-Name=IdPlacePdfPages
X-com.swwwitch-Updated=2026-12-12
X-com.swwwitch-README-JA=https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdPlacePdfPages.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdPlacePdfPages.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdPlacePdfPages.jsx
Description-BEGIN
[ja]
選択した PDF の各ページを、InDesign のドキュメントの1ページに1つずつ配置します。ページが足りないときは、最後のページと同じ親ページでページを追加します。
[en]
Places each page of the chosen PDF on its own page of the InDesign document. When the document runs out of pages, it adds pages with the same parent page as the last one.
Description-END
SCRIPTMETA-END
*/

/*
### 注意

- PDF のページ数は、InDesign が最後のページを過ぎると別のページを置くことで見分けています（Adobe のサンプル PlaceMultipagePDF と同じ方法）。
- 配置先は作業中のレイヤーです。ロック・非表示のレイヤーには配置しません。

### Notes

- The PDF's page count is found by placing pages until InDesign returns a page other than the one asked for (the same method as Adobe's PlaceMultipagePDF sample).
- Pages are placed on the active layer. A locked or hidden layer is refused.
*/

// =========================================
// 基本情報 / Basic info
// =========================================
// スクリプト情報（再利用パーツ） / Script info (reusable)
/* 基本情報は先頭の SCRIPTMETA が元。実行時に読んで SCRIPT_* に入れる（値は SCRIPTMETA を書き換え、helpers/sync-scriptmeta.py で同期）。
   再配布で SCRIPTMETA が削られても動くように、コードで読む項目の写しを SCRIPT_META_COPY に持つ
   The basic info lives in the SCRIPTMETA block at the top; it is read into SCRIPT_* at run time.
   SCRIPT_META_COPY keeps a copy of the fields the code reads, so the script still works when SCRIPTMETA is removed */

/**
 * このスクリプトの先頭にある SCRIPTMETA の項目（Description の手前まで）を読む
 * @returns {Object} 項目名 → 値（同じ項目は最初の値）。ファイルが読めなければ空のオブジェクト
 */
function readScriptMeta() {
    var metaFields = {};
    var scriptFile = new File($.fileName);
    scriptFile.encoding = "UTF-8";
    if (!scriptFile.exists || !scriptFile.open("r")) return metaFields;
    /* 境界の文字列は分けて書く（コードの中に境界があると SCRIPTMETA を読むアプリが誤読するため）
       Marker strings are split so apps that scan for SCRIPTMETA do not find them in the code */
    var blockBegin = "SCRIPTMETA" + "-BEGIN";
    var blockEnd = "SCRIPTMETA" + "-END";
    var descriptionBegin = "Description" + "-BEGIN";
    var isInBlock = false;
    for (var lineCount = 0; lineCount < 200 && !scriptFile.eof; lineCount++) {
        var metaLine = scriptFile.readln().replace(/\r$/, "");
        if (metaLine === blockBegin) {
            isInBlock = true;
        } else if (isInBlock) {
            if (metaLine === blockEnd || metaLine === descriptionBegin) break;
            var separatorIndex = metaLine.indexOf("=");
            var fieldKey = metaLine.substring(0, separatorIndex);
            if (separatorIndex > 0 && !metaFields.hasOwnProperty(fieldKey)) metaFields[fieldKey] = metaLine.substring(separatorIndex + 1);
        }
    }
    scriptFile.close();
    return metaFields;
}

var SCRIPT_META = readScriptMeta();

/* SCRIPTMETA の写し。helpers/sync-scriptmeta.py が SCRIPTMETA から書く（手で直さない）
   A copy of SCRIPTMETA written by helpers/sync-scriptmeta.py; do not edit by hand */
var SCRIPT_META_COPY = {
    "Version": "1.0.0",
    "Author": "Masahiro Takano (@swwwitch)",
    "Release-Date": "2026-12-12",
    "Name": "PDF を1ページずつ配置",
    "X-com.swwwitch-Script-Name": "IdPlacePdfPages",
    "X-com.swwwitch-Updated": "2026-12-12",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdPlacePdfPages.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdPlacePdfPages.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdPlacePdfPages.jsx"
};

/**
 * SCRIPTMETA の項目の値を返す。SCRIPTMETA に無ければ（削られた・読めないとき）写しの値
 * @param {string} fieldKey - 項目名（"Version"、"X-com.swwwitch-Updated" など）
 * @returns {string} 値。どちらにも無ければ空文字
 */
function getScriptMetaValue(fieldKey) {
    if (SCRIPT_META.hasOwnProperty(fieldKey)) return SCRIPT_META[fieldKey];
    return SCRIPT_META_COPY.hasOwnProperty(fieldKey) ? SCRIPT_META_COPY[fieldKey] : "";
}

/* SCRIPTMETA にも写しにも無いときは、スクリプト名だけファイル名から補う / fall back to the file name */
var SCRIPT_NAME           = getScriptMetaValue("X-com.swwwitch-Script-Name") || decodeURI(new File($.fileName).name).replace(/\.[^.]+$/, ""); /* スクリプト名 / script name */
var SCRIPT_VERSION        = getScriptMetaValue("Version") ? "v" + getScriptMetaValue("Version") : ""; /* バージョン / version */
var SCRIPT_AUTHOR         = getScriptMetaValue("Author");                       /* 作者 / author */
var SCRIPT_RELEASED       = getScriptMetaValue("Release-Date");                 /* 最初のリリース日 / first release date */
var SCRIPT_UPDATED        = getScriptMetaValue("X-com.swwwitch-Updated");       /* 更新日 / last updated */
var SCRIPT_DESCRIPTION_JA = getScriptMetaValue("Name");                         /* README の見出し / README title (Japanese) */
var SCRIPT_README_JA      = getScriptMetaValue("X-com.swwwitch-README-JA");     /* README（日本語） */
var SCRIPT_README_EN      = getScriptMetaValue("X-com.swwwitch-README-EN");     /* README (English) */
var SCRIPT_ARTICLE_URL    = getScriptMetaValue("X-com.swwwitch-Article-URL");   /* 紹介記事 / article URL */
var SCRIPT_SOURCE_URL     = getScriptMetaValue("X-com.swwwitch-Source-URL");    /* 最新版のソース / latest source */
// スクリプト情報（再利用パーツ）ここまで / End of the reusable script info

// Released under the MIT license
// http://opensource.org/licenses/mit-license.php

(function () {

// =========================================
// ユーザー設定 / User settings
// =========================================

/* 配置する PDF のページ数の上限（ページ数の判定が効かないときの止め）/ Upper limit of PDF pages to place (a stop in case the end of the PDF is not detected) */
var PDF_PAGE_LIMIT = 2000;

/* ダイアログに出す PDF の名前の最大文字数（長い名前は中ほどを「...」で省く）/ Longest PDF name shown in the dialog (longer names are shortened in the middle) */
var FILE_NAME_MAX_LENGTH = 36;

/* 進捗ウィンドウの文言の幅（px）/ Width of the progress text (px) */
var PROGRESS_TEXT_WIDTH = 220;

// ==============================
// UIレイアウトの共通設定 / Shared UI layout
// ==============================

// UIレイアウト（再利用パーツ） / UI layout (reusable)

/* ウィンドウ・パネルの余白と間隔 / Window & panel margins and spacing */
var WINDOW_MARGINS = 16;                 /* ウィンドウ外周の余白 / window margin */
var WINDOW_SPACING = 12;                 /* ウィンドウ内の要素間隔 / window spacing */
var PANEL_MARGINS  = [16, 20, 16, 12];   /* パネル余白 [左,上,右,下] / panel margins */
var PANEL_SPACING  = 12;                 /* パネル内の要素間隔 / panel spacing */
var COLUMN_SPACING = 12;                 /* 2カラムの間隔 / gap between columns */
var TAB_MARGINS    = [15, 20, 5, 10];    /* タブ余白 [左,上,右,下] / tab margins */

/**
 * ウィンドウの共通設定
 * @param {Window} targetWindow - 対象のウィンドウ
 * @param {number} [spacing] - 要素間隔（省略時は WINDOW_SPACING）
 * @returns {void}
 */
function setupWindow(targetWindow, spacing) {
    targetWindow.orientation = "column";
    targetWindow.alignChildren = "fill";
    targetWindow.margins = WINDOW_MARGINS;
    targetWindow.spacing = (typeof spacing === "number") ? spacing : WINDOW_SPACING;
}

/**
 * パネルの共通設定（子は幅いっぱい。ボタンは alignment = "left" で広げない）
 * @param {Panel} targetPanel - 対象のパネル
 * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
 * @returns {void}
 */
function setupPanel(targetPanel, spacing) {
    targetPanel.orientation = "column";
    targetPanel.alignChildren = ["fill", "top"];
    targetPanel.alignment = "fill";
    targetPanel.margins = PANEL_MARGINS;
    targetPanel.spacing = (typeof spacing === "number") ? spacing : PANEL_SPACING;
}

/**
 * タブの共通設定
 * @param {Tab} targetTab - 対象のタブ
 * @param {number} [spacing] - 要素間隔（省略時は変えない）
 * @returns {void}
 */
function setupTab(targetTab, spacing) {
    targetTab.orientation = "column";
    targetTab.alignChildren = "fill";
    targetTab.margins = TAB_MARGINS;
    if (typeof spacing === "number") targetTab.spacing = spacing;
}

/**
 * 横並びの行グループの共通設定（ボタン列など）。
 * alignment と alignChildren を対で指定し、中のボタンが横に伸びたり天地がずれたりしないようにする
 * @param {Group} rowGroup - 対象のグループ
 * @param {string|string[]} [rowAlignment] - 横方向の alignment（省略時は "left"）。配列ならそのまま使う
 * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
 * @returns {void}
 */
function setupRow(rowGroup, rowAlignment, spacing) {
    rowGroup.orientation = "row";
    rowGroup.alignment = (rowAlignment instanceof Array) ? rowAlignment : [rowAlignment || "left", "center"];
    rowGroup.alignChildren = ["left", "center"];
    rowGroup.spacing = (typeof spacing === "number") ? spacing : PANEL_SPACING;
}

/**
 * ボタンの高さを指定した px だけ詰める（レイアウトが決まったあとに呼ぶ）
 * @param {Button} targetButton - 対象のボタン
 * @param {number} trimPixels - 詰める量（px）
 * @returns {void}
 */
function trimButtonHeight(targetButton, trimPixels) {
    /* レイアウト前は size が無い / size is not set until the layout runs */
    if (!targetButton.size) return;
    targetButton.size = [targetButton.size.width, targetButton.size.height - trimPixels];
}

// UIレイアウト（再利用パーツ）ここまで / End of the reusable UI layout

// UI の明暗（再利用パーツ） / UI theme (reusable)

/**
 * UI がダークテーマかどうかを判定する（Illustrator は uiBrightness、InDesign は uiBrightnessPreference）
 * @returns {boolean} ダークなら true。取得できない環境では false（明るいUI扱い）
 */
function isDarkUI() {
    try {
        if (app.preferences && app.preferences.getRealPreference) {
            return app.preferences.getRealPreference("uiBrightness") <= 0.5; /* Illustrator */
        }
        return app.generalPreferences.uiBrightnessPreference <= 0.5; /* InDesign */
    } catch (e) {
        return false;
    }
}

// UI の明暗（再利用パーツ）ここまで / End of the reusable UI theme

// =========================================
// ラベル定義 / Labels
// =========================================

// ローカライズ（再利用パーツ） / Localization (reusable)

/**
 * UI の言語を返す（"ja" で始まるロケールは日本語、それ以外は英語）
 * @returns {string} "ja" または "en"
 */
function getCurrentLang() {
    return (String($.locale || "").indexOf("ja") === 0) ? "ja" : "en";
}

var uiLang = getCurrentLang();

/**
 * LABELS から今の UI 言語の文言を取り出す。
 * @param {string|Object} labelRef - "dialog.title" のようなパス、または { ja, en }
 * @param {Object|Array} [placeholderValues] - { name: 値 } なら {name} を、[値, …] なら %1, %2 … を差し込む
 * @returns {string} 文言。パスが見つからなければパスの文字列、{ ja, en } が無ければ空文字
 */
function getLabel(labelRef, placeholderValues) {
    var labelEntry = labelRef;
    if (typeof labelRef === "string") {
        var labelPathKeys = labelRef.split(".");
        labelEntry = LABELS;
        for (var i = 0; i < labelPathKeys.length && labelEntry != null; i++) {
            labelEntry = labelEntry[labelPathKeys[i]];
        }
    }
    var labelString;
    if (typeof labelEntry === "string") labelString = labelEntry;
    else if (labelEntry != null && labelEntry[uiLang] != null) labelString = labelEntry[uiLang];
    else if (labelEntry != null && labelEntry.en != null) labelString = labelEntry.en;
    else return (typeof labelRef === "string") ? labelRef : "";
    return fillLabelPlaceholders(String(labelString), placeholderValues);
}

/**
 * 項目名の文言の末尾にコロンを付ける（日本語は半角スペース＋半角コロン「 :」、英語は「:」。Illustrator の線パネルなどの項目名に合わせる）
 * @param {string|Object} labelRef - getLabel と同じ
 * @param {Object|Array} [placeholderValues] - getLabel と同じ
 * @returns {string} コロン付きの文言
 */
function labelText(labelRef, placeholderValues) {
    return getLabel(labelRef, placeholderValues) + (uiLang === "ja" ? " :" : ":");
}

/**
 * 「項目名 : 値」の1行を返す（日本語は「件数 : 5」、英語は「Count: 5」。どちらもコロンのあとに空白を入れる）
 * @param {string|Object} labelRef - getLabel と同じ
 * @param {string|number} value - コロンのあとに続ける値
 * @returns {string} 項目名と値をつないだ文字列
 */
function labelValueText(labelRef, value) {
    return labelText(labelRef) + " " + value;
}

/**
 * 文言の {name} や %1 に値を差し込む
 * @param {string} labelString - 文言
 * @param {Object|Array} [placeholderValues] - { name: 値 } または [値, …]
 * @returns {string} 差し込んだ文言
 */
function fillLabelPlaceholders(labelString, placeholderValues) {
    if (placeholderValues == null) return labelString;
    if (placeholderValues instanceof Array) {
        /* 大きい番号から置き換え、%1 が %10 の一部を置き換えないようにする / Replace from the highest index so %1 does not eat into %10 */
        for (var i = placeholderValues.length; i >= 1; i--) {
            labelString = labelString.split("%" + i).join(String(placeholderValues[i - 1]));
        }
        return labelString;
    }
    for (var placeholderKey in placeholderValues) {
        if (!placeholderValues.hasOwnProperty(placeholderKey)) continue;
        labelString = labelString.split("{" + placeholderKey + "}").join(String(placeholderValues[placeholderKey]));
    }
    return labelString;
}

// ローカライズ（再利用パーツ）ここまで / End of the reusable localization

// ボタン行（再利用パーツ） / Button row (reusable)

var BUTTON_ROW_TOP_MARGIN = 5; /* ボタン行の上の余白 / top margin of the button row */
var BUTTON_ROW_BOTTOM_MARGIN = 14; /* ボタン行の下の余白。ダイアログの下余白と合わせて約30px（Illustrator 標準のダイアログに合わせる） / bottom margin; with the dialog margin about 30px, like Illustrator's own dialogs */
var BUTTON_ROW_SPACING = 10;   /* ボタンどうしの間隔 / spacing between buttons */
var BUTTON_ROW_CENTER_MAX_WIDTH = 240; /* 右のボタンだけの行を中央に置く、ダイアログの内側の最大幅（px、左右の余白を除く）。広いダイアログは右揃え / max inner dialog width (px, margins excluded) that centers a right-only row; wider dialogs keep it right-aligned */

/**
 * ダイアログ下部のボタン行を作る。
 * 通常は「左のグループ・伸びるスペーサー・右のグループ」、centered なら行そのものを左右中央に置く
 * @param {Window|Group|Panel} parent - 行を足す先（ふつうはダイアログ）
 * @param {Object} [rowOptions] - { centered: true } で左右中央に並べる
 * @returns {{rowGroup: Group, leftGroup: Group|null, rightGroup: Group|null}} 行と左右のグループ（centered のときは左右が null）
 */
function addButtonRow(parent, rowOptions) {
    var isCentered = !!(rowOptions && rowOptions.centered);
    var btnRowGroup = parent.add("group");
    btnRowGroup.orientation = "row";
    btnRowGroup.margins = [0, BUTTON_ROW_TOP_MARGIN, 0, BUTTON_ROW_BOTTOM_MARGIN];
    btnRowGroup.spacing = BUTTON_ROW_SPACING;

    if (isCentered) {
        btnRowGroup.alignment = ["center", "bottom"];
        btnRowGroup.alignChildren = ["center", "center"];
        return { rowGroup: btnRowGroup, leftGroup: null, rightGroup: null };
    }

    btnRowGroup.alignment = ["fill", "bottom"];

    var btnLeftGroup = btnRowGroup.add("group");
    btnLeftGroup.alignChildren = ["left", "center"];
    btnLeftGroup.spacing = BUTTON_ROW_SPACING;

    /* 余りの幅を吸って、右のグループを右端に寄せる / Absorbs the extra width so the right group sits at the right edge */
    var spacer = btnRowGroup.add("group");
    spacer.alignment = ["fill", "fill"];
    spacer.minimumSize.width = 0;

    var btnRightGroup = btnRowGroup.add("group");
    btnRightGroup.alignChildren = ["right", "center"];
    btnRightGroup.spacing = BUTTON_ROW_SPACING;

    return { rowGroup: btnRowGroup, leftGroup: btnLeftGroup, rightGroup: btnRightGroup };
}

/**
 * 左のグループにボタンが無い（右のボタンだけの）行を、ダイアログの幅に合わせて揃える。
 * 内側の幅（左右の余白を除く）が BUTTON_ROW_CENTER_MAX_WIDTH 以下なら左右中央、それより広ければ右揃えのまま。
 * 幅はレイアウトが決まるまで分からないので、ダイアログを表示した時点（show イベント）で判定する。
 * ボタンをすべて足したあと、show() の前に呼ぶ。centered で作った行や、左にボタンがある行はそのまま
 * @param {{rowGroup: Group, leftGroup: Group|null, rightGroup: Group|null}} buttonRow - addButtonRow() の戻り値
 * @returns {void}
 */
function alignRightOnlyButtonRow(buttonRow) {
    if (!buttonRow.leftGroup || buttonRow.leftGroup.children.length > 0) return;
    var dialogWindow = buttonRow.rowGroup.window;
    dialogWindow.addEventListener("show", function () {
        if (!buttonRow.leftGroup) return;
        var btnRowGroup = buttonRow.rowGroup;
        /* 行の幅＝ダイアログの内側の幅（左右の余白を除く）/ The row spans the dialog's inner width (margins excluded) */
        if (!btnRowGroup.size || btnRowGroup.size.width > BUTTON_ROW_CENTER_MAX_WIDTH) return;
        /* 左のグループとスペーサーを外し、右のグループだけを中央に置く / Drop the left group and the spacer so only the right group remains, centered */
        btnRowGroup.remove(buttonRow.leftGroup);
        btnRowGroup.remove(btnRowGroup.children[0]); /* 左のグループを外すと先頭はスペーサー / the spacer is first once the left group is gone */
        btnRowGroup.alignment = ["center", "bottom"];
        btnRowGroup.alignChildren = ["center", "center"];
        buttonRow.leftGroup = null;
        dialogWindow.layout.layout(true);
    });
}

// ボタン行（再利用パーツ）ここまで / End of the reusable button row

// バージョン表示（再利用パーツ） / Version footer (reusable)

var VERSION_FOOTER_TOP_MARGIN = 4;    /* バージョンの行の上に足す余白（px。ウィンドウの間隔に足す）/ extra space above the version row, added to the window spacing */
var VERSION_FOOTER_BOTTOM_MARGIN = 8; /* バージョンの行の下の余白（px。ウィンドウの下余白をこの値にする）/ space below the version row (replaces the window's bottom margin) */
var VERSION_FOOTER_PIXEL_SIZE = 1;    /* ドット1つの大きさ（px）/ size of one dot (px) */
var VERSION_FOOTER_LETTER_GAP = 1;    /* 字の間（ドット）/ gap between glyphs (dots) */
var VERSION_FOOTER_BRAND = "DTP Transit"; /* 右下に出す名前（字形にある文字だけ）/ name shown at the bottom right (glyph characters only) */
var VERSION_FOOTER_COLOR = isDarkUI() ? [0.45, 0.45, 0.45, 1] : [0.62, 0.62, 0.62, 1]; /* 文字の色（ディム表示に近い灰色）/ text color, a gray close to the dimmed look */

/* 字形：Sigi 7px Regular（Rasmus Andersson、CC0。https://github.com/rsms/sigi-pixel-font）の大文字・数字・「. - _ +」・空白を
   9 行のドット（# が点。上7行が大文字の高さ、下2行は小文字の下に出る部分）に写したもの。Sigi に小文字が無いので、a〜z は同じ大きさで描き足した。I は l と見分けるよう上下に横棒を足した
   / Glyphs: uppercase, digits, ". - _ +" and space from Sigi 7px Regular by Rasmus Andersson (CC0, https://github.com/rsms/sigi-pixel-font),
     nine rows each ("#" is a dot; seven rows of cap height plus two for descenders). Sigi has no lowercase, so a-z were drawn to match. I has top and bottom bars to tell it from l */
var VERSION_FOOTER_GLYPH_HEIGHT = 9;  /* 字の高さ（ドット。下2行は g・j・p・q・y の下に出る部分）/ glyph height (dots), including two descender rows */
var VERSION_FOOTER_GLYPHS = {
    "A": [".###.", "#...#", "#...#", "#####", "#...#", "#...#", "#...#", ".....", "....."],
    "B": ["####.", "#...#", "#...#", "####.", "#...#", "#...#", "####.", ".....", "....."],
    "C": [".###.", "#...#", "#....", "#....", "#....", "#...#", ".###.", ".....", "....."],
    "D": ["####.", "#...#", "#...#", "#...#", "#...#", "#...#", "####.", ".....", "....."],
    "E": ["#####", "#....", "#....", "####.", "#....", "#....", "#####", ".....", "....."],
    "F": ["#####", "#....", "#....", "####.", "#....", "#....", "#....", ".....", "....."],
    "G": [".###.", "#...#", "#....", "#..##", "#...#", "#...#", ".###.", ".....", "....."],
    "H": ["#...#", "#...#", "#...#", "#####", "#...#", "#...#", "#...#", ".....", "....."],
    "I": ["###", ".#.", ".#.", ".#.", ".#.", ".#.", "###", "...", "..."],
    "J": ["....#", "....#", "....#", "....#", "....#", "#...#", ".###.", ".....", "....."],
    "K": ["#...#", "#..#.", "#.#..", "##...", "#.#..", "#..#.", "#...#", ".....", "....."],
    "L": ["#...", "#...", "#...", "#...", "#...", "#...", "####", "....", "...."],
    "M": ["#...#", "##.##", "#.#.#", "#...#", "#...#", "#...#", "#...#", ".....", "....."],
    "N": ["#...#", "#...#", "##..#", "#.#.#", "#..##", "#...#", "#...#", ".....", "....."],
    "O": [".###.", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
    "P": ["####.", "#...#", "#...#", "####.", "#....", "#....", "#....", ".....", "....."],
    "Q": [".###.", "#...#", "#...#", "#...#", "#...#", "#..##", ".####", ".....", "....."],
    "R": ["####.", "#...#", "#...#", "####.", "#.#..", "#..#.", "#...#", ".....", "....."],
    "S": [".###.", "#...#", "#....", ".###.", "....#", "#...#", ".###.", ".....", "....."],
    "T": ["#####", "..#..", "..#..", "..#..", "..#..", "..#..", "..#..", ".....", "....."],
    "U": ["#...#", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
    "V": ["#...#", "#...#", "#...#", ".#.#.", ".#.#.", "..#..", "..#..", ".....", "....."],
    "W": ["#..#..#", "#..#..#", "#..#..#", "#..#..#", "#..#..#", "#..#..#", ".##.##.", ".......", "......."],
    "X": ["#...#", "#...#", ".#.#.", "..#..", ".#.#.", "#...#", "#...#", ".....", "....."],
    "Y": ["#...#", "#...#", ".#.#.", "..#..", "..#..", "..#..", "..#..", ".....", "....."],
    "Z": ["#####", "....#", "...#.", "..#..", ".#...", "#....", "#####", ".....", "....."],
    "a": ["....", "....", ".##.", "...#", ".###", "#..#", ".###", "....", "...."],
    "b": ["#...", "#...", "###.", "#..#", "#..#", "#..#", "###.", "....", "...."],
    "c": ["....", "....", ".###", "#...", "#...", "#...", ".###", "....", "...."],
    "d": ["...#", "...#", ".###", "#..#", "#..#", "#..#", ".###", "....", "...."],
    "e": ["....", "....", ".##.", "#..#", "####", "#...", ".###", "....", "...."],
    "f": ["..#", ".#.", "###", ".#.", ".#.", ".#.", ".#.", "...", "..."],
    "g": ["....", "....", ".###", "#..#", "#..#", "#..#", ".###", "...#", "###."],
    "h": ["#...", "#...", "###.", "#..#", "#..#", "#..#", "#..#", "....", "...."],
    "i": ["#", ".", "#", "#", "#", "#", "#", ".", "."],
    "j": [".#", "..", ".#", ".#", ".#", ".#", ".#", ".#", "#."],
    "k": ["#...", "#...", "#..#", "#.#.", "##..", "#.#.", "#..#", "....", "...."],
    "l": ["#.", "#.", "#.", "#.", "#.", "#.", ".#", "..", ".."],
    "m": [".....", ".....", "####.", "#.#.#", "#.#.#", "#.#.#", "#.#.#", ".....", "....."],
    "n": ["....", "....", "###.", "#..#", "#..#", "#..#", "#..#", "....", "...."],
    "o": ["....", "....", ".##.", "#..#", "#..#", "#..#", ".##.", "....", "...."],
    "p": ["....", "....", "###.", "#..#", "#..#", "#..#", "###.", "#...", "#..."],
    "q": ["....", "....", ".###", "#..#", "#..#", "#..#", ".###", "...#", "...#"],
    "r": ["...", "...", "#.#", "##.", "#..", "#..", "#..", "...", "..."],
    "s": ["....", "....", ".###", "#...", ".##.", "...#", "###.", "....", "...."],
    "t": ["...", ".#.", "###", ".#.", ".#.", ".#.", ".##", "...", "..."],
    "u": ["....", "....", "#..#", "#..#", "#..#", "#..#", ".###", "....", "...."],
    "v": [".....", ".....", "#...#", "#...#", ".#.#.", ".#.#.", "..#..", ".....", "....."],
    "w": [".....", ".....", "#...#", "#...#", "#.#.#", "#.#.#", ".#.#.", ".....", "....."],
    "x": ["....", "....", "#..#", "#..#", ".##.", "#..#", "#..#", "....", "...."],
    "y": ["....", "....", "#..#", "#..#", "#..#", "#..#", ".###", "...#", "###."],
    "z": ["....", "....", "####", "...#", ".##.", "#...", "####", "....", "...."],
    "0": [".###.", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
    "1": [".#.", "##.", ".#.", ".#.", ".#.", ".#.", "###", "...", "..."],
    "2": [".###.", "#...#", "....#", "...#.", "..#..", ".#...", "#####", ".....", "....."],
    "3": [".###.", "#...#", "....#", "..##.", "....#", "#...#", ".###.", ".....", "....."],
    "4": ["...#.", "..##.", ".#.#.", "#..#.", "#####", "...#.", "...#.", ".....", "....."],
    "5": ["#####", "#....", "####.", "....#", "....#", "#...#", ".###.", ".....", "....."],
    "6": [".###.", "#...#", "#....", "####.", "#...#", "#...#", ".###.", ".....", "....."],
    "7": ["#####", "....#", "....#", "...#.", "...#.", "..#..", "..#..", ".....", "....."],
    "8": [".###.", "#...#", "#...#", ".###.", "#...#", "#...#", ".###.", ".....", "....."],
    "9": [".###.", "#...#", "#...#", ".####", "....#", "#...#", ".###.", ".....", "....."],
    ".": [".", ".", ".", ".", ".", ".", "#", ".", "."],
    "-": ["...", "...", "...", "###", "...", "...", "...", "...", "..."],
    "_": ["....", "....", "....", "....", "....", "....", "####", "....", "...."],
    "+": [".....", "..#..", "..#..", "#####", "..#..", "..#..", ".....", ".....", "....."],
    " ": ["...", "...", "...", "...", "...", "...", "...", "...", "..."]
};

/**
 * ウィンドウの下端の左にスクリプト名とバージョン（SCRIPT_NAME・SCRIPT_VERSION）、右に VERSION_FOOTER_BRAND を小さく薄く入れる。部品をすべて足したあと、show() の直前に呼ぶ。
 * 直前の行（ボタン行など）の下余白を 0 にし、ウィンドウの下余白を VERSION_FOOTER_BOTTOM_MARGIN にする。
 * InDesign の ScriptUI は文字サイズの指定を無視するので、onDraw でドットを並べて描く（UITheme の isDarkUI() を使う）
 * @param {Window} targetWindow - ダイアログまたはパレット（縦並び）
 * @returns {Group|null} バージョンを描くグループ。すでに足してあれば null
 */
function addVersionFooter(targetWindow) {
    if (targetWindow.versionFooter) return null;

    /* ボタン行の下余白（BUTTON_ROW_BOTTOM_MARGIN）は、この行が引き受ける / this row takes over the button row's bottom margin */
    var lastChild = targetWindow.children[targetWindow.children.length - 1];
    if (lastChild && lastChild.type === "group") {
        var rowMargins = lastChild.margins;
        lastChild.margins = [rowMargins[0], rowMargins[1], rowMargins[2], 0];
    }
    var windowMargins = targetWindow.margins;
    targetWindow.margins = [windowMargins[0], windowMargins[1], windowMargins[2], VERSION_FOOTER_BOTTOM_MARGIN];

    var footerGroup = targetWindow.add("group");
    footerGroup.orientation = "row";
    footerGroup.alignment = ["fill", "bottom"];
    footerGroup.alignChildren = ["left", "center"];
    footerGroup.margins = [0, VERSION_FOOTER_TOP_MARGIN, 0, 0];

    /* 左は「スクリプト名 バージョン」。字形に無い文字（日本語など）を含む名前や、幅が足りないときはバージョンだけ。
       左の欄は余りの幅まで伸ばし、ダイアログの幅はバージョンの分しか求めない（名前でダイアログを広げない）
       / Left: "script name version", or just the version when the name has characters without glyphs (e.g. Japanese)
         or does not fit. The left area takes the extra width and only asks for the version's width, so the name never widens the dialog */
    var versionText = String(SCRIPT_VERSION);
    var leftCandidates = [versionText];
    if (typeof SCRIPT_NAME === "string" && hasVersionFooterGlyphs(SCRIPT_NAME)) leftCandidates.unshift(SCRIPT_NAME + " " + versionText);
    var versionCanvas = addVersionFooterCanvas(footerGroup, leftCandidates);
    versionCanvas.alignment = ["fill", "center"];
    bindVersionInfoClick(versionCanvas); /* クリックで「このスクリプトについて」を開く / click opens About This Script */
    var brandCanvas = addVersionFooterCanvas(footerGroup, [VERSION_FOOTER_BRAND]);
    brandCanvas.alignment = ["right", "center"];
    brandCanvas.maximumSize = brandCanvas.preferredSize;
    targetWindow.versionFooter = footerGroup;
    return versionCanvas;
}

/**
 * 文字列のすべての文字に字形があるかを返す
 * @param {string} dotText - 文字列
 * @returns {boolean} すべてあれば true
 */
function hasVersionFooterGlyphs(dotText) {
    for (var i = 0; i < dotText.length; i++) {
        if (!VERSION_FOOTER_GLYPHS.hasOwnProperty(dotText.charAt(i))) return false;
    }
    return dotText.length > 0;
}

/**
 * ドットで文字列を描くグループを足す。候補のうち、欄の幅に収まる最初のものを描く
 * @param {Group} parentGroup - 足す先
 * @param {string[]} dotTexts - 描く文字列の候補（長い順。いちばん短いものの幅を欄の幅として求める）
 * @returns {Group} 描くグループ
 */
function addVersionFooterCanvas(parentGroup, dotTexts) {
    var dotCanvas = parentGroup.add("group");
    var shortestText = dotTexts[dotTexts.length - 1];
    dotCanvas.preferredSize = [measureVersionFooterDots(shortestText) * VERSION_FOOTER_PIXEL_SIZE, VERSION_FOOTER_GLYPH_HEIGHT * VERSION_FOOTER_PIXEL_SIZE];
    dotCanvas.helpTip = dotTexts[0];
    dotCanvas.onDraw = function () {
        var availableWidth = this.size ? this.size.width : 0;
        var drawText = shortestText;
        for (var i = 0; i < dotTexts.length; i++) {
            if (measureVersionFooterDots(dotTexts[i]) * VERSION_FOOTER_PIXEL_SIZE <= availableWidth) {
                drawText = dotTexts[i];
                break;
            }
        }
        drawVersionFooterDots(this.graphics, drawText);
    };
    return dotCanvas;
}

/**
 * 文字列の幅をドットの数で返す（字形に無い文字は数えない）
 * @param {string} versionText - 文字列
 * @returns {number} 幅（ドット）
 */
function measureVersionFooterDots(versionText) {
    var dotCount = 0;
    for (var i = 0; i < versionText.length; i++) {
        var glyphRows = VERSION_FOOTER_GLYPHS[versionText.charAt(i)];
        if (!glyphRows) continue;
        if (dotCount > 0) dotCount += VERSION_FOOTER_LETTER_GAP;
        dotCount += glyphRows[0].length;
    }
    return dotCount;
}

/**
 * 文字列をドットで描く。横に続くドットは1つの四角にまとめて塗る
 * @param {ScriptUIGraphics} canvasGraphics - 描く先の graphics
 * @param {string} versionText - 文字列
 * @returns {void}
 */
function drawVersionFooterDots(canvasGraphics, versionText) {
    var footerBrush = canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, VERSION_FOOTER_COLOR);
    var dotSize = VERSION_FOOTER_PIXEL_SIZE;
    var cursorDots = 0;
    canvasGraphics.newPath();
    for (var i = 0; i < versionText.length; i++) {
        var glyphRows = VERSION_FOOTER_GLYPHS[versionText.charAt(i)];
        if (!glyphRows) continue;
        if (cursorDots > 0) cursorDots += VERSION_FOOTER_LETTER_GAP;
        for (var row = 0; row < glyphRows.length; row++) {
            var rowText = glyphRows[row];
            var runStart = -1;
            for (var col = 0; col <= rowText.length; col++) {
                var isDot = col < rowText.length && rowText.charAt(col) === "#";
                if (isDot && runStart < 0) runStart = col;
                if (!isDot && runStart >= 0) {
                    canvasGraphics.rectPath((cursorDots + runStart) * dotSize, row * dotSize, (col - runStart) * dotSize, dotSize);
                    runStart = -1;
                }
            }
        }
        cursorDots += glyphRows[0].length;
    }
    canvasGraphics.fillPath(footerBrush);
}

// -----------------------------------------
// このスクリプトについて / About this script
// -----------------------------------------
/* 左下のスクリプト名・バージョンをクリックすると開く。SCRIPTMETA から読んだ SCRIPT_*（スクリプト情報の部品）を読み、
   この部品だけで動くよう、文言（VERSION_INFO_LABELS）とレイアウトの値も部品の中に持つ
   Opened by clicking the name and version at the bottom left. Reads the SCRIPT_* basic info,
   and keeps its own labels and layout values so the part works on its own */

var VERSION_INFO_LANG = (String($.locale || "").indexOf("ja") === 0) ? "ja" : "en"; /* 文言の言語 / label language */
var VERSION_INFO_IS_INDESIGN = (String(app.name).indexOf("InDesign") >= 0);         /* InDesign で動いているか / running in InDesign */
/* 実行中のスクリプトのファイル。ボタンを押すころには $.fileName が別のものを指すことがあるので、読み込んだ時点で控える
   The running script file, captured at load time; $.fileName may point elsewhere by the time the button is clicked */
var VERSION_INFO_SCRIPT_FILE = new File($.fileName);
var VERSION_INFO_REVEAL_APP_PATH = "/Applications/RevealInFinder.app";   /* Finder で選択表示する補助アプリ / helper app that reveals a file in the Finder */
var VERSION_INFO_REVEAL_PATH_FILE = "/tmp/illustrator_reveal_path.txt";  /* 補助アプリが読むパス（アプリの旧名のまま。変えると読めない）/ path the helper reads (keeps the app's old name) */
var VERSION_INFO_FILE_VIEWER_APP_PATH = "/Applications/OpenInFileViewer.app";   /* Path Finder が起動中なら Path Finder、そうでなければ Finder で選択表示する補助アプリ / helper app that reveals a file in Path Finder when it is running, otherwise in the Finder */
var VERSION_INFO_FILE_VIEWER_PATH_FILE = "/tmp/open_in_file_viewer_path.txt"; /* OpenInFileViewer.app が読むパス / path the helper reads */

var VERSION_INFO_WINDOW_MARGINS = 16;               /* ウィンドウの余白 / window margin */
var VERSION_INFO_WINDOW_SPACING = 12;               /* ウィンドウ内の間隔 / window spacing */
var VERSION_INFO_PANEL_MARGINS = [16, 20, 16, 12];  /* パネルの余白 [左,上,右,下] / panel margins */
var VERSION_INFO_ROW_SPACING = 6;                   /* 項目名と値の間隔 / gap between a label and its value */
var VERSION_INFO_BUTTON_SPACING = 10;               /* ボタンどうしの間隔 / gap between buttons */
var VERSION_INFO_BUTTON_ROW_MARGINS = [0, 5, 0, 14]; /* ボタン行の余白（Illustrator 標準のダイアログに合わせる）/ button row margins */
var VERSION_INFO_COPY_BUTTON_SIZE = 22;             /* コピーボタンの一辺 / copy button size */
/* コピーボタンの配色。∧∨（ステップボタン）と同じく、背景に重ねる半透明 / Copy button colors, translucent overlays like the stepper */
var VERSION_INFO_COPY_FILL_COLOR    = isDarkUI() ? [0, 0, 0, 0.10] : [1, 1, 1, 0.50]; /* 地 / background */
var VERSION_INFO_COPY_FRAME_COLOR   = isDarkUI() ? [1, 1, 1, 0.12] : [0, 0, 0, 0.15]; /* 枠線 / frame */
var VERSION_INFO_COPY_PRESSED_COLOR = isDarkUI() ? [1, 1, 1, 0.12] : [0, 0, 0, 0.13]; /* 押下中 / pressed */
var VERSION_INFO_COPY_ICON_COLOR    = isDarkUI() ? [1, 1, 1, 0.85] : [0, 0, 0, 0.70]; /* アイコン / icon */

var VERSION_INFO_LABELS = {
    dialog: {
        title: { ja: "このスクリプトについて", en: "About This Script" }
    },
    panel: {
        generalInfo: { ja: "基本情報", en: "General" },
        links: { ja: "リンク", en: "Links" }
    },
    fieldLabel: {
        scriptName: { ja: "スクリプト名", en: "Script Name" },
        scriptFeature: { ja: "機能", en: "Feature" },
        scriptVersion: { ja: "バージョン", en: "Version" }
    },
    button: {
        openReadme: { ja: "README", en: "README" },
        openSourceCode: { ja: "ソースコード", en: "Source Code" },
        openArticle: { ja: "記事（note）", en: "Article (note)" },
        revealInFinder: { ja: "Finder に表示", en: "Show in Finder" },
        revealInExplorer: { ja: "エクスプローラーに表示", en: "Show in Explorer" },
        close: { ja: "閉じる", en: "Close" }
    },
    tooltip: {
        versionInfo: { ja: "クリックで、このスクリプトについての情報を表示", en: "Click for info about this script" },
        copyScriptName: { ja: "スクリプト名をコピー", en: "Copy Script Name" }
    },
    alert: {
        copyFailed: { ja: "スクリプト名をコピーできませんでした。", en: "Could not copy the script name." }
    }
};

/**
 * VERSION_INFO_LABELS の文言を今の言語で返す
 * @param {Object} labelEntry - { ja, en }
 * @returns {string} 文言
 */
function getVersionInfoLabel(labelEntry) {
    return labelEntry[VERSION_INFO_LANG] || labelEntry.en;
}

/**
 * SCRIPT_* の値を返す（変数が無い・文字列でなければ空文字）。typeof で読むので、未定義でも例外にならない
 * @param {string} variableKey - "name" / "version" / "feature" / "readme" / "source" / "article"
 * @returns {string} 値
 */
function getVersionInfoValue(variableKey) {
    var infoValue;
    if (variableKey === "name") infoValue = (typeof SCRIPT_NAME !== "undefined") ? SCRIPT_NAME : "";
    else if (variableKey === "version") infoValue = (typeof SCRIPT_VERSION !== "undefined") ? SCRIPT_VERSION : "";
    else if (variableKey === "feature") infoValue = (typeof SCRIPT_DESCRIPTION_JA !== "undefined") ? SCRIPT_DESCRIPTION_JA : "";
    else if (variableKey === "readme") {
        if (VERSION_INFO_LANG === "ja") infoValue = (typeof SCRIPT_README_JA !== "undefined") ? SCRIPT_README_JA : "";
        else infoValue = (typeof SCRIPT_README_EN !== "undefined") ? SCRIPT_README_EN : "";
    }
    else if (variableKey === "source") infoValue = (typeof SCRIPT_SOURCE_URL !== "undefined") ? SCRIPT_SOURCE_URL : "";
    else if (variableKey === "article") infoValue = (typeof SCRIPT_ARTICLE_URL !== "undefined") ? SCRIPT_ARTICLE_URL : "";
    return (infoValue === undefined || infoValue === null) ? "" : String(infoValue);
}

/**
 * 左下のスクリプト名・バージョンをクリックしたら、「このスクリプトについて」のダイアログを開くようにする
 * @param {Group} versionCanvas - addVersionFooterCanvas() で作った左の欄
 * @returns {void}
 */
function bindVersionInfoClick(versionCanvas) {
    versionCanvas.helpTip = getVersionInfoLabel(VERSION_INFO_LABELS.tooltip.versionInfo);
    /* mousedown で開くと、離したときのイベントが閉じたあとの欄に届くので mouseup で開く
       Open on mouseup so the release does not land on the footer after the dialog closes */
    versionCanvas.addEventListener("mouseup", function () {
        showVersionInfoDialog(versionCanvas.window.type === "palette");
    });
}

/**
 * 「このスクリプトについて」のダイアログを開く。スクリプト名（コピーボタン付き）・機能・バージョンの［基本情報］パネル、
 * README・ソースコード・記事を開く［リンク］パネル、［Finder に表示］［閉じる］を並べる
 * @param {boolean} isFromPalette - 常駐パレットから開いたなら true（Illustrator のコピーを BridgeTalk 経由にする）
 * @returns {void}
 */
function showVersionInfoDialog(isFromPalette) {
    var infoDialog = new Window("dialog", getVersionInfoLabel(VERSION_INFO_LABELS.dialog.title));
    infoDialog.orientation = "column";
    infoDialog.alignChildren = "fill";
    infoDialog.margins = VERSION_INFO_WINDOW_MARGINS;
    infoDialog.spacing = VERSION_INFO_WINDOW_SPACING;

    var infoPanel = addVersionInfoPanel(infoDialog, VERSION_INFO_LABELS.panel.generalInfo);
    /* コピーボタンはスクリプト名だけ / Only the script name gets a copy button */
    addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptName, getVersionInfoValue("name"), isFromPalette);
    /* 機能は README の見出しで日本語だけなので、日本語の画面だけに出す / The feature is the Japanese README title, shown only in the Japanese UI */
    if (VERSION_INFO_LANG === "ja" && getVersionInfoValue("feature") !== "") {
        addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptFeature, getVersionInfoValue("feature"), null);
    }
    addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptVersion, getVersionInfoValue("version"), null);
    alignVersionInfoLabels(infoPanel);

    /* URL が無いボタンはディム表示にして、並びはスクリプトごとに変えない / Dim buttons without a URL; keep the same buttons everywhere */
    var linksPanel = addVersionInfoPanel(infoDialog, VERSION_INFO_LABELS.panel.links);
    var linkButtonRow = linksPanel.add("group");
    linkButtonRow.orientation = "row";
    linkButtonRow.alignment = ["left", "center"];
    linkButtonRow.alignChildren = ["left", "center"];
    linkButtonRow.spacing = VERSION_INFO_BUTTON_SPACING;
    addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openReadme, getVersionInfoValue("readme"));
    addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openSourceCode, getVersionInfoValue("source"));
    addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openArticle, getVersionInfoValue("article"));

    /* ボタン行：左に［Finder に表示］、右に［閉じる］ / Button row: Show in Finder at the left, Close at the right */
    var buttonRow = infoDialog.add("group");
    buttonRow.orientation = "row";
    buttonRow.alignment = ["fill", "bottom"];
    buttonRow.alignChildren = ["left", "center"];
    buttonRow.margins = VERSION_INFO_BUTTON_ROW_MARGINS;
    buttonRow.spacing = VERSION_INFO_BUTTON_SPACING;
    var revealLabel = (File.fs === "Windows") ? VERSION_INFO_LABELS.button.revealInExplorer : VERSION_INFO_LABELS.button.revealInFinder;
    var revealButton = buttonRow.add("button", undefined, getVersionInfoLabel(revealLabel));
    if (VERSION_INFO_SCRIPT_FILE.exists) {
        revealButton.helpTip = VERSION_INFO_SCRIPT_FILE.fsName;
        revealButton.onClick = function () {
            revealVersionInfoScriptFile(VERSION_INFO_SCRIPT_FILE);
            infoDialog.close();
        };
    } else {
        revealButton.enabled = false;
    }
    /* 余りの幅を吸って、［閉じる］を右端に寄せる / Absorbs the extra width so Close sits at the right edge */
    var buttonSpacer = buttonRow.add("group");
    buttonSpacer.alignment = ["fill", "fill"];
    buttonSpacer.minimumSize.width = 0;
    var closeButton = buttonRow.add("button", undefined, getVersionInfoLabel(VERSION_INFO_LABELS.button.close), { name: "ok" });
    closeButton.alignment = ["right", "center"];
    /* return でも esc でも閉じる / Close with both Return and Esc */
    infoDialog.defaultElement = closeButton;
    infoDialog.cancelElement = closeButton;
    infoDialog.onShow = function () {
        pinVersionInfoCopyButton(infoPanel);
    };
    infoDialog.show();
}

/**
 * 「このスクリプトについて」のダイアログにパネルを足す
 * @param {Window} infoDialog - 足す先のダイアログ
 * @param {Object} titleEntry - パネル名の文言 { ja, en }
 * @returns {Panel} パネル
 */
function addVersionInfoPanel(infoDialog, titleEntry) {
    var infoPanel = infoDialog.add("panel", undefined, getVersionInfoLabel(titleEntry));
    infoPanel.orientation = "column";
    infoPanel.alignChildren = ["fill", "top"];
    infoPanel.alignment = "fill";
    infoPanel.margins = VERSION_INFO_PANEL_MARGINS;
    infoPanel.spacing = VERSION_INFO_WINDOW_SPACING;
    return infoPanel;
}

/**
 * ［基本情報］パネルに「項目名 : 値」の1行を足す（値は見せるだけなので statictext）
 * @param {Panel} infoPanel - 足す先のパネル
 * @param {Object} labelEntry - 項目名の文言 { ja, en }
 * @param {string} valueText - 表示する値
 * @param {boolean|null} copyFromPalette - 値の右にコピーボタンを置くなら true / false（常駐パレットから開いたか）、置かないなら null
 * @returns {StaticText} 値の statictext
 */
function addVersionInfoRow(infoPanel, labelEntry, valueText, copyFromPalette) {
    var infoRow = infoPanel.add("group");
    infoRow.orientation = "row";
    infoRow.alignment = ["fill", "center"];
    infoRow.alignChildren = ["left", "center"];
    infoRow.spacing = VERSION_INFO_ROW_SPACING;
    /* 項目名のコロンは日本語が「 :」、英語が「:」 / Colon: " :" in Japanese, ":" in English */
    var rowLabel = infoRow.add("statictext", undefined, getVersionInfoLabel(labelEntry) + (VERSION_INFO_LANG === "ja" ? " :" : ":"));
    rowLabel.justify = "right";
    var valueLabel = infoRow.add("statictext", undefined, valueText);
    if (copyFromPalette === null) return valueLabel;
    /* statictext の fill では伸びないことがあるので、伸びるスペーサーでコピーボタンをパネルの右端に寄せる
       A stretching spacer (statictext fill is unreliable) pushes the copy button to the panel's right edge */
    var copySpacer = infoRow.add("group");
    copySpacer.alignment = ["fill", "fill"];
    copySpacer.minimumSize.width = 0;
    infoRow.copyButton = addVersionInfoCopyButton(infoRow, valueLabel, copyFromPalette);
    return valueLabel;
}

/**
 * コピーボタンを［基本情報］パネルの右端に置き直す（表示時、レイアウトが決まったあとに呼ぶ）。
 * 行の fill・スペーサーだけでは、項目の値が短い行がパネルの幅まで伸びないことがあるので、行の幅とボタンの位置を直接入れる
 * @param {Panel} infoPanel - ［基本情報］パネル
 * @returns {void}
 */
function pinVersionInfoCopyButton(infoPanel) {
    var innerWidth = infoPanel.size.width - VERSION_INFO_PANEL_MARGINS[0] - VERSION_INFO_PANEL_MARGINS[2];
    for (var i = 0; i < infoPanel.children.length; i++) {
        var infoRow = infoPanel.children[i];
        if (!infoRow.copyButton || !infoRow.size || infoRow.size.width >= innerWidth) continue;
        infoRow.size = [innerWidth, infoRow.size.height];
        infoRow.copyButton.location = [innerWidth - infoRow.copyButton.size.width, infoRow.copyButton.location[1]];
    }
}

/**
 * ［基本情報］パネルの項目名を、いちばん長いものの幅にそろえる
 * @param {Panel} infoPanel - 対象のパネル
 * @returns {void}
 */
function alignVersionInfoLabels(infoPanel) {
    var rowLabels = [];
    var labelWidth = 0;
    for (var i = 0; i < infoPanel.children.length; i++) {
        var rowLabel = infoPanel.children[i].children[0]; /* 行の先頭は項目名 / each row starts with its label */
        rowLabels.push(rowLabel);
        labelWidth = Math.max(labelWidth, rowLabel.graphics.measureString(rowLabel.text)[0]);
    }
    for (var j = 0; j < rowLabels.length; j++) {
        rowLabels[j].preferredSize.width = Math.ceil(labelWidth) + 2;
    }
}

/**
 * URL を開くボタンを足す。URL が無ければディム表示にする。開いたらダイアログは閉じる
 * @param {Window} infoDialog - ボタンを置くダイアログ
 * @param {Group} buttonGroup - 足す先のグループ
 * @param {Object} labelEntry - ボタンの文言 { ja, en }
 * @param {string} targetUrl - 開く URL（空ならディム表示）
 * @returns {void}
 */
function addVersionInfoLinkButton(infoDialog, buttonGroup, labelEntry, targetUrl) {
    var linkButton = buttonGroup.add("button", undefined, getVersionInfoLabel(labelEntry));
    if (!targetUrl) {
        linkButton.enabled = false;
        return;
    }
    linkButton.helpTip = targetUrl;
    linkButton.onClick = function () {
        openVersionInfoUrl(targetUrl);
        infoDialog.close();
    };
}

/**
 * 値をクリップボードへコピーするアイコンのボタンを足す。コピーしたらアイコンをチェックマークに変え、ポインタが外れたら戻す
 * @param {Group} infoRow - 足す先の行
 * @param {StaticText} valueLabel - コピーする値の statictext
 * @param {boolean} isFromPalette - 常駐パレットから開いたなら true
 * @returns {Group} ボタンとして使う group
 */
function addVersionInfoCopyButton(infoRow, valueLabel, isFromPalette) {
    var buttonSize = VERSION_INFO_COPY_BUTTON_SIZE;
    var copyButton = infoRow.add("group");
    copyButton.preferredSize = [buttonSize, buttonSize];
    copyButton.minimumSize = [buttonSize, buttonSize];
    copyButton.maximumSize = [buttonSize, buttonSize];
    copyButton.helpTip = getVersionInfoLabel(VERSION_INFO_LABELS.tooltip.copyScriptName);
    copyButton.isPressed = false;
    copyButton.isCopied = false;

    copyButton.onDraw = function () {
        var buttonGraphics = copyButton.graphics;
        var fillColor = copyButton.isPressed ? VERSION_INFO_COPY_PRESSED_COLOR : VERSION_INFO_COPY_FILL_COLOR;
        buttonGraphics.newPath();
        buttonGraphics.rectPath(0, 0, buttonSize, buttonSize);
        buttonGraphics.fillPath(buttonGraphics.newBrush(buttonGraphics.BrushType.SOLID_COLOR, fillColor));
        buttonGraphics.newPath();
        buttonGraphics.rectPath(0.5, 0.5, buttonSize - 1, buttonSize - 1);
        buttonGraphics.strokePath(buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_FRAME_COLOR, 1));
        if (copyButton.isCopied) drawVersionInfoCheckIcon(buttonGraphics, buttonSize);
        else drawVersionInfoCopyIcon(buttonGraphics, buttonSize);
    };

    /**
     * 状態を変えて描き直す（group には notify() が無いので隠して再表示する）
     * @param {boolean} isPressed - 押下中なら true
     * @param {boolean} isCopied - コピー済みなら true
     * @returns {void}
     */
    function repaint(isPressed, isCopied) {
        if (copyButton.isPressed === isPressed && copyButton.isCopied === isCopied) return;
        copyButton.isPressed = isPressed;
        copyButton.isCopied = isCopied;
        copyButton.hide();
        copyButton.show();
    }
    copyButton.addEventListener("mousedown", function () { repaint(true, false); });
    copyButton.addEventListener("mouseup", function () {
        if (!copyButton.isPressed) return;
        var hasCopied = copyVersionInfoText(valueLabel.text, isFromPalette);
        repaint(false, hasCopied);
        if (!hasCopied) alert(getVersionInfoLabel(VERSION_INFO_LABELS.alert.copyFailed));
    });
    /* 押したまま外へ出たとき・コピーのあと離れたときは元の見た目に戻す / Reset when the pointer leaves */
    copyButton.addEventListener("mouseout", function () { repaint(false, false); });
    return copyButton;
}

/**
 * コピーのアイコン（後ろの四角に前の四角を重ねた形）を描く
 * @param {ScriptUIGraphics} buttonGraphics - 描画先
 * @param {number} buttonSize - ボタンの一辺
 * @returns {void}
 */
function drawVersionInfoCopyIcon(buttonGraphics, buttonSize) {
    var iconPen = buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_ICON_COLOR, 1);
    var sheetSize = 9;
    var offset = 3;
    var frontLeft = Math.round((buttonSize - sheetSize - offset) / 2) + offset + 0.5;
    var frontTop = Math.round((buttonSize - sheetSize - offset) / 2) + offset + 0.5;
    var backLeft = frontLeft - offset;
    var backTop = frontTop - offset;
    /* 後ろの四角は、前の四角に隠れる部分を描かない（上と左の辺だけ）/ Draw only the visible top and left of the back sheet */
    buttonGraphics.newPath();
    buttonGraphics.moveTo(frontLeft, backTop + sheetSize);
    buttonGraphics.lineTo(backLeft, backTop + sheetSize);
    buttonGraphics.lineTo(backLeft, backTop);
    buttonGraphics.lineTo(backLeft + sheetSize, backTop);
    buttonGraphics.lineTo(backLeft + sheetSize, frontTop);
    buttonGraphics.strokePath(iconPen);
    buttonGraphics.newPath();
    buttonGraphics.rectPath(frontLeft, frontTop, sheetSize, sheetSize);
    buttonGraphics.strokePath(iconPen);
}

/**
 * コピーしたあとのチェックマークを描く
 * @param {ScriptUIGraphics} buttonGraphics - 描画先
 * @param {number} buttonSize - ボタンの一辺
 * @returns {void}
 */
function drawVersionInfoCheckIcon(buttonGraphics, buttonSize) {
    var center = buttonSize / 2;
    buttonGraphics.newPath();
    buttonGraphics.moveTo(center - 4.5, center);
    buttonGraphics.lineTo(center - 1.5, center + 3);
    buttonGraphics.lineTo(center + 4.5, center - 3.5);
    buttonGraphics.strokePath(buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_ICON_COLOR, 1.5));
}

/**
 * 文字列をクリップボードにコピーする。
 * InDesign は AppleScript（Windows は VBScript）の doScript で書き込む。
 * Illustrator は文字列を直接送る API が無いので、一時レイヤーのテキストフレームを選んでコピーする（プレーンテキストも入る）。
 * Illustrator の常駐パレットからは DOM に触れないので、同じ処理を BridgeTalk でメインエンジンに渡す
 * @param {string} copyText - コピーする文字列
 * @param {boolean} isFromPalette - 常駐パレットから開いたなら true
 * @returns {boolean} コピーの操作まで進めたら true
 */
function copyVersionInfoText(copyText, isFromPalette) {
    try {
        if (VERSION_INFO_IS_INDESIGN) {
            if (File.fs === "Windows") {
                app.doScript('CreateObject("htmlfile").parentWindow.clipboardData.setData "text", "' + copyText.replace(/"/g, '""') + '"', ScriptLanguage.VISUAL_BASIC);
            } else {
                app.doScript('set the clipboard to "' + copyText.replace(/\\/g, "\\\\").replace(/"/g, '\\"') + '"', ScriptLanguage.APPLESCRIPT_LANGUAGE);
            }
            return true;
        }
        var copyScript = buildVersionInfoCopyScript(copyText);
        if (!isFromPalette) return eval(copyScript) === true;
        var copyMessage = new BridgeTalk();
        copyMessage.target = BridgeTalk.appSpecifier; /* 複数バージョンを起動していても、今のバージョンに送る / the running version, even with several installed */
        copyMessage.body = copyScript;
        copyMessage.send();
        return true;
    } catch (e) {
        return false;
    }
}

/**
 * Illustrator でコピーする処理を文字列で組み立てる（BridgeTalk でも送れるよう、関数の toString() は使わない）。
 * 一時レイヤーにテキストフレームを作り、フレームを選んでメニューコマンドでコピーして、レイヤーごと消す。
 * 文字として選択（textRange.select()）してコピーすると「オブジェクトをコピーできません」の警告が出るので使わない。
 * 選択と作業レイヤーは元に戻す。ドキュメントが無ければ一時ドキュメントを作って閉じる
 * @param {string} copyText - コピーする文字列
 * @returns {string} 実行すると true / false を返すスクリプト
 */
function buildVersionInfoCopyScript(copyText) {
    return [
        "(function (copyText) {",
        "    var usingTempDoc = (app.documents.length === 0);",
        "    var targetDoc = usingTempDoc ? app.documents.add() : app.activeDocument;",
        "    var savedSelection = (!usingTempDoc && targetDoc.selection instanceof Array) ? targetDoc.selection : [];",
        "    var savedActiveLayer = usingTempDoc ? null : targetDoc.activeLayer;",
        "    var tempLayer = null;",
        "    var hasCopied = false;",
        "    try {",
        "        tempLayer = targetDoc.layers.add();",
        "        var tempFrame = tempLayer.textFrames.add();",
        "        tempFrame.contents = copyText;",
        "        app.redraw();",
        "        app.executeMenuCommand('deselectall');",
        "        tempFrame.selected = true;",
        "        app.redraw();",
        "        app.executeMenuCommand('copy');",
        "        app.redraw();",
        "        hasCopied = true;",
        "    } catch (e) { }",
        "    if (tempLayer) { try { tempLayer.remove(); } catch (e) { } }",
        "    if (usingTempDoc) { targetDoc.close(SaveOptions.DONOTSAVECHANGES); return hasCopied; }",
        "    try { targetDoc.activeLayer = savedActiveLayer; } catch (e) { }",
        "    targetDoc.selection = null;",
        "    for (var i = 0; i < savedSelection.length; i++) { try { savedSelection[i].selected = true; } catch (e) { } }",
        "    app.redraw();",
        "    return hasCopied;",
        "})(" + quoteVersionInfoString(copyText) + ");"
    ].join(" "); /* 行コメントを含まないので1行につなぐ（BridgeTalk の転送で改行が化けない）/ joined on one line; there are no line comments */
}

/**
 * 文字列を、スクリプトに埋め込める二重引用符のリテラルにする
 * @param {string} sourceText - 文字列
 * @returns {string} "…" の形のリテラル
 */
function quoteVersionInfoString(sourceText) {
    return '"' + String(sourceText).replace(/\\/g, "\\\\").replace(/"/g, '\\"').replace(/\r/g, "\\r").replace(/\n/g, "\\n") + '"';
}

/**
 * ファイルを選択した状態で表示する。OpenInFileViewer.app があれば Path Finder が起動中なら Path Finder、そうでなければ Finder で表示し、
 * 無ければ RevealInFinder.app で Finder に表示する。どちらも無いときは入っているフォルダーを開く
 * @param {File} scriptFile - 表示するファイル
 * @returns {void}
 */
function revealVersionInfoScriptFile(scriptFile) {
    if (launchVersionInfoHelperApp(VERSION_INFO_FILE_VIEWER_APP_PATH, VERSION_INFO_FILE_VIEWER_PATH_FILE, scriptFile.fsName)) return;
    if (launchVersionInfoHelperApp(VERSION_INFO_REVEAL_APP_PATH, VERSION_INFO_REVEAL_PATH_FILE, scriptFile.fsName)) return;
    /* アプリが無い・起動できないときは、何も起きないままにせずフォルダーを開く / Otherwise open the enclosing folder */
    scriptFile.parent.execute();
}

/**
 * 補助アプリが読む一時ファイルにパスを書き出してから、アプリを起動する
 * @param {string} appPath - 補助アプリ（.app）のパス
 * @param {string} pathFilePath - アプリが読む一時ファイルのパス
 * @param {string} targetPath - 表示するファイルの絶対パス
 * @returns {boolean} 起動できたら true。Mac 以外・アプリが無い・起動できないときは false
 */
function launchVersionInfoHelperApp(appPath, pathFilePath, targetPath) {
    /* .app は実体がフォルダーなので File.exists が false になる環境がある。Folder でも確かめる / An .app is a folder, so check with Folder too */
    if (File.fs !== "Macintosh" || !(new Folder(appPath).exists || new File(appPath).exists)) return false;
    return writeVersionInfoRevealPath(pathFilePath, targetPath) && new File(appPath).execute();
}

/**
 * 補助アプリに渡すパスを一時ファイルへ書き出す（UTF-8、改行なし）
 * @param {string} pathFilePath - 一時ファイルのパス
 * @param {string} targetPath - 絶対パス
 * @returns {boolean} 書き出せたら true
 */
function writeVersionInfoRevealPath(pathFilePath, targetPath) {
    var pathFile = new File(pathFilePath);
    pathFile.encoding = "UTF-8";
    pathFile.lineFeed = "Unix";
    if (!pathFile.open("w")) return false;
    var hasWritten = pathFile.write(targetPath);
    pathFile.close();
    return hasWritten;
}

/**
 * URL を既定のブラウザーで開く（一時的なショートカットファイルを作って開く）
 * @param {string} targetUrl - 開く URL
 * @returns {void}
 */
function openVersionInfoUrl(targetUrl) {
    var isMac = (File.fs === "Macintosh");
    var shortcutFile = new File(Folder.temp.fsName + "/VersionInfoLink" + (isMac ? ".webloc" : ".url"));
    shortcutFile.encoding = "UTF-8";
    shortcutFile.open("w");
    if (isMac) {
        var escapedUrl = targetUrl.replace(/&/g, "&amp;").replace(/</g, "&lt;");
        shortcutFile.write('<?xml version="1.0" encoding="UTF-8"?>\n'
            + '<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">\n'
            + '<plist version="1.0"><dict><key>URL</key><string>' + escapedUrl + '</string></dict></plist>\n');
    } else {
        shortcutFile.write("[InternetShortcut]\r\nURL=" + targetUrl + "\r\n");
    }
    shortcutFile.close();
    shortcutFile.execute();
}

// バージョン表示（再利用パーツ）ここまで / End of the reusable version footer

var LABELS = {
    dialog: {
        title: { ja: "PDF を1ページずつ配置", en: "Place PDF Pages" },
        choosePdf: { ja: "配置する PDF を選択", en: "Choose a PDF to place" }
    },
    field: {
        pdf:       { ja: "PDF", en: "PDF" },
        pageCount: { ja: "ページ数", en: "Pages" }
    },
    pageInfo: {
        count:        { ja: "{count}", en: "{count}" },
        countAdded:   { ja: "{count}（{added} ページ追加）", en: "{count} (adds {added})" },
        unknown:      { ja: "読み取れません（配置しながら数えます）", en: "Unknown (counted while placing)" }
    },
    panel: {
        startPage: { ja: "開始ページ", en: "Start Page" },
        placement: { ja: "配置", en: "Placement" },
        crop:      { ja: "トリミング", en: "Crop to" }
    },
    radio: {
        firstPage:   { ja: "1ページ目", en: "First page" },
        currentPage: { ja: "現在のページ（{name}）", en: "Current page ({name})" },
        center:      { ja: "原寸でページの中央", en: "Actual size, centered" },
        fitPage:     { ja: "ページに合わせる", en: "Fit to page" }
    },
    crop: {
        trim:          { ja: "仕上がり", en: "Trim" },
        bleed:         { ja: "裁ち落とし", en: "Bleed" },
        media:         { ja: "メディア", en: "Media" },
        cropBox:       { ja: "トリミング", en: "Crop" },
        art:           { ja: "アート", en: "Art" },
        visibleLayers: { ja: "バウンディングボックス（表示レイヤーのみ）", en: "Bounding Box (Visible Layers Only)" },
        allLayers:     { ja: "バウンディングボックス（すべてのレイヤー）", en: "Bounding Box (All Layers)" }
    },
    tooltip: {
        currentPage: { ja: "レイアウトウィンドウに表示中のページから配置します", en: "Start from the page shown in the layout window" },
        fitPage:     { ja: "縦横比を保ったまま、ページに収まる大きさにします", en: "Scale proportionally to fit the page" }
    },
    button: {
        ok:     { ja: "OK", en: "OK" },
        cancel: { ja: "キャンセル", en: "Cancel" }
    },
    progress: {
        status:          { ja: "{page} ページ目を配置中...", en: "Placing page {page}..." },
        statusWithTotal: { ja: "{page} / {total} ページを配置中...", en: "Placing page {page} of {total}..." }
    },
    undo: {
        placePdf: { ja: "PDF を1ページずつ配置", en: "Place PDF Pages" }
    },
    alert: {
        noDocument: { ja: "ドキュメントが開いていません。", en: "No document is open." },
        layerUnavailable: {
            ja: "作業中のレイヤー「{name}」がロックされているか、非表示です。",
            en: "The active layer \"{name}\" is locked or hidden."
        },
        placeFailed: {
            ja: "PDF を配置できませんでした（{count} ページまで配置済み）。\n{message}",
            en: "Could not place the PDF ({count} pages placed).\n{message}"
        }
    }
};

/* トリミングの選択肢（並びは InDesign の［配置］のオプションに合わせず、よく使う順）/ Crop choices, most used first */
var CROP_CHOICES = [
    { enumName: "CROP_TRIM",                   labelKey: "crop.trim" },
    { enumName: "CROP_BLEED",                  labelKey: "crop.bleed" },
    { enumName: "CROP_MEDIA",                  labelKey: "crop.media" },
    { enumName: "CROP_PDF",                    labelKey: "crop.cropBox" },
    { enumName: "CROP_ART",                    labelKey: "crop.art" },
    { enumName: "CROP_CONTENT_VISIBLE_LAYERS", labelKey: "crop.visibleLayers" },
    { enumName: "CROP_CONTENT_ALL_LAYERS",     labelKey: "crop.allLayers" }
];

// =========================================
// 実行前のチェック / Preconditions
// =========================================

/**
 * レイアウトウィンドウに表示中のドキュメントページを返す
 * @returns {Page|null} 表示中のページ。レイアウトウィンドウでない・親ページを表示中なら null
 */
function getActiveDocumentPage() {
    try {
        if (app.activeWindow.constructor.name !== "LayoutWindow") return null;
        var activePage = app.activeWindow.activePage;
        /* 親ページは document.pages に無いので開始ページにできない / A parent page is not in document.pages */
        if (activePage.parent instanceof MasterSpread) return null;
        return activePage;
    } catch (e) {
        return null;
    }
}

/**
 * この InDesign で使えるトリミングの選択肢だけを返す（古い版に無い列挙子は除く）
 * @returns {Array<{enumName: string, labelKey: string, cropValue: PDFCrop}>} 選択肢
 */
function getAvailableCropChoices() {
    var availableChoices = [];
    for (var i = 0; i < CROP_CHOICES.length; i++) {
        var cropValue;
        try {
            cropValue = PDFCrop[CROP_CHOICES[i].enumName];
        } catch (e) {
            cropValue = undefined;
        }
        if (cropValue === undefined) continue;
        availableChoices.push({
            enumName: CROP_CHOICES[i].enumName,
            labelKey: CROP_CHOICES[i].labelKey,
            cropValue: cropValue
        });
    }
    return availableChoices;
}

/**
 * 今の［配置］の設定のトリミングが選択肢の何番目かを返す
 * @param {Array<{cropValue: PDFCrop}>} cropChoices - getAvailableCropChoices() の戻り値
 * @returns {number} 位置。見つからなければ 0（仕上がり）
 */
function findCurrentCropIndex(cropChoices) {
    var currentCrop;
    try {
        currentCrop = app.pdfPlacePreferences.pdfCrop;
    } catch (e) {
        return 0;
    }
    for (var i = 0; i < cropChoices.length; i++) {
        if (cropChoices[i].cropValue == currentCrop) return i;
    }
    return 0;
}

// =========================================
// ダイアログ / Dialogs
// =========================================

/**
 * 配置する PDF をファイルダイアログで選ばせる
 * @returns {File|null} 選んだ PDF。キャンセルなら null
 */
function choosePdfFile() {
    var pdfFilter = ($.os.indexOf("Windows") === 0)
        ? "PDF:*.pdf"
        : function (fileEntry) {
            return (fileEntry instanceof Folder) || /\.pdf$/i.test(fileEntry.name);
        };
    var pdfFile = File.openDialog(getLabel("dialog.choosePdf"), pdfFilter, false);
    return pdfFile ? pdfFile : null;
}

/**
 * 長いファイル名の中ほどを「...」で省く（ダイアログを名前で広げないため）
 * @param {string} fileName - ファイル名
 * @param {number} maxLength - 最大文字数
 * @returns {string} 省いた名前
 */
function shortenFileName(fileName, maxLength) {
    if (fileName.length <= maxLength) return fileName;
    var headLength = Math.ceil((maxLength - 3) / 2);
    var tailLength = Math.floor((maxLength - 3) / 2);
    return fileName.substring(0, headLength) + "..." + fileName.substring(fileName.length - tailLength);
}

/**
 * ダイアログのページ数の行の文言を作る
 * @param {number} pdfPageCount - PDF のページ数（読めなければ 0）
 * @param {number} documentPageCount - ドキュメントのページ数
 * @param {number} startPageIndex - 配置を始めるページの位置（0 から）
 * @returns {string} 「12（2 ページ追加）」など
 */
function buildPageCountText(pdfPageCount, documentPageCount, startPageIndex) {
    if (!(pdfPageCount > 0)) return getLabel("pageInfo.unknown");
    var addedPageCount = Math.max(0, startPageIndex + pdfPageCount - documentPageCount);
    if (addedPageCount === 0) return getLabel("pageInfo.count", { count: pdfPageCount });
    return getLabel("pageInfo.countAdded", { count: pdfPageCount, added: addedPageCount });
}

/**
 * 配置のオプションのダイアログを表示する
 * @param {File} pdfFile - 配置する PDF
 * @param {number} pdfPageCount - PDF のページ数（読めなければ 0）
 * @param {number} documentPageCount - ドキュメントのページ数
 * @param {Page|null} currentPage - 表示中のドキュメントページ（無ければ null）
 * @param {Array<{labelKey: string, cropValue: PDFCrop}>} cropChoices - トリミングの選択肢
 * @returns {{startPageIndex: number, cropValue: PDFCrop, fitToPage: boolean}|null} 設定。キャンセルなら null
 */
function showPlaceOptionsDialog(pdfFile, pdfPageCount, documentPageCount, currentPage, cropChoices) {
    var placeDialog = new Window("dialog", getLabel("dialog.title"));
    setupWindow(placeDialog);

    /* PDF の名前（パスはツールチップ）/ PDF name, full path in the tooltip */
    var fileRow = placeDialog.add("group");
    setupRow(fileRow, "left", 6);
    fileRow.add("statictext", undefined, labelText("field.pdf"));
    var fileNameText = fileRow.add("statictext", undefined, shortenFileName(decodeURI(pdfFile.name), FILE_NAME_MAX_LENGTH));
    fileNameText.helpTip = pdfFile.fsName;

    /* PDF のページ数と、追加するページ数（開始ページで変わる）/ PDF page count and pages to add (depends on the start page) */
    var pageCountRow = placeDialog.add("group");
    setupRow(pageCountRow, "left", 6);
    pageCountRow.add("statictext", undefined, labelText("field.pageCount"));
    var firstPageInfo = buildPageCountText(pdfPageCount, documentPageCount, 0);
    var currentPageInfo = currentPage ? buildPageCountText(pdfPageCount, documentPageCount, currentPage.documentOffset) : firstPageInfo;
    /* 長いほうの文言で幅を決め、表示した時点で今の設定の文言にする / size with the longer text, then show the current one */
    var pageCountText = pageCountRow.add("statictext", undefined,
        (currentPageInfo.length > firstPageInfo.length) ? currentPageInfo : firstPageInfo);

    /* 左に開始ページ・配置、右にトリミング / Start page and placement on the left, crop on the right */
    var columnsGroup = placeDialog.add("group");
    columnsGroup.orientation = "row";
    columnsGroup.alignChildren = ["fill", "top"];
    columnsGroup.spacing = COLUMN_SPACING;

    var leftColumn = columnsGroup.add("group");
    leftColumn.orientation = "column";
    leftColumn.alignChildren = ["fill", "top"];
    leftColumn.spacing = WINDOW_SPACING;

    var startPagePanel = leftColumn.add("panel", undefined, getLabel("panel.startPage"));
    setupPanel(startPagePanel, 6);
    var rbFirstPage = startPagePanel.add("radiobutton", undefined, getLabel("radio.firstPage"));
    var rbCurrentPage = startPagePanel.add("radiobutton", undefined,
        getLabel("radio.currentPage", { name: currentPage ? currentPage.name : "-" }));
    rbCurrentPage.helpTip = getLabel("tooltip.currentPage");
    rbCurrentPage.enabled = (currentPage !== null);
    rbFirstPage.value = true;

    /**
     * 開始ページに合わせて、ページ数の行を書き換える
     * @returns {void}
     */
    function updatePageCountText() {
        pageCountText.text = rbCurrentPage.value ? currentPageInfo : firstPageInfo;
    }
    rbFirstPage.onClick = updatePageCountText;
    rbCurrentPage.onClick = updatePageCountText;
    placeDialog.addEventListener("show", updatePageCountText);

    var placementPanel = leftColumn.add("panel", undefined, getLabel("panel.placement"));
    setupPanel(placementPanel, 6);
    var rbCenter = placementPanel.add("radiobutton", undefined, getLabel("radio.center"));
    var rbFitPage = placementPanel.add("radiobutton", undefined, getLabel("radio.fitPage"));
    rbFitPage.helpTip = getLabel("tooltip.fitPage");
    rbCenter.value = true;

    var cropPanel = columnsGroup.add("panel", undefined, getLabel("panel.crop"));
    setupPanel(cropPanel, 6);
    var cropRadios = [];
    for (var i = 0; i < cropChoices.length; i++) {
        cropRadios.push(cropPanel.add("radiobutton", undefined, getLabel(cropChoices[i].labelKey)));
    }
    if (cropRadios.length > 0) cropRadios[findCurrentCropIndex(cropChoices)].value = true;

    /* ボタン行 / Button row */
    var buttonRow = addButtonRow(placeDialog);
    /* キャンセルは name: "cancel" の既定動作（クリック・ESC で閉じる）に任せる / Cancel relies on the built-in behavior of name: "cancel" */
    var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
    var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
    alignRightOnlyButtonRow(buttonRow);

    var placeSettings = null;
    btnOK.onClick = function () {
        var cropValue = cropChoices.length > 0 ? cropChoices[0].cropValue : undefined;
        for (var j = 0; j < cropRadios.length; j++) {
            if (cropRadios[j].value) cropValue = cropChoices[j].cropValue;
        }
        placeSettings = {
            startPageIndex: (rbCurrentPage.value && currentPage) ? currentPage.documentOffset : 0,
            cropValue: cropValue,
            fitToPage: rbFitPage.value
        };
        placeDialog.close(1);
    };

    addVersionFooter(placeDialog);
    placeDialog.show();
    return placeSettings;
}

/**
 * 配置中のページ番号を出す小さな進捗ウィンドウを作る
 * @returns {Window} 進捗ウィンドウ（.statusText に文言）
 */
function createProgressWindow() {
    var progressWindow = new Window("palette", getLabel("dialog.title"));
    setupWindow(progressWindow);
    progressWindow.statusText = progressWindow.add("statictext", undefined, getLabel("progress.statusWithTotal", { page: 1, total: 1 }));
    progressWindow.statusText.preferredSize.width = PROGRESS_TEXT_WIDTH;
    progressWindow.show();
    return progressWindow;
}

/**
 * 進捗ウィンドウの文言を書き換えて描き直す
 * @param {Window|null} progressWindow - createProgressWindow() の戻り値
 * @param {number} pdfPageNumber - 配置中の PDF のページ番号
 * @param {number} pdfPageCount - PDF のページ数（読めなければ 0）
 * @returns {void}
 */
function updateProgressWindow(progressWindow, pdfPageNumber, pdfPageCount) {
    if (!progressWindow) return;
    /* 最後のページの次は終わりを確かめるための配置なので、表示を変えない / the page after the last only checks for the end */
    if (pdfPageCount > 0 && pdfPageNumber === pdfPageCount + 1) return;
    /* それより先はファイルから読んだページ数の読み違いなので、全体の数を出さない / beyond that the count was misread: drop the total */
    progressWindow.statusText.text = (pdfPageCount >= pdfPageNumber)
        ? getLabel("progress.statusWithTotal", { page: pdfPageNumber, total: pdfPageCount })
        : getLabel("progress.status", { page: pdfPageNumber });
    progressWindow.update();
}

// =========================================
// PDF のページ数 / PDF page count
// =========================================
/* ファイルを直接読んでページ数を出す（ai-scripts の SlideCollage から移植）。読めない形式（PDF 1.5 以降の相互参照ストリームなど）では 0。
   ページ数は表示と進捗にだけ使い、配置をどこで止めるかは InDesign が置いたページ番号で決める
   Reads the page count from the file itself (ported from SlideCollage in ai-scripts); 0 when the format cannot be read.
   It is used only for display and progress; where placing stops is decided by the page numbers InDesign places */

/* 相互参照表（xref）をたどるときに1回で読む量（バイト）と、たどる区画の上限
   Bytes read per lookup while following the cross-reference table, and the section limit */
var PDF_TAIL_READ_BYTES = 2048;
var PDF_OBJECT_READ_BYTES = 4096;
var PDF_LARGE_OBJECT_READ_BYTES = 262144;
var PDF_XREF_SECTION_LIMIT = 32;

/**
 * ファイルをバイナリで開いて読み、閉じて元のエンコーディングに戻す
 * @param {File} sourceFile - ファイル
 * @param {Function} readFile - 開いたファイルを読む関数。戻り値をそのまま返す
 * @returns {number} readFile の戻り値。開けないとき・読み取り中に例外が出たときは 0
 */
function readBinaryFile(sourceFile, readFile) {
    var previousEncoding = sourceFile.encoding;
    sourceFile.encoding = "BINARY";
    if (!sourceFile.open("r")) {
        sourceFile.encoding = previousEncoding;
        return 0;
    }
    try {
        return readFile();
    } catch (e) {
        return 0; /* 壊れた表などは呼び出し側の予備の読み方に任せる / leave broken files to the caller's fallback */
    } finally {
        sourceFile.close();
        sourceFile.encoding = previousEncoding;
    }
}

/**
 * PDF / AI ファイルの総ページ数を返す。まず末尾の相互参照表から速く読み、読めなければ中身を先頭から探す
 * @param {File} sourceFile - ファイル
 * @returns {number} ページ数。読めなければ 0
 */
function readPageCountFromFile(sourceFile) {
    var pageCount = readPageCountFromXref(sourceFile);
    if (!(pageCount > 0)) pageCount = readPageCountFromLinearized(sourceFile);
    return (pageCount > 0) ? pageCount : scanPageCountFromFile(sourceFile);
}

/**
 * 先頭の Linearized 辞書（Web 表示用に最適化した PDF）からページ数（/N）を読む。
 * 最適化のあとに追記保存されたファイルはページ数が変わっていることがあるので、/L（ファイルの長さ）が一致するときだけ使う
 * @param {File} sourceFile - ファイル
 * @returns {number} ページ数。読めなければ 0
 */
function readPageCountFromLinearized(sourceFile) {
    return readBinaryFile(sourceFile, function () {
        var headText = sourceFile.read(PDF_OBJECT_READ_BYTES);
        var dictMatch = /\/Linearized[^>]*/.exec(headText);
        if (!dictMatch) return 0;
        var lengthMatch = /\/L\s+(\d+)/.exec(dictMatch[0]);
        var pagesMatch = /\/N\s+(\d+)/.exec(dictMatch[0]);
        if (!lengthMatch || !pagesMatch || parseInt(lengthMatch[1], 10) !== sourceFile.length) return 0;
        return parseInt(pagesMatch[1], 10);
    });
}

/**
 * 末尾の相互参照表（xref）から、カタログ → ページツリーの /Count をたどってページ数を読む。
 * 必要な箇所だけ読むので、大きなファイルでも速い。相互参照ストリーム（PDF 1.5 以降の圧縮形式）は読めない
 * @param {File} sourceFile - ファイル
 * @returns {number} ページ数。読めなければ 0
 */
function readPageCountFromXref(sourceFile) {
    var subsections = []; /* 新しい区画から順の { start, count, entriesPos } / newest sections first */

    /**
     * 指定した位置から読む
     * @param {number} position - 先頭からの位置（バイト）
     * @param {number} byteCount - 読む量（バイト）
     * @returns {string} 読んだ文字列
     */
    function readBytesAt(position, byteCount) {
        sourceFile.seek(position, 0);
        return sourceFile.read(byteCount);
    }

    /**
     * 相互参照表の1区画を読み、小区画を subsections に足す
     * @param {number} position - 「xref」の位置
     * @returns {{root: number, prev: number}|null} trailer の /Root と /Prev（無ければ -1）。表でなければ null
     */
    function readXrefSection(position) {
        var headerText = readBytesAt(position, 16);
        if (!/^\s*xref/.test(headerText)) return null;
        var cursor = position + headerText.indexOf("xref") + 4;
        while (true) {
            var chunkText = readBytesAt(cursor, 64);
            if (/^\s*trailer/.test(chunkText)) {
                var trailerText = readBytesAt(cursor, PDF_OBJECT_READ_BYTES);
                var rootMatch = /\/Root\s+(\d+)\s+\d+\s+R/.exec(trailerText);
                var prevMatch = /\/Prev\s+(\d+)/.exec(trailerText);
                return { root: rootMatch ? parseInt(rootMatch[1], 10) : -1, prev: prevMatch ? parseInt(prevMatch[1], 10) : -1 };
            }
            var subsectionMatch = /^\s*(\d+)\s+(\d+)[ \t]*(?:\r\n|\r|\n)/.exec(chunkText);
            if (!subsectionMatch) return null;
            var entriesPos = cursor + subsectionMatch[0].length;
            var entryCount = parseInt(subsectionMatch[2], 10);
            subsections.push({ start: parseInt(subsectionMatch[1], 10), count: entryCount, entriesPos: entriesPos });
            cursor = entriesPos + entryCount * 20; /* 1項目は20バイト固定 / each entry is 20 bytes */
        }
    }

    /**
     * オブジェクト番号から、オブジェクトの本文を読む（endobj まで）
     * @param {number} objectNumber - オブジェクト番号
     * @returns {string|null} 本文。見つからなければ null
     */
    function readObjectText(objectNumber) {
        for (var i = 0; i < subsections.length; i++) {
            var subsection = subsections[i];
            if (objectNumber < subsection.start || objectNumber >= subsection.start + subsection.count) continue;
            var entryMatch = /^(\d{10}) (\d{5}) ([nf])/.exec(readBytesAt(subsection.entriesPos + (objectNumber - subsection.start) * 20, 20));
            if (!entryMatch || entryMatch[3] !== "n") return null;
            var objectOffset = parseInt(entryMatch[1], 10);
            var objectText = readBytesAt(objectOffset, PDF_OBJECT_READ_BYTES);
            /* 子の一覧（/Kids）が長いと収まらないので、endobj が無ければ大きく読み直す / reread larger when /Kids overflows */
            if (objectText.indexOf("endobj") < 0) objectText = readBytesAt(objectOffset, PDF_LARGE_OBJECT_READ_BYTES);
            if (!new RegExp("^\\s*" + objectNumber + "\\s+\\d+\\s+obj").test(objectText)) return null;
            var endIndex = objectText.indexOf("endobj");
            return (endIndex >= 0) ? objectText.substring(0, endIndex) : null;
        }
        return null;
    }

    return readBinaryFile(sourceFile, function () {
        var tailText = readBytesAt(Math.max(0, sourceFile.length - PDF_TAIL_READ_BYTES), PDF_TAIL_READ_BYTES);
        var startxrefMatch = /startxref\s+(\d+)/.exec(tailText.substring(Math.max(0, tailText.lastIndexOf("startxref"))));
        if (!startxrefMatch) return 0;

        /* 追記保存された区画は /Prev で前へたどる / follow /Prev through incremental updates */
        var xrefPos = parseInt(startxrefMatch[1], 10);
        var rootNumber = -1;
        var visitedPositions = {};
        for (var i = 0; i < PDF_XREF_SECTION_LIMIT && xrefPos >= 0 && !visitedPositions[xrefPos]; i++) {
            visitedPositions[xrefPos] = true;
            var trailerInfo = readXrefSection(xrefPos);
            if (!trailerInfo) return 0;
            if (rootNumber < 0) rootNumber = trailerInfo.root;
            xrefPos = trailerInfo.prev;
        }
        if (rootNumber < 0) return 0;

        var catalogText = readObjectText(rootNumber);
        var pagesMatch = catalogText ? /\/Pages\s+(\d+)\s+\d+\s+R/.exec(catalogText) : null;
        if (!pagesMatch) return 0;
        var pagesText = readObjectText(parseInt(pagesMatch[1], 10));
        var countMatch = pagesText ? /\/Count\s+(\d+)/.exec(pagesText) : null;
        return countMatch ? parseInt(countMatch[1], 10) : 0;
    });
}

/**
 * PDF / AI ファイルの中身を先頭から読んで総ページ数を推定する（相互参照表から読めなかったときの予備。大きなファイルでは遅い）
 * @param {File} sourceFile - ファイル
 * @returns {number} ページ数。読めなければ 0
 */
function scanPageCountFromFile(sourceFile) {
    var countPattern = /<<\/Count\s(\d+)/;
    var linearizedPattern = /<<\/Linearized\s.+\/N\s(\d+)\/T\s.+>>/;
    var pagePatterns = [/<<\/Type\/Page\/Parent/, /\/Type\s\/Page\s/, /\/StructParents\s\d+.*\/Type\/Page>>/];
    var pagesTreePattern = /\/Type\/Pages/;
    var pagesCountPattern = /\/Count\s(\d+)/;

    var pageCount = 0;
    var countedPages = 0;
    if (!sourceFile.open("r")) return 0;
    try {
        while (!sourceFile.eof) {
            var line = sourceFile.readln();
            if (countPattern.test(line) || linearizedPattern.test(line)) {
                pageCount = Number(RegExp.$1);
                break;
            }
            for (var i = 0; i < pagePatterns.length; i++) {
                if (pagePatterns[i].test(line)) { countedPages++; break; }
            }
            if (pagesTreePattern.test(line)) {
                line = sourceFile.readln();
                if (pagesCountPattern.test(line)) countedPages = Math.max(countedPages, Number(RegExp.$1));
            }
        }
    } catch (e) {
        return 0; /* 読めないファイルはページ数不明として扱う / treat unreadable files as unknown */
    } finally {
        sourceFile.close();
    }
    if (countedPages > 0) pageCount = countedPages;
    return (pageCount > 0) ? pageCount : 0;
}

// =========================================
// 配置 / Placement
// =========================================

/**
 * ドキュメントの最後に、最後のページと同じ親ページでページを1つ足す
 * @param {Document} targetDocument - 対象のドキュメント
 * @returns {Page} 足したページ
 */
function addPageAtEnd(targetDocument) {
    var lastPage = targetDocument.pages.lastItem();
    var lastMaster = lastPage.appliedMaster;
    var addedPage = targetDocument.pages.add(LocationOptions.AFTER, lastPage);
    /* 最後のページが［なし］なら足したページも［なし］にそろえる / Match [None] as well, not just a named parent */
    addedPage.appliedMaster = lastMaster ? lastMaster : NothingEnum.NOTHING;
    return addedPage;
}

/**
 * 配置した PDF のページ番号を読む
 * @param {Graphic} placedGraphic - 配置した PDF
 * @returns {number} ページ番号。読めなければ -1
 */
function getPlacedPdfPageNumber(placedGraphic) {
    try {
        return placedGraphic.pdfAttributes.pageNumber;
    } catch (e) {
        return -1;
    }
}

/**
 * 配置した PDF のフレームを、ページの中央に置く（fitToPage ならページに収まる大きさにしてから）
 * @param {Rectangle} placedFrame - PDF を入れたフレーム
 * @param {Page} targetPage - 置き先のページ
 * @param {boolean} fitToPage - 縦横比を保ってページに合わせるなら true
 * @returns {void}
 */
function positionPlacedFrame(placedFrame, targetPage, fitToPage) {
    var pageBounds = targetPage.bounds; /* [上, 左, 下, 右] / [top, left, bottom, right] */
    if (fitToPage) {
        /* フレームをページの大きさにし、中身を縦横比を保って収めて中央へ。最後にフレームを中身に合わせる
           Frame to page size, fit the content proportionally and center it, then shrink the frame to the content */
        placedFrame.geometricBounds = pageBounds;
        placedFrame.fit(FitOptions.PROPORTIONALLY);
        placedFrame.fit(FitOptions.CENTER_CONTENT);
        placedFrame.fit(FitOptions.FRAME_TO_CONTENT);
        return;
    }
    var frameBounds = placedFrame.geometricBounds;
    var deltaX = (pageBounds[1] + pageBounds[3]) / 2 - (frameBounds[1] + frameBounds[3]) / 2;
    var deltaY = (pageBounds[0] + pageBounds[2]) / 2 - (frameBounds[0] + frameBounds[2]) / 2;
    placedFrame.move(undefined, [deltaX, deltaY]);
}

/**
 * PDF の1ページ目から順に、ドキュメントの1ページに1つずつ配置する。ページが足りなければ最後に足す
 * @param {Document} targetDocument - 配置先のドキュメント
 * @param {File} pdfFile - 配置する PDF
 * @param {{startPageIndex: number, fitToPage: boolean}} placeSettings - ダイアログの設定
 * @param {Layer} placeLayer - 配置先のレイヤー
 * @param {Window|null} progressWindow - 進捗ウィンドウ
 * @param {number} pdfPageCount - ファイルから読んだ PDF のページ数（進捗の表示だけに使う。読めなければ 0）
 * @returns {{placedCount: number, addedPageCount: number, errorMessage: string}} 結果
 */
function placePdfPages(targetDocument, pdfFile, placeSettings, placeLayer, progressWindow, pdfPageCount) {
    var placeResult = { placedCount: 0, addedPageCount: 0, errorMessage: "" };
    /* 座標はスプレッド基準で測る（ページ基準だと見開きの右ページで原点が変わる）/ Measure from the spread origin */
    var viewPrefs = targetDocument.viewPreferences;
    var savedRulerOrigin = viewPrefs.rulerOrigin;
    viewPrefs.rulerOrigin = RulerOrigin.SPREAD_ORIGIN;
    try {
        for (var pdfPageNumber = 1; pdfPageNumber <= PDF_PAGE_LIMIT; pdfPageNumber++) {
            updateProgressWindow(progressWindow, pdfPageNumber, pdfPageCount);
            var pageIndex = placeSettings.startPageIndex + pdfPageNumber - 1;
            var isAddedPage = false;
            if (pageIndex >= targetDocument.pages.length) {
                addPageAtEnd(targetDocument);
                isAddedPage = true;
            }
            var targetPage = targetDocument.pages[pageIndex];
            var pageBounds = targetPage.bounds;

            app.pdfPlacePreferences.pageNumber = pdfPageNumber;
            var placedGraphic = targetPage.place(pdfFile, [pageBounds[1], pageBounds[0]], placeLayer, false)[0];

            /* 最後のページを過ぎると、InDesign は頼んだのと別のページを置く。そこで終わり
               Past the last page InDesign places a page other than the one asked for: that is the end */
            if (pdfPageNumber > 1 && getPlacedPdfPageNumber(placedGraphic) !== pdfPageNumber) {
                placedGraphic.parent.remove();
                if (isAddedPage) targetPage.remove();
                break;
            }

            positionPlacedFrame(placedGraphic.parent, targetPage, placeSettings.fitToPage);
            placeResult.placedCount++;
            if (isAddedPage) placeResult.addedPageCount++;
        }
    } catch (e) {
        placeResult.errorMessage = e.message;
    } finally {
        viewPrefs.rulerOrigin = savedRulerOrigin;
    }
    return placeResult;
}

// =========================================
// 実行 / Run
// =========================================

/**
 * PDF を選び、オプションを決めて、1ページずつ配置する
 * @returns {void}
 */
function main() {
    if (app.documents.length === 0) {
        alert(getLabel("alert.noDocument"));
        return;
    }
    var targetDocument = app.activeDocument;

    var placeLayer = targetDocument.activeLayer;
    if (placeLayer.locked || !placeLayer.visible) {
        alert(getLabel("alert.layerUnavailable", { name: placeLayer.name }));
        return;
    }

    var pdfFile = choosePdfFile();
    if (!pdfFile) return;

    var pdfPageCount = readPageCountFromFile(pdfFile);
    var placeSettings = showPlaceOptionsDialog(pdfFile, pdfPageCount, targetDocument.pages.length,
        getActiveDocumentPage(), getAvailableCropChoices());
    if (!placeSettings) return;

    /* トリミングは InDesign の［配置］の設定にも残す（次の配置の既定になる）。ページ番号だけ元に戻す
       The crop stays in InDesign's place preferences as the next default; only the page number is restored */
    var pdfPlacePrefs = app.pdfPlacePreferences;
    var savedPageNumber = pdfPlacePrefs.pageNumber;
    if (placeSettings.cropValue !== undefined) pdfPlacePrefs.pdfCrop = placeSettings.cropValue;

    var progressWindow = createProgressWindow();
    var placeResult = null;
    try {
        /* 一括で取り消せるよう doScript で包む / Wrap in doScript so one undo removes everything */
        app.doScript(function () {
            placeResult = placePdfPages(targetDocument, pdfFile, placeSettings, placeLayer, progressWindow, pdfPageCount);
        }, ScriptLanguage.JAVASCRIPT, undefined, UndoModes.ENTIRE_SCRIPT, getLabel("undo.placePdf"));
    } finally {
        progressWindow.close();
        pdfPlacePrefs.pageNumber = savedPageNumber;
    }

    if (placeResult && placeResult.errorMessage) {
        alert(getLabel("alert.placeFailed", { count: placeResult.placedCount, message: placeResult.errorMessage }));
    }
}

main();

})();
