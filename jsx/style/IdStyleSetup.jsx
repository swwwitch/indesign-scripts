#target indesign
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("InDesign") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "InDesign向けのスクリプトです" : "This script is for InDesign");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.indesign.IdStyleSetup
Meta-Default-language=ja
Name=段落スタイル・文字スタイルを一括登録
Name[en]=Register paragraph and character styles in bulk
Author=Masahiro Takano (@swwwitch)
Target-App=InDesign
Version=1.5.7
Release-Date=2026-05-03
Tags=style,スタイル
X-com.swwwitch-Script-Name=IdStyleSetup
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdStyleSetup.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdStyleSetup.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nfe87ec253780
X-com.swwwitch-Source-URL=https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdStyleSetup.jsx
Description-BEGIN
[ja]
段落スタイル・文字スタイルとそのグループ、継承関係、正規表現スタイル（説明付き）までを一括で登録します。フォントは base-font（全体）・base-heading（見出し系）・base-text（本文系）で一括変更できます。
スタイル名は HTML（h1 / p）と Word 対応（Heading 1 / Normal）から選べ、既定では既存の同名スタイルには手を触れません。
[en]
Registers paragraph and character styles together with their groups, inheritance and GREP styles (with comments) in one pass. Fonts can be changed in one place through base-font (everything), base-heading (headings) or base-text (body text).
Style names can follow either HTML (h1 / p) or Word (Heading 1 / Normal), and existing same-named styles are left untouched by default.
Description-END
SCRIPTMETA-END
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
    "Version": "1.5.7",
    "Author": "Masahiro Takano (@swwwitch)",
    "Release-Date": "2026-05-03",
    "Name": "段落スタイル・文字スタイルを一括登録",
    "X-com.swwwitch-Script-Name": "IdStyleSetup",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdStyleSetup.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdStyleSetup.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nfe87ec253780",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdStyleSetup.jsx"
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

(function () {
    if (!IS_TARGET_APP) return;

    // =========================================
    // ユーザー設定 / User settings
    // =========================================

    /* 同名スタイルが既にある場合の挙動 / Behavior when a same-named style already exists.
       true:  既存スタイルを置き換える。本スクリプトが設定する全属性を再適用し、GREP は消してから付け直す
              / Replace the existing style: re-apply every attribute this script sets and rebuild its GREP rules
       false: 既存スタイルには触れず、新規作成したスタイルにだけ属性を適用する
              / Leave existing styles untouched and apply attributes only to newly created ones
       本スクリプトが扱わない属性（フォント・サイズなど）はリセットしません。スタイル実体も削除しないため、
       適用済みテキストとの関連は保たれます。
       / Attributes this script does not set are left alone, and no style object is deleted,
         so text keeps its style association. */
    var OVERWRITE_EXISTING_STYLES = false;

    /* ［Word 対応］を選んだときのスタイル名 / Style names used when the "Word" scheme is chosen.
       キーは HTML 側の名前。ここに無いスタイル（p.caption、link、グループ内のスタイルなど）は
       どちらの体系でも同じ名前のままです /
       Keys are the HTML names; styles not listed here (p.caption, link, grouped styles, …)
       keep the same name in both schemes.
       Word の「見出し1〜5」「標準」「リスト段落」「強調太字」「強調斜体」に対応する名前なので、
       Word 原稿を配置するときにスタイルのマッピングが不要になります /
       These match Word's Heading 1–5, Normal, List Paragraph, Strong and Emphasis, so placing a
       Word manuscript needs no style mapping. */
    var WORD_STYLE_NAMES = {
        "h1":          "Heading 1",
        "h2":          "Heading 2",
        "h3":          "Heading 3",
        "h4":          "Heading 4",
        "h5":          "Heading 5",
        "h6":          "Heading 6",
        "p":           "Normal",
        "ul-li":       "List Paragraph",
        "ol-li":       "List Number",
        "strong-bold": "Strong",
        "em-italic":   "Emphasis"
    };

    // =========================================
    // レイアウト設定 / Layout settings
    // =========================================

    /* 進捗バーの幅と高さ（px）/ Width and height of the progress bar (px) */
    var PROGRESS_BAR_WIDTH  = 320;
    var PROGRESS_BAR_HEIGHT = 12;

    /* ラジオボタンの下に添えるスタイル名の見本の字下げ（px）/ Indent of the sample style names under each radio button (px) */
    var SCHEME_SAMPLE_INDENT = 18;

    /* ダイアログの不透明度 / Dialog opacity */
    var DIALOG_OPACITY = 0.98;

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
            title: { ja: "スタイル一括登録", en: "Register Styles" }
        },
        panel: {
            styleNames: { ja: "スタイル名", en: "Style names" }
        },
        scheme: {
            html: { ja: "HTML", en: "HTML" },
            word: { ja: "Word 対応", en: "Word" }
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok:     { ja: "OK", en: "OK" }
        },
        tooltip: {
            schemeHtml: {
                ja: "h1〜h6、p、ul-li など、HTML の要素名に合わせたスタイル名で登録します。",
                en: "Registers styles named after HTML elements (h1–h6, p, ul-li, …)."
            },
            schemeWord: {
                ja: "Word の「見出し1〜5」「標準」「リスト段落」に対応するスタイル名で登録します。Word 原稿を配置するときにスタイルのマッピングが不要になります。",
                en: "Registers styles matching Word's Heading 1–5, Normal and List Paragraph, so placing a Word manuscript needs no style mapping."
            }
        },
        progress: {
            title:   { ja: "スタイル一括登録", en: "Register Styles" },
            styles:  { ja: "スタイルとグループを作成中…", en: "Creating styles and groups…" },
            attrs:   { ja: "属性を適用中…", en: "Applying attributes…" },
            grep:    { ja: "正規表現スタイルを設定中…", en: "Setting GREP styles…" },
            reorder: { ja: "並び替え中…", en: "Reordering…" }
        },
        alert: {
            noDocument: { ja: "ドキュメントを開いてから実行してください。", en: "Please open a document before running." }
        },
        undo: {
            registerStyles: { ja: "スタイル一括登録", en: "Register Styles" }
        }
    };

    // =========================================
    // スタイル名の体系 / Style name schemes
    // =========================================

    /* 選べるスタイル名の体系 / Selectable style-name schemes */
    var STYLE_NAME_SCHEMES = {
        html: {},                /* 読み替えなし。キーがそのままスタイル名 / No mapping: the keys are the style names */
        word: WORD_STYLE_NAMES
    };

    /* 選択中の体系のスタイル名マップ。ダイアログの結果で差し替える /
       Style-name map of the selected scheme; replaced with the dialog's result */
    var activeStyleNameMap = STYLE_NAME_SCHEMES.html;

    /**
     * HTML 側の名前を、選択中の体系でのスタイル名に読み替える
     * ※ 読み替えの対象はグループに入れていないスタイルだけ。グループ内のスタイル
     *   （base-font、td-left、toc-h1、lang-US など）はどちらの体系でも名前を変えません /
     *   Only root-level styles are renamed; grouped styles (base-font, td-left, toc-h1, lang-US, …)
     *   keep the same name in both schemes.
     * @param {string} htmlStyleName HTML 側のスタイル名（例: "h1"）
     * @returns {string} 選択中の体系でのスタイル名。対応が無ければ引数をそのまま返す
     */
    function styleName(htmlStyleName) {
        var mappedName = activeStyleNameMap[htmlStyleName];
        return (typeof mappedName === "string") ? mappedName : htmlStyleName;
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /* ラジオボタンの下に出す見本に使う代表スタイル / Representative styles shown under each radio button */
    var SCHEME_SAMPLE_KEYS = ["h1", "p", "ul-li", "strong-bold"];

    /**
     * ラジオボタンの下に添える、代表スタイル名の見本を作る
     * @param {object} styleNameMap 体系のスタイル名マップ
     * @returns {string} 「 / 」区切りのスタイル名
     */
    function buildSchemeSample(styleNameMap) {
        var sampleNames = [];
        for (var sampleIndex = 0; sampleIndex < SCHEME_SAMPLE_KEYS.length; sampleIndex++) {
            var sampleKey = SCHEME_SAMPLE_KEYS[sampleIndex];
            var mappedName = styleNameMap[sampleKey];
            sampleNames.push((typeof mappedName === "string") ? mappedName : sampleKey);
        }
        return sampleNames.join(" / ");
    }

    /**
     * スタイル名の体系を選ぶダイアログを表示する
     * @returns {object|null} 選んだ体系のスタイル名マップ。キャンセルした場合は null
     */
    function showStyleSchemeDialog() {
        var dialog = new Window("dialog", getLabel("dialog.title"));
        dialog.opacity = DIALOG_OPACITY;
        setupWindow(dialog);

        var schemePanel = dialog.add("panel", undefined, getLabel("panel.styleNames"));
        setupPanel(schemePanel);

        /* ラジオは同じ親の直下どうしでしか排他にならないため、2つとも panel の直下に置く /
           Radio buttons are exclusive only among siblings, so both go directly under the panel */
        var rdoHtml = schemePanel.add("radiobutton", undefined, getLabel("scheme.html"));
        rdoHtml.helpTip = getLabel("tooltip.schemeHtml");
        var htmlSample = schemePanel.add("statictext", undefined, buildSchemeSample(STYLE_NAME_SCHEMES.html));
        htmlSample.indent = SCHEME_SAMPLE_INDENT;

        var rdoWord = schemePanel.add("radiobutton", undefined, getLabel("scheme.word"));
        rdoWord.helpTip = getLabel("tooltip.schemeWord");
        var wordSample = schemePanel.add("statictext", undefined, buildSchemeSample(STYLE_NAME_SCHEMES.word));
        wordSample.indent = SCHEME_SAMPLE_INDENT;

        rdoHtml.value = true;

        /* ボタン行（キャンセル → OK）/ Button row (Cancel, then OK) */
        var buttonRow = addButtonRow(dialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        addVersionFooter(dialog);
        if (dialog.show() !== 1) return null;
        return rdoWord.value ? STYLE_NAME_SCHEMES.word : STYLE_NAME_SCHEMES.html;
    }

    // =========================================
    // プログレスバー / Progress bar
    // =========================================

    /**
     * 進捗表示用のパレットを作る
     * @param {number} totalSteps 全体のステップ数
     * @returns {object} 更新と終了を行うオブジェクト
     */
    function createProgressWindow(totalSteps) {
        var progressWindow = new Window("palette", getLabel("progress.title"));
        setupWindow(progressWindow, 10);

        var progressMessage = progressWindow.add("statictext", undefined, "");
        progressMessage.preferredSize.width = PROGRESS_BAR_WIDTH;

        var progressBar = progressWindow.add("progressbar", undefined, 0, totalSteps);
        progressBar.preferredSize.width = PROGRESS_BAR_WIDTH;
        progressBar.preferredSize.height = PROGRESS_BAR_HEIGHT;

        progressWindow.show();

        return {
            step: function (message) {
                progressBar.value += 1;
                progressMessage.text = message;
                progressWindow.update();
            },
            close: function () {
                progressWindow.close();
            }
        };
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * スタイルとグループを作成し、属性・GREP・並び順をまとめて適用する
     * @returns {void}
     */
    function main() {
        var doc = app.activeDocument;

        // =========================================
        // スタイル名定義 / Style name definitions
        // =========================================

        /* グループに入れないスタイルは styleName() を通す。選んだ体系に応じて
           HTML 名（h1 / p / …）と Word 名（Heading 1 / Normal / …）を切り替える /
           Root-level style names go through styleName(), which switches between the HTML names
           (h1 / p / …) and the Word names (Heading 1 / Normal / …) depending on the chosen scheme. */
        var paragraphStyleNames = [
            styleName("h1"), styleName("h2"), styleName("h3"), styleName("h4"), styleName("h5"), styleName("h6"),
            styleName("ul-li"), styleName("ol-li"),
            styleName("p"), styleName("p.caption"), styleName("p.code"), styleName("p.img"), styleName("p.table")
        ];

        var characterStyleNames = [
            styleName("strong-bold"), styleName("em-italic"),
            styleName("link"), styleName("code-normal"), styleName("code-strong"), styleName("highlighter")
        ];

        var paragraphStyleGroupNames = [
            "basestyle", "table", "toc", "book"
        ];

        var paragraphStylesInGroups = [
            { group: "basestyle", styles: ["base-font", "base-heading", "base-text", "base-table", "base-toc"] },
            { group: "table", styles: ["td-left", "td-justify", "td-justify-all", "td-center", "td-right", "td-left ul-li", "th-left", "th-center", "th-center-W"] },
            { group: "toc", styles: ["toc-title", "toc-h1", "toc-h2", "toc-h3"] },
            { group: "book", styles: ["page-number", "running-head", "thumb-index"] }
        ];

        var characterStyleGroupNames = [
            "table", "auto-apply"
        ];

        var characterStylesInGroups = [
            { group: "table", styles: ["td-bold"] },
            { group: "auto-apply", styles: ["no-break", "lang-US", "inline-graphic", "li-label", "li-bullet", "li-num"] }
        ];

        // =========================================
        // スタイル／グループ作成（既存ならスキップ） / Ensure styles & groups (skip if exists)
        // =========================================

        /* 今回のスクリプト実行で新規作成したスタイルを記録（属性適用の対象判定に使う）/
           コンテナ（doc またはグループ）ごとに区別するため container.id + styleName を複合キーにする /
           Record styles created during this run (used by attribute guards).
           Keyed by container.id + styleName so same-named styles in different groups don't collide. */
        var paragraphStyleKeysCreatedThisRun = {};
        var characterStyleKeysCreatedThisRun = {};

        /**
         * スタイルの所在を表す一意なキーを作る
         * @param {object} styleContainer スタイルのコンテナ
         * @param {string} styleName スタイル名
         * @returns {string} 識別キー
         */
        function styleContainerKey(styleContainer, styleName) {
            return styleContainer.id + "\t" + styleName;
        }

        /**
         * 段落スタイルグループを取得する（なければ作成）
         * @param {Document} doc 対象ドキュメント
         * @param {string} groupName グループ名
         * @returns {ParagraphStyleGroup} スタイルグループ
         */
        function ensureParagraphStyleGroup(doc, groupName) {
            var styleGroup = doc.paragraphStyleGroups.itemByName(groupName);
            if (!styleGroup.isValid) {
                styleGroup = doc.paragraphStyleGroups.add({ name: groupName });
            }
            return styleGroup;
        }

        /**
         * 文字スタイルグループを取得する（なければ作成）
         * @param {Document} doc 対象ドキュメント
         * @param {string} groupName グループ名
         * @returns {CharacterStyleGroup} スタイルグループ
         */
        function ensureCharacterStyleGroup(doc, groupName) {
            var styleGroup = doc.characterStyleGroups.itemByName(groupName);
            if (!styleGroup.isValid) {
                styleGroup = doc.characterStyleGroups.add({ name: groupName });
            }
            return styleGroup;
        }

        /**
         * 段落スタイルを取得する（なければ作成）
         * @param {object} styleContainer スタイルのコンテナ
         * @param {string} styleName スタイル名
         * @returns {ParagraphStyle} 段落スタイル
         */
        function ensureParagraphStyle(styleContainer, styleName) {
            var paragraphStyle = styleContainer.paragraphStyles.itemByName(styleName);
            if (!paragraphStyle.isValid) {
                paragraphStyle = styleContainer.paragraphStyles.add({ name: styleName });
                paragraphStyleKeysCreatedThisRun[styleContainerKey(styleContainer, styleName)] = true;
            }
            return paragraphStyle;
        }

        /**
         * 文字スタイルを取得する（なければ作成）
         * @param {object} styleContainer スタイルのコンテナ
         * @param {string} styleName スタイル名
         * @returns {CharacterStyle} 文字スタイル
         */
        function ensureCharacterStyle(styleContainer, styleName) {
            var characterStyle = styleContainer.characterStyles.itemByName(styleName);
            if (!characterStyle.isValid) {
                characterStyle = styleContainer.characterStyles.add({ name: styleName });
                characterStyleKeysCreatedThisRun[styleContainerKey(styleContainer, styleName)] = true;
            }
            return characterStyle;
        }

        /**
         * その段落スタイルへ属性を適用してよいかを判定する
         * @param {object} styleContainer スタイルのコンテナ
         * @param {string} styleName スタイル名
         * @returns {boolean} 適用してよければ true
         */
        function shouldApplyAttributesToParagraphStyle(styleContainer, styleName) {
            return OVERWRITE_EXISTING_STYLES ||
                paragraphStyleKeysCreatedThisRun[styleContainerKey(styleContainer, styleName)] === true;
        }

        /**
         * その文字スタイルへ属性を適用してよいかを判定する
         * @param {object} styleContainer スタイルのコンテナ
         * @param {string} styleName スタイル名
         * @returns {boolean} 適用してよければ true
         */
        function shouldApplyAttributesToCharacterStyle(styleContainer, styleName) {
            return OVERWRITE_EXISTING_STYLES ||
                characterStyleKeysCreatedThisRun[styleContainerKey(styleContainer, styleName)] === true;
        }

        // =========================================
        // 個別スタイルの属性適用 / Style-specific property settings
        // =========================================
        // ※ 属性・basedOn とも既存スタイルへの適用は OVERWRITE_EXISTING_STYLES 次第（shouldApplyAttributesTo* がガード）/
        //   Both attributes and basedOn are applied to existing styles only when OVERWRITE_EXISTING_STYLES is on
        //   (guarded by shouldApplyAttributesTo*).

        /**
         * 基準スタイルへ共通の組版設定を適用する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyBaseGroupStyleSettings(doc) {
            var baseGroup = doc.paragraphStyleGroups.itemByName("basestyle");
            if (!baseGroup.isValid) return;

            if (shouldApplyAttributesToParagraphStyle(baseGroup, "base-text")) {
                var baseTextStyle = baseGroup.paragraphStyles.itemByName("base-text");
                if (baseTextStyle.isValid) {
                    setKerningMethodByNames(baseTextStyle, KERNING_METHOD_MOJIKUMI_NAMES);
                    baseTextStyle.justification = Justification.LEFT_JUSTIFIED;
                    baseTextStyle.keepLinesTogether = true;
                    baseTextStyle.keepAllLinesTogether = true;
                    baseTextStyle.hyphenation = false;
                }
            }

            if (shouldApplyAttributesToParagraphStyle(baseGroup, "base-heading")) {
                var headingStyle = baseGroup.paragraphStyles.itemByName("base-heading");
                if (headingStyle.isValid) {
                    setKerningMethodByNames(headingStyle, KERNING_METHOD_METRICS_NAMES);
                    headingStyle.justification = Justification.LEFT_ALIGN;
                    headingStyle.keepWithNext = 2;
                    headingStyle.keepLinesTogether = true;
                    headingStyle.keepAllLinesTogether = true;
                    headingStyle.hyphenation = false;
                }
            }

            if (shouldApplyAttributesToParagraphStyle(baseGroup, "base-toc")) {
                var tocStyle = baseGroup.paragraphStyles.itemByName("base-toc");
                if (tocStyle.isValid) {
                    tocStyle.justification = Justification.LEFT_ALIGN;
                    tocStyle.keepWithNext = 2;
                    tocStyle.keepLinesTogether = true;
                    tocStyle.keepAllLinesTogether = true;
                    tocStyle.hyphenation = false;
                }
            }
        }

        /**
         * 基準スタイルの継承関係（basedOn）を設定する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyBaseStyleBasedOn(doc) {
            var baseGroup = doc.paragraphStyleGroups.itemByName("basestyle");
            if (!baseGroup.isValid) return;
            var baseStyle = baseGroup.paragraphStyles.itemByName("base-font");
            if (!baseStyle.isValid) return;

            // base-font はすべての段落スタイルの親。見出し系は base-heading、本文系は base-text を経由する /
            // base-font is the root of every paragraph style; headings go through base-heading, body text through base-text
            // base-text → base-font（本文・リスト・表セル・目次項目の親）/ (parent of body, lists, table cells, TOC entries)
            var baseTextStyle = baseGroup.paragraphStyles.itemByName("base-text");
            if (baseTextStyle.isValid &&
                shouldApplyAttributesToParagraphStyle(baseGroup, "base-text")) {
                baseTextStyle.basedOn = baseStyle;
            }

            // base-heading → base-font（h1〜h6 と目次タイトルの親）/ (parent of h1–h6 and the TOC title)
            var headingStyle = baseGroup.paragraphStyles.itemByName("base-heading");
            if (headingStyle.isValid &&
                shouldApplyAttributesToParagraphStyle(baseGroup, "base-heading")) {
                headingStyle.basedOn = baseStyle;
            }

            // base-toc → base-text（目次項目 toc-h1〜toc-h3 の親）/ (parent of TOC entries toc-h1–toc-h3)
            var tocBaseStyle = baseGroup.paragraphStyles.itemByName("base-toc");
            if (tocBaseStyle.isValid && baseTextStyle.isValid &&
                shouldApplyAttributesToParagraphStyle(baseGroup, "base-toc")) {
                tocBaseStyle.basedOn = baseTextStyle;
            }

            // book グループ（ノンブル・柱・ツメ）→ base-font / book group (folio, running head, thumb index) → base-font
            var bookGroup = doc.paragraphStyleGroups.itemByName("book");
            if (bookGroup.isValid) {
                var bookStyleNames = ["page-number", "running-head", "thumb-index"];
                for (var bookIndex = 0; bookIndex < bookStyleNames.length; bookIndex++) {
                    if (!shouldApplyAttributesToParagraphStyle(bookGroup, bookStyleNames[bookIndex])) continue;
                    var bookStyle = bookGroup.paragraphStyles.itemByName(bookStyleNames[bookIndex]);
                    if (bookStyle.isValid) bookStyle.basedOn = baseStyle;
                }
            }

            // p / ul-li / ol-li / p.caption / p.code / p.img → base-text
            if (baseTextStyle.isValid) {
                var basedOnBaseStyleNames = [styleName("p"), styleName("ul-li"), styleName("ol-li"), styleName("p.caption"),
                                             styleName("p.code"), styleName("p.img")];
                for (var basedOnIndex = 0; basedOnIndex < basedOnBaseStyleNames.length; basedOnIndex++) {
                    var basedOnStyleName = basedOnBaseStyleNames[basedOnIndex];
                    if (!shouldApplyAttributesToParagraphStyle(doc, basedOnStyleName)) continue;
                    var basedOnTargetStyle = doc.paragraphStyles.itemByName(basedOnStyleName);
                    if (basedOnTargetStyle.isValid) basedOnTargetStyle.basedOn = baseTextStyle;
                }
            }

            // p.table → p
            var bodyParagraphStyle = doc.paragraphStyles.itemByName(styleName("p"));
            if (bodyParagraphStyle.isValid &&
                shouldApplyAttributesToParagraphStyle(doc, styleName("p.table"))) {
                var tableParagraphStyle = doc.paragraphStyles.itemByName(styleName("p.table"));
                if (tableParagraphStyle.isValid) tableParagraphStyle.basedOn = bodyParagraphStyle;
            }

            // h1〜h6 → base-heading
            if (headingStyle.isValid) {
                var headingBasedOnNames = [styleName("h1"), styleName("h2"), styleName("h3"),
                                           styleName("h4"), styleName("h5"), styleName("h6")];
                for (var headingBasedOnIndex = 0; headingBasedOnIndex < headingBasedOnNames.length; headingBasedOnIndex++) {
                    var headingBasedOnName = headingBasedOnNames[headingBasedOnIndex];
                    if (!shouldApplyAttributesToParagraphStyle(doc, headingBasedOnName)) continue;
                    var headingTargetStyle = doc.paragraphStyles.itemByName(headingBasedOnName);
                    if (headingTargetStyle.isValid) headingTargetStyle.basedOn = headingStyle;
                }
            }
        }

        /**
         * 段落スタイルの「次のスタイル」を設定する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyNextStyleSettings(doc) {
            var bodyParagraphStyle = doc.paragraphStyles.itemByName(styleName("p"));
            if (!bodyParagraphStyle.isValid) return;
            var nextStyleTargetNames = [styleName("h1"), styleName("h2"), styleName("h3"), styleName("h4"),
                                        styleName("h5"), styleName("h6"), styleName("p.caption")];
            for (var nextStyleIndex = 0; nextStyleIndex < nextStyleTargetNames.length; nextStyleIndex++) {
                var nextStyleTargetName = nextStyleTargetNames[nextStyleIndex];
                if (!shouldApplyAttributesToParagraphStyle(doc, nextStyleTargetName)) continue;
                var nextStyleTargetStyle = doc.paragraphStyles.itemByName(nextStyleTargetName);
                if (nextStyleTargetStyle.isValid) nextStyleTargetStyle.nextStyle = bodyParagraphStyle;
            }
        }

        /**
         * 段落の分離禁止に関する設定を適用する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyKeepTogetherSettings(doc) {
            var keepWithPreviousStyleNames = [styleName("ul-li"), styleName("p.caption")];
            for (var keepWithPreviousIndex = 0; keepWithPreviousIndex < keepWithPreviousStyleNames.length; keepWithPreviousIndex++) {
                var keepWithPreviousName = keepWithPreviousStyleNames[keepWithPreviousIndex];
                if (!shouldApplyAttributesToParagraphStyle(doc, keepWithPreviousName)) continue;
                var keepWithPreviousStyle = doc.paragraphStyles.itemByName(keepWithPreviousName);
                if (keepWithPreviousStyle.isValid) {
                    keepWithPreviousStyle.keepWithPrevious = true;
                }
            }

            // p は分離禁止オプションをすべて OFF（base-text からの継承も含めて打ち消す）/
            // p turns off all keep options (also overriding what is inherited from base-text)
            if (shouldApplyAttributesToParagraphStyle(doc, styleName("p"))) {
                var bodyKeepStyle = doc.paragraphStyles.itemByName(styleName("p"));
                if (bodyKeepStyle.isValid) {
                    bodyKeepStyle.keepLinesTogether = false;
                    bodyKeepStyle.keepAllLinesTogether = false;
                    bodyKeepStyle.keepWithNext = 0;
                    bodyKeepStyle.keepWithPrevious = false;
                }
            }
        }

        /**
         * 画像用段落スタイルの設定を適用する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyImageParagraphSettings(doc) {
            if (!shouldApplyAttributesToParagraphStyle(doc, styleName("p.img"))) return;
            var imageParagraphStyle = doc.paragraphStyles.itemByName(styleName("p.img"));
            if (imageParagraphStyle.isValid) {
                imageParagraphStyle.justification = Justification.CENTER_ALIGN;
            }
        }

        /**
         * ノンブル用段落スタイルの設定を適用する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyPageNumberSettings(doc) {
            var bookGroup = doc.paragraphStyleGroups.itemByName("book");
            if (!bookGroup.isValid) return;
            if (!shouldApplyAttributesToParagraphStyle(bookGroup, "page-number")) return;
            var pageNumberStyle = bookGroup.paragraphStyles.itemByName("page-number");
            if (pageNumberStyle.isValid) {
                // 小口揃え / Align away from spine
                pageNumberStyle.justification = Justification.AWAY_FROM_BINDING_SIDE;
            }
        }

        /**
         * 箇条書き・番号リストの設定を適用する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyListSettings(doc) {
            if (shouldApplyAttributesToParagraphStyle(doc, styleName("ul-li"))) {
                var bulletListStyle = doc.paragraphStyles.itemByName(styleName("ul-li"));
                if (bulletListStyle.isValid) applyBulletListSettings(doc, bulletListStyle);
            }
            if (shouldApplyAttributesToParagraphStyle(doc, styleName("ol-li"))) {
                var numberedListStyle = doc.paragraphStyles.itemByName(styleName("ol-li"));
                if (numberedListStyle.isValid) {
                    numberedListStyle.bulletsAndNumberingListType = ListType.NUMBERED_LIST;
                    var numberingCharacterStyle = resolveCharacterStyle(doc, "li-num");
                    if (numberingCharacterStyle) {
                        numberedListStyle.numberingCharacterStyle = numberingCharacterStyle.style;
                    }
                }
            }
        }

        /**
         * 箇条書きの設定（記号・同じスタイル間のスペース・タブ位置）を段落スタイルへ適用する
         * @param {Document} doc 対象ドキュメント
         * @param {ParagraphStyle} bulletListStyle 対象の段落スタイル
         * @returns {void}
         */
        function applyBulletListSettings(doc, bulletListStyle) {
            bulletListStyle.bulletsAndNumberingListType = ListType.BULLET_LIST;
            var bulletCharacterStyle = resolveCharacterStyle(doc, "li-bullet");
            if (bulletCharacterStyle) {
                bulletListStyle.bulletsCharacterStyle = bulletCharacterStyle.style;
            }
            // 同じスタイルが連続する段落間のスペースを 0 に（対応バージョンのみ。
            //   プロパティ名はバージョン差があるため候補から存在するものを設定）/
            // Space between paragraphs using the same style = 0 (only on supporting versions)
            setOptionalProperty(bulletListStyle,
                ["sameParaStyleSpacing", "spaceBetweenParagraphsUsingSameStyle", "spaceBetweenParagraphs", "spaceBetweenSameParagraphStyles", "spaceBetweenSameStyleParagraphs"], 0);
            setTabStopAtFontSize(bulletListStyle);
        }

        /**
         * 段落スタイルのタブ位置を、そのスタイルの文字サイズ（1字分）に置き直す
         * ※ 文字サイズの単位（pt / Q）に左右されないよう、読み書きの間だけスクリプトの単位をポイントにする /
         *   Script units are switched to points while reading and writing, so the text-size unit (pt / Q) doesn't matter.
         * @param {ParagraphStyle} paragraphStyle 対象の段落スタイル
         * @returns {void}
         */
        function setTabStopAtFontSize(paragraphStyle) {
            var savedMeasurementUnit = app.scriptPreferences.measurementUnit;
            app.scriptPreferences.measurementUnit = MeasurementUnits.POINTS;
            try {
                for (var tabStopIndex = paragraphStyle.tabStops.length - 1; tabStopIndex >= 0; tabStopIndex--) {
                    paragraphStyle.tabStops[tabStopIndex].remove();
                }
                paragraphStyle.tabStops.add({ alignment: TabStopAlignment.LEFT_ALIGN, position: paragraphStyle.pointSize });
            } finally {
                app.scriptPreferences.measurementUnit = savedMeasurementUnit;
            }
        }

        /**
         * 表のスタイル（base-table と table グループの td-* / th-*）の継承関係と属性を適用する
         * ※ 関数内で basedOn → 属性の順に処理する。td-left ul-li のタブ位置は継承後の文字サイズで決まる /
         *   Handles basedOn before attributes internally, so td-left ul-li's tab stop uses the inherited font size.
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyTableStyleSettings(doc) {
            var tableGroup = doc.paragraphStyleGroups.itemByName("table");
            var baseGroup = doc.paragraphStyleGroups.itemByName("basestyle");
            if (!tableGroup.isValid || !baseGroup.isValid) return;

            // base-table: 表共通の基本テキスト（base-text → base-table、水平・垂直比率 92%）/
            // base-table: shared text for tables (base-text → base-table, horizontal/vertical scale 92%)
            var baseTableStyle = baseGroup.paragraphStyles.itemByName("base-table");
            if (!baseTableStyle.isValid) return;
            if (shouldApplyAttributesToParagraphStyle(baseGroup, "base-table")) {
                var baseTextStyle = baseGroup.paragraphStyles.itemByName("base-text");
                if (baseTextStyle.isValid) baseTableStyle.basedOn = baseTextStyle;
                baseTableStyle.horizontalScale = 92;
                baseTableStyle.verticalScale = 92;
            }

            // 親 → 子の順に並べる（子の basedOn を張る時点で親の basedOn が確定しているように）/
            // Listed parent-first so a parent's basedOn is settled before its children point at it
            // td-left: 本文セルの基準 / base of body cells, th-left: 表内の見出しの基準 / base of header cells
            // bulletList: 箇条書き（ul-li と同じ設定＋前の段落と連動）/ bullets (same as ul-li, plus keep with previous)
            var paperSwatch = doc.swatches.itemByName("Paper");
            var tableCellDefinitions = [
                { name: "td-left", parent: "base-table", justification: Justification.LEFT_ALIGN },
                { name: "td-justify", parent: "td-left", justification: Justification.LEFT_JUSTIFIED },
                { name: "td-justify-all", parent: "td-left", justification: Justification.FULLY_JUSTIFIED },
                { name: "td-center", parent: "td-left", justification: Justification.CENTER_ALIGN },
                { name: "td-right", parent: "td-left", justification: Justification.RIGHT_ALIGN },
                { name: "td-left ul-li", parent: "td-left", bulletList: true },
                { name: "th-left", parent: "base-table", justification: Justification.LEFT_ALIGN },
                { name: "th-center", parent: "th-left", justification: Justification.CENTER_ALIGN },
                { name: "th-center-W", parent: "th-left", justification: Justification.CENTER_ALIGN, fillColor: paperSwatch }
            ];
            for (var cellIndex = 0; cellIndex < tableCellDefinitions.length; cellIndex++) {
                var cellDefinition = tableCellDefinitions[cellIndex];
                if (!shouldApplyAttributesToParagraphStyle(tableGroup, cellDefinition.name)) continue;
                var cellStyle = tableGroup.paragraphStyles.itemByName(cellDefinition.name);
                if (!cellStyle.isValid) continue;
                var cellParentStyle = (cellDefinition.parent === "base-table")
                    ? baseTableStyle
                    : tableGroup.paragraphStyles.itemByName(cellDefinition.parent);
                if (cellParentStyle.isValid) cellStyle.basedOn = cellParentStyle;
                if (cellDefinition.justification) cellStyle.justification = cellDefinition.justification;
                if (cellDefinition.fillColor && cellDefinition.fillColor.isValid) {
                    cellStyle.fillColor = cellDefinition.fillColor;
                }
                if (cellDefinition.bulletList) {
                    applyBulletListSettings(doc, cellStyle);
                    cellStyle.keepWithPrevious = true;
                }
            }
        }

        /**
         * 目次見出しスタイルの継承関係を設定する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyTocSubheadingBasedOn(doc) {
            var tocGroup = doc.paragraphStyleGroups.itemByName("toc");
            if (!tocGroup.isValid) return;
            var baseGroup = doc.paragraphStyleGroups.itemByName("basestyle");
            if (!baseGroup.isValid) return;

            // toc-title は見出し系（base-heading）、toc-h1〜toc-h3 は本文系（base-toc → base-text）/
            // toc-title follows the headings (base-heading); toc-h1–toc-h3 follow body text (base-toc → base-text)
            var tocParentByName = {
                "toc-title": baseGroup.paragraphStyles.itemByName("base-heading"),
                "toc-h1": baseGroup.paragraphStyles.itemByName("base-toc"),
                "toc-h2": baseGroup.paragraphStyles.itemByName("base-toc"),
                "toc-h3": baseGroup.paragraphStyles.itemByName("base-toc")
            };
            for (var tocSubheadingName in tocParentByName) {
                var tocParentStyle = tocParentByName[tocSubheadingName];
                if (!tocParentStyle.isValid) continue;
                if (!shouldApplyAttributesToParagraphStyle(tocGroup, tocSubheadingName)) continue;
                var tocSubheadingStyle = tocGroup.paragraphStyles.itemByName(tocSubheadingName);
                if (tocSubheadingStyle.isValid) tocSubheadingStyle.basedOn = tocParentStyle;
            }
        }

        /**
         * 目次末端スタイルの個別設定を適用する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyTocLeafOverrides(doc) {
            var tocGroup = doc.paragraphStyleGroups.itemByName("toc");
            if (!tocGroup.isValid) return;
            if (!shouldApplyAttributesToParagraphStyle(tocGroup, "toc-h3")) return;
            var tocH3Style = tocGroup.paragraphStyles.itemByName("toc-h3");
            if (tocH3Style.isValid) {
                tocH3Style.keepWithNext = 0;
            }
        }

        /**
         * 環境によって有無が変わるプロパティを安全に設定する
         * @param {object} targetObject 設定先のオブジェクト
         * @param {Array<string>} candidateNames 試すプロパティ名
         * @param {*} value 設定する値
         * @returns {string|null} 設定できたプロパティ名。どれも無ければ null
         */
        function setOptionalProperty(targetObject, candidateNames, value) {
            var availableProperties = targetObject.reflect.properties;
            for (var candidateIndex = 0; candidateIndex < candidateNames.length; candidateIndex++) {
                var candidateName = candidateNames[candidateIndex];
                for (var propertyIndex = 0; propertyIndex < availableProperties.length; propertyIndex++) {
                    if (String(availableProperties[propertyIndex].name) === candidateName) {
                        targetObject[candidateName] = value;
                        return candidateName;
                    }
                }
            }
            return null;
        }

        /**
         * 名前から文字スタイルを取得する（ルート → characterStyleGroupNames の各グループの順に探す）
         * @param {Document} doc 対象ドキュメント
         * @param {string} styleName 文字スタイル名
         * @returns {object|null} { style: 文字スタイル, container: 所属コンテナ }。見つからない場合は null
         */
        function resolveCharacterStyle(doc, styleName) {
            var rootStyle = doc.characterStyles.itemByName(styleName);
            if (rootStyle.isValid) return { style: rootStyle, container: doc };
            for (var groupNameIndex = 0; groupNameIndex < characterStyleGroupNames.length; groupNameIndex++) {
                var characterGroup = doc.characterStyleGroups.itemByName(characterStyleGroupNames[groupNameIndex]);
                if (!characterGroup.isValid) continue;
                var groupedStyle = characterGroup.characterStyles.itemByName(styleName);
                if (groupedStyle.isValid) return { style: groupedStyle, container: characterGroup };
            }
            return null;
        }

        /**
         * インライングラフィック用の前後アキを設定する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyInlineGraphicSpacing(doc) {
            var resolved = resolveCharacterStyle(doc, "inline-graphic");
            if (!resolved) return;
            if (!shouldApplyAttributesToCharacterStyle(resolved.container, "inline-graphic")) return;
            resolved.style.leadingAki = 0.25;
            resolved.style.trailingAki = 0.25;
        }

        /**
         * リンク用文字スタイルの設定を適用する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyLinkSettings(doc) {
            var resolved = resolveCharacterStyle(doc, styleName("link"));
            if (!resolved) return;
            if (!shouldApplyAttributesToCharacterStyle(resolved.container, styleName("link"))) return;
            resolved.style.underline = false;
        }

        /**
         * 分割禁止の文字スタイル設定を適用する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyNoBreakSettings(doc) {
            var resolved = resolveCharacterStyle(doc, "no-break");
            if (!resolved) return;
            if (!shouldApplyAttributesToCharacterStyle(resolved.container, "no-break")) return;
            resolved.style.noBreak = true;
        }

        /**
         * 文字スタイルの継承関係（basedOn）を設定する
         * @param {Document} doc 対象ドキュメント
         * @param {string} targetStyleName 対象のスタイル名
         * @param {string} parentStyleName 継承元のスタイル名
         * @returns {void}
         */
        function applyCharacterStyleBasedOn(doc, targetStyleName, parentStyleName) {
            var target = resolveCharacterStyle(doc, targetStyleName);
            var parent = resolveCharacterStyle(doc, parentStyleName);
            if (!target || !parent) return;
            if (!shouldApplyAttributesToCharacterStyle(target.container, targetStyleName)) return;
            target.style.basedOn = parent.style;
        }

        /**
         * 候補名から言語設定を解決する
         * @param {Array<string>} languageNames 言語名の候補
         * @returns {Language|null} 言語。見つからない場合は null
         */
        function resolveLanguageByNames(languageNames) {
            for (var languageNameIndex = 0; languageNameIndex < languageNames.length; languageNameIndex++) {
                var languageEntry = app.languagesWithVendors.itemByName(languageNames[languageNameIndex]);
                if (languageEntry.isValid) return languageEntry;
            }
            return null;
        }

        var ENGLISH_USA_LANGUAGE_NAMES = ["English: USA", "英語：米国"];
        var NO_LANGUAGE_NAMES = ["[No Language]", "[言語なし]", "[なし]"];

        /* カーニング方式は UI 言語で表示名が変わるため候補を順に試す /
           Kerning method names are localized, so try the candidates in order */
        var KERNING_METHOD_MOJIKUMI_NAMES = ["和文等幅", "Japanese Mojikumi"];
        var KERNING_METHOD_METRICS_NAMES  = ["メトリクス", "Metrics"];

        /**
         * 候補名からカーニング方式を設定する
         * @param {ParagraphStyle} paragraphStyle 対象の段落スタイル
         * @param {Array<string>} kerningMethodNames カーニング方式名の候補
         * @returns {boolean} 設定できたら true
         */
        function setKerningMethodByNames(paragraphStyle, kerningMethodNames) {
            for (var kerningMethodIndex = 0; kerningMethodIndex < kerningMethodNames.length; kerningMethodIndex++) {
                try {
                    paragraphStyle.kerningMethod = kerningMethodNames[kerningMethodIndex];
                    return true;
                } catch (e) {
                    // この環境には無い表示名。次の候補を試す / Not available in this locale; try the next candidate
                }
            }
            return false;
        }

        /**
         * lang-US スタイルに英語（米国）を設定する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyLangUSLanguageSetting(doc) {
            var resolved = resolveCharacterStyle(doc, "lang-US");
            if (!resolved) return;
            if (!shouldApplyAttributesToCharacterStyle(resolved.container, "lang-US")) return;
            var englishLanguage = resolveLanguageByNames(ENGLISH_USA_LANGUAGE_NAMES);
            if (englishLanguage) resolved.style.appliedLanguage = englishLanguage;
        }

        /**
         * コード用文字スタイルの言語設定を適用する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyCodeNormalLanguageSetting(doc) {
            var resolved = resolveCharacterStyle(doc, styleName("code-normal"));
            if (!resolved) return;
            if (!shouldApplyAttributesToCharacterStyle(resolved.container, styleName("code-normal"))) return;
            var noLanguage = resolveLanguageByNames(NO_LANGUAGE_NAMES);
            if (noLanguage) resolved.style.appliedLanguage = noLanguage;
            resolved.style.ligatures = false;
        }

        /**
         * コード用段落スタイルの設定を適用する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyCodeParagraphSettings(doc) {
            if (!shouldApplyAttributesToParagraphStyle(doc, styleName("p.code"))) return;
            var codeParagraphStyle = doc.paragraphStyles.itemByName(styleName("p.code"));
            if (!codeParagraphStyle.isValid) return;
            var noLanguage = resolveLanguageByNames(NO_LANGUAGE_NAMES);
            if (noLanguage) codeParagraphStyle.appliedLanguage = noLanguage;
            codeParagraphStyle.ligatures = false;
            codeParagraphStyle.justification = Justification.LEFT_ALIGN;
            codeParagraphStyle.hyphenation = false;
        }

        /**
         * すべてのスタイル属性の適用処理をまとめて実行する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyAllStyleAttributes(doc) {
            // 先に継承関係（basedOn）を確定させてから属性を適用する。逆順だと、親と同値の代入が
            //   override として残らず、後から張った basedOn の継承値で打ち消されることがある
            //   （例: p の分離禁止 OFF が base-text の ON に戻る）/
            // Set inheritance (basedOn) first, then attributes: assigning a value equal to the parent's
            //   may not register as an override, so a basedOn applied afterwards can undo it
            //   (e.g. p's keep options going back to base-text's ON).
            // ※ applyTableStyleSettings は関数内で basedOn → 属性の順になっているため、この並びのままでよい /
            //   applyTableStyleSettings already does basedOn → attributes internally, so it stays put.
            applyBaseStyleBasedOn(doc);
            applyTocSubheadingBasedOn(doc);
            applyCharacterStyleBasedOn(doc, styleName("highlighter"), styleName("strong-bold"));
            applyCharacterStyleBasedOn(doc, styleName("code-strong"), styleName("code-normal"));
            applyCharacterStyleBasedOn(doc, "li-label", styleName("strong-bold"));
            applyCharacterStyleBasedOn(doc, "td-bold", styleName("strong-bold"));

            applyBaseGroupStyleSettings(doc);
            applyNextStyleSettings(doc);
            applyKeepTogetherSettings(doc);
            applyListSettings(doc);
            applyImageParagraphSettings(doc);
            applyPageNumberSettings(doc);
            applyTableStyleSettings(doc);
            applyTocLeafOverrides(doc);
            applyInlineGraphicSpacing(doc);
            applyLinkSettings(doc);
            applyNoBreakSettings(doc);
            applyLangUSLanguageSetting(doc);
            applyCodeNormalLanguageSetting(doc);
            applyCodeParagraphSettings(doc);
        }

        // =========================================
        // 正規表現スタイル（ネスト GREP） / Nested GREP styles
        // =========================================

        /**
         * 見出し・本文・リスト・表セルに正規表現スタイルを設定する
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function applyNestedGrepStyleSettings(doc) {
            // group: 段落スタイルの所属グループ名（null はルート）/ owning group name (null = root)
            // 割り当て / Assignment:
            //   strong-bold    … base-heading（h1〜h6・toc-title へ継承）、th-left（th-center・th-center-W へ継承）
            //   lang-US        … base-heading、p、ul-li、ol-li
            //   no-break       … p、ul-li、ol-li
            //   inline-graphic … p、ul-li、ol-li、base-table、th-left
            //   li-label       … ul-li のみ
            //   p.table は p を、td-* は base-table を継承する（own GREP を持たないので継承される）。
            //   th-left は太字を持つので base-table の継承が切れ、アンカーも直接持たせる /
            //   p.table inherits from p, td-* from base-table (they have no own GREP, so the rules carry over).
            //   th-left carries its own bold rule, which cuts off base-table's, so it also gets the anchor directly.
            // 独自の GREP を1つでも持つと InDesign は GREP の継承を切る（own リストが継承分を置き換える）ため、
            //   GREP を持つスタイルには必要なものをすべて直接設定する。継承は切れているので二重にはならない /
            //   Once a style has any own GREP, InDesign stops inheriting (the own list replaces the inherited one),
            //   so every style that carries GREP gets all of its rules directly. No duplication, since inheritance is off.
            //   ※ 手動で GREP を足すと UI が継承分を own へコピーしてから追加するので継承が残って見えるが、
            //     スクリプトの nestedGrepStyles.add() はコピーしないため継承が切れる /
            //   NOTE: manual add copies inherited rules into the own list first (so they appear to persist), but
            //     scripted add() does not copy them, so inheritance is severed.
            //   li-label は最後に置き、重なる範囲で優先させる / li-label is last so it wins on overlapping ranges.
            var GREP_BOLD = "(?#太字)(.+)";
            var GREP_LANG_US = "(?#欧文)[\\u\\l]";
            var GREP_NO_BREAK = "(?#行末分離禁止)..[。」』？！…]?$";
            var GREP_INLINE_GRAPHIC = "(?#アンカー)~a";
            var GREP_LI_LABEL = "(?#ラベル)^.+?(?=：)";
            var nestedGrepRules = [
                { group: "basestyle", paragraph: "base-heading", character: styleName("strong-bold"), expression: GREP_BOLD },
                { group: "basestyle", paragraph: "base-heading", character: "lang-US", expression: GREP_LANG_US },
                { group: null, paragraph: styleName("p"), character: "lang-US", expression: GREP_LANG_US },
                { group: null, paragraph: styleName("p"), character: "no-break", expression: GREP_NO_BREAK },
                { group: null, paragraph: styleName("p"), character: "inline-graphic", expression: GREP_INLINE_GRAPHIC },
                { group: null, paragraph: styleName("ul-li"), character: "lang-US", expression: GREP_LANG_US },
                { group: null, paragraph: styleName("ul-li"), character: "no-break", expression: GREP_NO_BREAK },
                { group: null, paragraph: styleName("ul-li"), character: "inline-graphic", expression: GREP_INLINE_GRAPHIC },
                { group: null, paragraph: styleName("ul-li"), character: "li-label", expression: GREP_LI_LABEL },
                { group: null, paragraph: styleName("ol-li"), character: "lang-US", expression: GREP_LANG_US },
                { group: null, paragraph: styleName("ol-li"), character: "no-break", expression: GREP_NO_BREAK },
                { group: null, paragraph: styleName("ol-li"), character: "inline-graphic", expression: GREP_INLINE_GRAPHIC },
                { group: "basestyle", paragraph: "base-table", character: "inline-graphic", expression: GREP_INLINE_GRAPHIC },
                { group: "table", paragraph: "th-left", character: styleName("strong-bold"), expression: GREP_BOLD },
                { group: "table", paragraph: "th-left", character: "inline-graphic", expression: GREP_INLINE_GRAPHIC }
            ];

            // 置き換えモード（OVERWRITE_EXISTING_STYLES）では、各対象スタイルの既存 GREP を
            //   一度だけ全削除してから付け直す（同じ実行内で重複削除しないよう id で記録）/
            //   In replace mode, clear each target style's existing GREP once before re-adding.
            var grepClearedStyleIds = {};

            for (var grepRuleIndex = 0; grepRuleIndex < nestedGrepRules.length; grepRuleIndex++) {
                var grepRuleDefinition = nestedGrepRules[grepRuleIndex];
                // 段落スタイルのコンテナを解決（グループ指定があればそのグループ、無ければ doc）/
                // Resolve the paragraph style container (group if specified, otherwise doc)
                var paragraphContainer = grepRuleDefinition.group
                    ? doc.paragraphStyleGroups.itemByName(grepRuleDefinition.group)
                    : doc;
                if (!paragraphContainer.isValid) continue;
                if (!shouldApplyAttributesToParagraphStyle(paragraphContainer, grepRuleDefinition.paragraph)) continue;
                var targetParagraphStyle = paragraphContainer.paragraphStyles.itemByName(grepRuleDefinition.paragraph);
                // 文字スタイルはルート → 各グループの順で解決 / Resolve character style across root and the style groups
                var resolvedCharacter = resolveCharacterStyle(doc, grepRuleDefinition.character);
                if (!targetParagraphStyle.isValid || !resolvedCharacter) continue;

                // 置き換えモードでは、このスタイルの既存 GREP を一度だけ全削除（末尾から削除して添字ずれ回避）/
                // In replace mode, clear this style's existing GREP once (remove from the end to avoid index shift)
                if (OVERWRITE_EXISTING_STYLES && !grepClearedStyleIds[targetParagraphStyle.id]) {
                    for (var grepClearIndex = targetParagraphStyle.nestedGrepStyles.length - 1; grepClearIndex >= 0; grepClearIndex--) {
                        targetParagraphStyle.nestedGrepStyles[grepClearIndex].remove();
                    }
                    grepClearedStyleIds[targetParagraphStyle.id] = true;
                }

                var targetCharacterStyle = resolvedCharacter.style;
                var hasSameGrepStyle = false;
                for (var nestedGrepStyleIndex = 0; nestedGrepStyleIndex < targetParagraphStyle.nestedGrepStyles.length; nestedGrepStyleIndex++) {
                    var existingGrepStyle = targetParagraphStyle.nestedGrepStyles[nestedGrepStyleIndex];
                    // 文字スタイルは名前ではなく一意な id で比較（別グループの同名スタイルと誤判定しない）/
                    // Compare applied character style by unique id, not name (avoids same-name collisions across groups)
                    var existingCharacterStyle = existingGrepStyle.appliedCharacterStyle;
                    if (existingGrepStyle.grepExpression === grepRuleDefinition.expression &&
                        existingCharacterStyle.isValid &&
                        existingCharacterStyle.id === targetCharacterStyle.id) {
                        hasSameGrepStyle = true;
                        break;
                    }
                }
                if (!hasSameGrepStyle) {
                    var newGrepStyle = targetParagraphStyle.nestedGrepStyles.add();
                    newGrepStyle.appliedCharacterStyle = targetCharacterStyle;
                    newGrepStyle.grepExpression = grepRuleDefinition.expression;
                }
            }
        }

        // =========================================
        // パネル上の並び替え / Reorder styles in the panel
        // =========================================

        /**
         * 段落スタイルの並び順を整える
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function reorderParagraphStyles(doc) {
            // ルート段落スタイルを配列順に末尾へ移動 / Move root styles to the end in array order
            for (var rootIndex = 0; rootIndex < paragraphStyleNames.length; rootIndex++) {
                var rootStyle = doc.paragraphStyles.itemByName(paragraphStyleNames[rootIndex]);
                if (rootStyle.isValid) rootStyle.move(LocationOptions.AT_END, doc);
            }
            // 段落スタイルグループを配列順に末尾へ移動 / Move groups to the end in array order
            for (var groupIndex = 0; groupIndex < paragraphStyleGroupNames.length; groupIndex++) {
                var styleGroup = doc.paragraphStyleGroups.itemByName(paragraphStyleGroupNames[groupIndex]);
                if (styleGroup.isValid) styleGroup.move(LocationOptions.AT_END, doc);
            }
            // 各グループ内の段落スタイルを配列順に末尾へ移動 / Move grouped styles to the end of each group
            for (var entryIndex = 0; entryIndex < paragraphStylesInGroups.length; entryIndex++) {
                var groupEntry = paragraphStylesInGroups[entryIndex];
                var targetGroup = doc.paragraphStyleGroups.itemByName(groupEntry.group);
                if (!targetGroup.isValid) continue;
                for (var styleNameIndex = 0; styleNameIndex < groupEntry.styles.length; styleNameIndex++) {
                    var groupedStyle = targetGroup.paragraphStyles.itemByName(groupEntry.styles[styleNameIndex]);
                    if (groupedStyle.isValid) groupedStyle.move(LocationOptions.AT_END, targetGroup);
                }
            }
        }

        /**
         * 文字スタイルの並び順を整える
         * @param {Document} doc 対象ドキュメント
         * @returns {void}
         */
        function reorderCharacterStyles(doc) {
            // ルート文字スタイルを配列順に末尾へ移動 / Move root styles to the end in array order
            for (var rootCharacterIndex = 0; rootCharacterIndex < characterStyleNames.length; rootCharacterIndex++) {
                var rootCharacter = doc.characterStyles.itemByName(characterStyleNames[rootCharacterIndex]);
                if (rootCharacter.isValid) rootCharacter.move(LocationOptions.AT_END, doc);
            }
            // 文字スタイルグループを配列順に末尾へ移動 / Move groups to the end in array order
            for (var characterGroupOrderIndex = 0; characterGroupOrderIndex < characterStyleGroupNames.length; characterGroupOrderIndex++) {
                var characterGroup = doc.characterStyleGroups.itemByName(characterStyleGroupNames[characterGroupOrderIndex]);
                if (characterGroup.isValid) characterGroup.move(LocationOptions.AT_END, doc);
            }
            // 各グループ内の文字スタイルを配列順に末尾へ移動 / Move grouped styles to the end of each group
            for (var characterEntryIndex = 0; characterEntryIndex < characterStylesInGroups.length; characterEntryIndex++) {
                var characterGroupEntry = characterStylesInGroups[characterEntryIndex];
                var targetCharacterGroup = doc.characterStyleGroups.itemByName(characterGroupEntry.group);
                if (!targetCharacterGroup.isValid) continue;
                for (var characterNameIndex = 0; characterNameIndex < characterGroupEntry.styles.length; characterNameIndex++) {
                    var groupedCharacter = targetCharacterGroup.characterStyles.itemByName(characterGroupEntry.styles[characterNameIndex]);
                    if (groupedCharacter.isValid) groupedCharacter.move(LocationOptions.AT_END, targetCharacterGroup);
                }
            }
        }

        // =========================================
        // メイン処理 / Main execution
        // =========================================

        // 処理中はプログレスバーを表示（作成→属性→GREP→並び替えの 4 段階）/
        // Show a progress bar while processing (4 phases: create → attributes → GREP → reorder)
        var progress = createProgressWindow(4);
        try {

        progress.step(getLabel("progress.styles"));

        for (var paragraphGroupIndex = 0; paragraphGroupIndex < paragraphStyleGroupNames.length; paragraphGroupIndex++) {
            ensureParagraphStyleGroup(doc, paragraphStyleGroupNames[paragraphGroupIndex]);
        }

        for (var characterGroupIndex = 0; characterGroupIndex < characterStyleGroupNames.length; characterGroupIndex++) {
            ensureCharacterStyleGroup(doc, characterStyleGroupNames[characterGroupIndex]);
        }

        for (var paragraphStyleIndex = 0; paragraphStyleIndex < paragraphStyleNames.length; paragraphStyleIndex++) {
            ensureParagraphStyle(doc, paragraphStyleNames[paragraphStyleIndex]);
        }

        for (var paragraphGroupStyleIndex = 0; paragraphGroupStyleIndex < paragraphStylesInGroups.length; paragraphGroupStyleIndex++) {
            var paragraphGroupEntry = paragraphStylesInGroups[paragraphGroupStyleIndex];
            var paragraphStyleGroup = ensureParagraphStyleGroup(doc, paragraphGroupEntry.group);
            for (var paragraphStyleNameIndex = 0; paragraphStyleNameIndex < paragraphGroupEntry.styles.length; paragraphStyleNameIndex++) {
                ensureParagraphStyle(paragraphStyleGroup, paragraphGroupEntry.styles[paragraphStyleNameIndex]);
            }
        }

        for (var characterStyleIndex = 0; characterStyleIndex < characterStyleNames.length; characterStyleIndex++) {
            ensureCharacterStyle(doc, characterStyleNames[characterStyleIndex]);
        }

        for (var characterGroupStyleIndex = 0; characterGroupStyleIndex < characterStylesInGroups.length; characterGroupStyleIndex++) {
            var characterGroupEntry = characterStylesInGroups[characterGroupStyleIndex];
            var characterStyleGroup = ensureCharacterStyleGroup(doc, characterGroupEntry.group);
            for (var characterStyleNameIndex = 0; characterStyleNameIndex < characterGroupEntry.styles.length; characterStyleNameIndex++) {
                ensureCharacterStyle(characterStyleGroup, characterGroupEntry.styles[characterStyleNameIndex]);
            }
        }

        progress.step(getLabel("progress.attrs"));
        applyAllStyleAttributes(doc);

        progress.step(getLabel("progress.grep"));
        applyNestedGrepStyleSettings(doc);

        // パネル上の並び順を配列順に揃える（既存スタイルも含む） /
        // Reorder styles in the panel (including existing ones)
        progress.step(getLabel("progress.reorder"));
        reorderParagraphStyles(doc);
        reorderCharacterStyles(doc);

        } finally {
            // 例外時もプログレスパレットを確実に閉じる / Always close the palette, even on error
            progress.close();
        }
    }

    if (app.documents.length === 0) {
        alert(getLabel("alert.noDocument"));
        return;
    }

    // スタイル名の体系をダイアログで決めてから本処理へ。キャンセルならアンドゥ単位を作らずに終える /
    // Pick the style-name scheme first; cancelling exits without creating an undo step
    var selectedStyleNameMap = showStyleSchemeDialog();
    if (!selectedStyleNameMap) return;
    activeStyleNameMap = selectedStyleNameMap;

    // 全処理を 1 つのアンドゥ単位にまとめて実行 /
    // Run everything as a single undo step
    app.doScript(main, ScriptLanguage.JAVASCRIPT, undefined,
        UndoModes.ENTIRE_SCRIPT, getLabel("undo.registerStyles"));

})();
