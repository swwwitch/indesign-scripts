#target indesign
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("InDesign") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "InDesign向けのスクリプトです" : "This script is for InDesign");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.indesign.IdPlacePdfPages
Meta-Default-language=ja
Name=PDF を1ページずつ配置
Name[en]=Place a PDF one page per page
Author=Masahiro Takano (@swwwitch)
Target-App=InDesign
Version=1.1.1
Release-Date=2026-12-12
Tags=page,ページ
X-com.swwwitch-Script-Name=IdPlacePdfPages
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdPlacePdfPages.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdPlacePdfPages.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdPlacePdfPages.jsx
Description-BEGIN
[ja]
選択した PDF の各ページを、最前面か新規のドキュメントの1ページ（または1見開き）に1つずつ配置します。ページが足りないときは、最後のページと同じ親ページでページを追加します。
[en]
Places each page of the chosen PDF on its own page (or spread) of the frontmost or a new document. When the document runs out of pages, it adds pages with the same parent page as the last one.
Description-END
SCRIPTMETA-END
*/

/*
### 注意

- PDF のページ数は、InDesign が最後のページを過ぎると別のページを置くことで見分けています（Adobe のサンプル PlaceMultipagePDF と同じ方法）。
- 配置先は作業中のレイヤーです。ロック・非表示のレイヤーには配置しません。
- 見開きページに貼り込む新規ドキュメントは、開始ページ番号を2にして、1つ目から左右そろった見開きにします。

### Notes

- The PDF's page count is found by placing pages until InDesign returns a page other than the one asked for (the same method as Adobe's PlaceMultipagePDF sample).
- Pages are placed on the active layer. A locked or hidden layer is refused.
- A new document for spreads starts at page number 2, so its first spread has both pages.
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
    "Version": "1.1.1",
    "Author": "Masahiro Takano (@swwwitch)",
    "Release-Date": "2026-12-12",
    "Name": "PDF を1ページずつ配置",
    "X-com.swwwitch-Script-Name": "IdPlacePdfPages",
    "X-com.swwwitch-Updated": "2026-12-30",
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
if (!IS_TARGET_APP) return;

// =========================================
// ユーザー設定 / User settings
// =========================================

/* 配置する PDF のページ数の上限（ページ数の判定が効かないときの止め）/ Upper limit of PDF pages to place (a stop in case the end of the PDF is not detected) */
var PDF_PAGE_LIMIT = 2000;

/* ダイアログに出す PDF の名前の最大文字数（長い名前は中ほどを「...」で省く）/ Longest PDF name shown in the dialog (longer names are shortened in the middle) */
var FILE_NAME_MAX_LENGTH = 36;

/* 進捗ウィンドウの文言の幅（px）/ Width of the progress text (px) */
var PROGRESS_TEXT_WIDTH = 220;

/* 新規ドキュメントのサイズを指定するときの初期値（mm）/ Default custom size of a new document (mm) */
var DEFAULT_PAGE_WIDTH_MM = 210;
var DEFAULT_PAGE_HEIGHT_MM = 297;

/* 指定できるページサイズの範囲（mm。InDesign の上限は 5486.4 mm）/ Allowed page size range (mm) */
var PAGE_SIZE_MIN_MM = 1;
var PAGE_SIZE_MAX_MM = 5486;

/* 綴じ方向の判定で読む PDF の行数 / Number of PDF lines scanned for the binding direction */
var BINDING_SCAN_LINE_LIMIT = 200;

/* ダイアログの数値欄の項目名の幅（px）/ Label width of the numeric fields (px) */
var SIZE_LABEL_WIDTH = 36;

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

// ステップボタン（再利用パーツ） / Stepper buttons (reusable)

// -----------------------------------------
// ステップボタンの寸法・増減量 / Stepper metrics and steps
// -----------------------------------------
var STEPPER_BUTTON_WIDTH   = 20;  /* ∧∨ボタンの幅 / button width */
var STEPPER_BUTTON_HEIGHT  = 11;  /* ∧∨ボタン1つの高さ（2つ重ねた全体の高さは22） / button height (22 for the pair) */
var STEPPER_CORNER_RADIUS  = 2;   /* 枠の角丸の半径（ScriptUIは円弧を描けないため短い線分で近似） / corner radius, approximated with segments */
var STEPPER_FIELD_SPACING  = 3;   /* 項目名と∧∨の間隔 / spacing between the label and the stepper */
var STEPPER_SIDE_MARGIN    = 3;   /* ∧∨の左に足す余白（右は入力欄に突き合わせる） / extra space left of the stepper */
var STEPPER_SHIFT_MULTIPLE = 10;  /* shift＋クリックでそろえる倍数 / Shift-click snaps to multiples of this */
var STEPPER_OPTION_STEP    = 0.1; /* option＋クリックの増減量 / Option-click step */

/* 単位の換算は UnitValue に任せる（in / ft / yd / mm / cm / m / pt / pc / px ほか、単数形・複数形も可）。
   UnitValue に無い単位だけ、ここで UnitValue の単位に読み替える（値は「1単位＝何 unit か」）。
   「p」は「1p6」（1パイカ6ポイント）の形にも使う
   Units UnitValue lacks, mapped onto UnitValue units (how many of `unit` make one) */
var STEPPER_UNIT_ALIASES = {
    "q": { unit: "mm", amount: 0.25 },    /* 級 / Q */
    "h": { unit: "mm", amount: 0.25 },    /* 歯 / H */
    "p": { unit: "pc", amount: 1 },       /* パイカ / pica */
    "ft/in": { unit: "ft", amount: 1 },   /* Illustrator の単位コード7の表示 / Illustrator unit code 7 */
    "c": { unit: "ci", amount: 1 },       /* シセロ（InDesign の表示） / ciceros as InDesign shows them */
    "ag": { unit: "in", amount: 1 / 14 }, /* アゲート / agates */
    "ap": { unit: "tpt", amount: 1 }      /* アメリカンポイント / American points */
};

// -----------------------------------------
// ステップボタンの配色 / Stepper colors
// -----------------------------------------
var STEPPER_UI_DARK           = isDarkUI();
/* UIの明るさは4段階あり、段階ごとに背景色が違う。どの段階でも背景に対する差で見せるよう、黒・白の半透明を重ねる。
   ダーク側は Illustrator 標準のスピナー（［グリッドに分割］）で実測、明るい側は最も明るい段階（背景 約0.94）から逆算
   UI brightness has four levels with different backgrounds, so colors are translucent overlays that follow the
   dialog background. Dark values are measured from Illustrator's own spinner; light values derived for the lightest level */
var STEPPER_FILL_COLOR        = STEPPER_UI_DARK ? [0, 0, 0, 0.10]  : [1, 1, 1, 0.50];  /* 地 / background */
var STEPPER_FRAME_COLOR       = STEPPER_UI_DARK ? [1, 1, 1, 0.07]  : [0, 0, 0, 0.10];  /* 枠線 / frame */
var STEPPER_PRESSED_COLOR     = STEPPER_UI_DARK ? [1, 1, 1, 0.12]  : [0, 0, 0, 0.13];  /* 押下中 / pressed */
var STEPPER_CHEVRON_COLOR     = STEPPER_UI_DARK ? [1, 1, 1, 1]     : [0, 0, 0, 0.70];  /* 山形の線 / chevron */
var STEPPER_DIM_FILL_COLOR    = STEPPER_UI_DARK ? [1, 1, 1, 0.035] : [1, 1, 1, 0.30];  /* 無効時の地 / background when disabled */
var STEPPER_DIM_FRAME_COLOR   = STEPPER_UI_DARK ? [1, 1, 1, 0.035] : [0, 0, 0, 0.05];  /* 無効時の枠線（ダークは地と同じで見せない） / frame when disabled */
var STEPPER_DIM_CHEVRON_COLOR = STEPPER_UI_DARK ? [1, 1, 1, 0.20]  : [0, 0, 0, 0.25];  /* 無効時の山形 / chevron when disabled */

// -----------------------------------------
// 数値欄を作る（外から呼ぶ関数） / Public API
// -----------------------------------------
/**
 * 「項目名・∧∨・入力欄」をひと組にした数値欄を追加する。
 * ↑↓キーでも∧∨と同じように増減する。直接入力した値も、フォーカスが外れたときに
 * 整数化・下限・上限・単位（「20 mm」の形）へそろえ、数値でなければ直前の値に戻す。
 * 四則演算（+ - * / と括弧）を入れると、確定時に計算した値にする。欄と異なる単位で入れた値は欄の単位へ換算する（mm の欄に「1 in」→「25.4 mm」）
 * @param {Group|Panel} parent - 追加先
 * @param {Object} fieldOptions - label（コロン込みの項目名）/ labelWidth / text / characters /
 *     step / min / max / integer（true で整数のみ）/ unit / onStep
 * @returns {EditText} 入力欄（項目名は .fieldLabel、∧∨は .stepperGroup で参照できる）
 */
function addSteppedField(parent, fieldOptions) {
    var fieldRowGroup = parent.add("group");
    fieldRowGroup.orientation = "row";
    fieldRowGroup.alignChildren = ["left", "center"];
    fieldRowGroup.spacing = STEPPER_FIELD_SPACING;

    var fieldLabel = fieldRowGroup.add("statictext", undefined, fieldOptions.label || "");
    if (fieldOptions.labelWidth) {
        fieldLabel.preferredSize.width = fieldOptions.labelWidth;
        fieldLabel.justify = "right";
    }

    /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
    var stepperInputGroup = fieldRowGroup.add("group");
    stepperInputGroup.orientation = "row";
    stepperInputGroup.alignChildren = ["left", "center"];
    stepperInputGroup.spacing = 0;
    stepperInputGroup.margins = 0;

    var numberInput;
    var stepperGroup = addStepper(stepperInputGroup, function () { return numberInput; }, fieldOptions);
    numberInput = stepperInputGroup.add("edittext", undefined, fieldOptions.text || "");
    numberInput.characters = fieldOptions.characters || 6;
    numberInput.fieldLabel = fieldLabel;
    numberInput.stepperGroup = stepperGroup;

    /* ↑↓キーも∧∨と同じ処理で増減する（増減量・下限・上限・単位・修飾キーをそろえる） / arrow keys share the stepper's logic */
    bindSteppedArrowKeys(numberInput, stepperGroup);

    /* 直接入力をそろえる。計算式は計算し、数値でなければ直前の値に戻す / normalize typed values; evaluate arithmetic, revert non-numbers */
    numberInput.lastValidText = numberInput.text;
    numberInput.onChange = function () {
        var value = evaluateArithmetic(numberInput.text, fieldOptions.unit);
        if (isNaN(value)) {
            numberInput.text = numberInput.lastValidText;
            return;
        }
        writeSteppedValue(numberInput, value, fieldOptions);
    };
    return numberInput;
}

/**
 * 数値欄の有効／無効を、項目名・∧∨ごとまとめて切り替える
 * @param {EditText} numberInput - addSteppedField() で作った入力欄
 * @param {boolean} isEnabled - 有効にするなら true
 * @returns {void}
 */
function setSteppedFieldEnabled(numberInput, isEnabled) {
    numberInput.enabled = isEnabled;
    numberInput.fieldLabel.enabled = isEnabled;
    numberInput.stepperGroup.enabled = isEnabled;
    /* ∧∨は自作描画なので、描き直してディム表示を切り替える / redraw the custom-drawn buttons to update the dimming */
    for (var i = 0; i < numberInput.stepperGroup.children.length; i++) {
        redrawStepperGroup(numberInput.stepperGroup.children[i]);
    }
}

/**
 * 数値欄の単位を差し替える（単位の設定やドロップダウンを切り替えたとき用）。
 * shouldConvert が true なら値を新しい単位へ換算し（10 mm → 28.35 pt）、false なら数値はそのままで単位だけ付け替える
 * @param {EditText} numberInput - addSteppedField() で作った入力欄、または bindSteppedArrowKeys() を呼んだ入力欄
 * @param {string} unit - 新しい単位（例 " pt"。単位なしは ""）
 * @param {boolean} [shouldConvert] - 値も換算するなら true
 * @returns {void}
 */
function setSteppedFieldUnit(numberInput, unit, shouldConvert) {
    var stepOptions = numberInput.stepperGroup.stepOptions;
    var oldUnit = stepOptions.unit || "";
    var value = parseFloat(numberInput.text);
    stepOptions.unit = unit;
    if (isNaN(value)) return;
    if (shouldConvert) {
        var converted = evaluateArithmetic(String(value) + oldUnit, unit);
        if (!isNaN(converted)) value = converted;
    }
    numberInput.text = formatStepperNumber(value) + unit;
    numberInput.lastValidText = numberInput.text;
}

/**
 * 入力欄の値を増減する∧∨ボタンを、隙間なく縦に積んで追加する
 * @param {Group|Panel} parent - 追加先
 * @param {Function} getNumberInput - 対象の入力欄を返す関数（入力欄を∧∨より後に作れるよう、クリック時に引く）
 * @param {Object} stepOptions - step（増減量）/ min / max / integer / unit（例 " mm"）/ onStep(numberInput)
 * @returns {Group} ∧∨をまとめた group（.stepBy(direction) で同じ増減を呼べる）
 */
function addStepper(parent, getNumberInput, stepOptions) {
    var stepperGroup = parent.add("group");
    stepperGroup.orientation = "column";
    stepperGroup.spacing = 0; /* 2つのボタンをつなげて1つの枠に見せる / join the buttons into one frame */
    stepperGroup.margins = [STEPPER_SIDE_MARGIN, 0, 0, 0]; /* 右は入力欄に突き合わせる / butt against the field on the right */
    stepperGroup.alignment = ["left", "center"];

    /**
     * 入力欄の値を増減する（shift を押しながらなら STEPPER_SHIFT_MULTIPLE の倍数へ、option なら STEPPER_OPTION_STEP ずつ。下限・上限で止める）
     * @param {number} direction - 増やすなら 1、減らすなら -1
     * @returns {void}
     */
    function stepBy(direction) {
        var numberInput = getNumberInput();
        if (!isStepperEnabledInTree(numberInput)) return; /* 入力欄か親が無効の間は動かさない */
        var value = evaluateArithmetic(numberInput.text, stepOptions.unit); /* 確定前の計算式も計算してから増減 / evaluate an uncommitted expression first */
        if (isNaN(value)) value = parseFloat(numberInput.text); /* 計算できなければ従来どおり先頭の数値 / fall back to the leading number */
        if (isNaN(value)) value = 0;
        writeSteppedValue(numberInput, computeSteppedValue(value, direction, stepOptions), stepOptions);
        if (stepOptions.onStep) stepOptions.onStep(numberInput);
    }

    /* 整数の欄では option＋クリックの0.1刻みが効かないので、説明から外す / integer fields have no 0.1 step */
    var upTooltip = stepOptions.integer ? LABELS.tooltip.stepUpInteger : LABELS.tooltip.stepUp;
    var downTooltip = stepOptions.integer ? LABELS.tooltip.stepDownInteger : LABELS.tooltip.stepDown;
    makeStepperChevronButton(stepperGroup, "up", function () { stepBy(1); }).helpTip = getLabel(upTooltip);
    makeStepperChevronButton(stepperGroup, "down", function () { stepBy(-1); }).helpTip = getLabel(downTooltip);
    stepperGroup.stepBy = stepBy; /* ↑↓キーからも同じ処理で増減できるよう公開 / shared with the arrow keys */
    stepperGroup.stepOptions = stepOptions; /* 確定時の計算で欄の単位を引けるよう公開 / lets the commit-time evaluation find the unit */
    return stepperGroup;
}

/**
 * 入力欄の↑↓キーを、∧∨と同じ処理で増減させる。ほかのキーは素通し。
 * あわせて、確定時に計算式・単位付きの値を計算して書き戻す（各スクリプトの onChange より先に呼ばれるので、onChange は計算後の値を読む）
 * @param {EditText} numberInput - 対象の入力欄
 * @param {Group} stepperGroup - addStepper() で作った∧∨
 * @returns {void}
 */
function bindSteppedArrowKeys(numberInput, stepperGroup) {
    numberInput.addEventListener("keydown", function (event) {
        if (event.keyName !== "Up" && event.keyName !== "Down") return;
        stepperGroup.stepBy(event.keyName === "Up" ? 1 : -1);
        event.preventDefault(); /* カーソル移動を止める / keep the caret from moving */
    });
    numberInput.addEventListener("change", function () {
        var fieldUnit = stepperGroup.stepOptions ? stepperGroup.stepOptions.unit : undefined;
        var value = evaluateArithmetic(numberInput.text, fieldUnit);
        if (isNaN(value)) return; /* 計算できなければ各スクリプトの処理に任せる / leave it to the script's own handler */
        /* 式か、換算で値が変わったときだけ書き戻す（ただの数値は書式を崩さない） / rewrite only expressions and converted values */
        var hasOperator = /[*\/()\u00D7\u00F7\uFF0A\uFF0F\uFF08\uFF09]|[\d.\uFF10-\uFF19][^\d.\uFF10-\uFF19]*[+\-\u2212\uFF0B\uFF0D]/.test(numberInput.text);
        if (!hasOperator && value === parseFloat(numberInput.text)) {
            /* 単位を省いて入れた数値には、欄の単位だけ付け足す（桁は丸めない） / append the field unit to a bare number */
            var trimmedText = numberInput.text.replace(/^\s+|\s+$/g, "");
            if (fieldUnit && /[\d.]$/.test(trimmedText)) numberInput.text = trimmedText + fieldUnit;
            return;
        }
        numberInput.text = formatStepperNumber(value) + (fieldUnit || "");
    });
    numberInput.stepperGroup = stepperGroup; /* setSteppedFieldUnit() から∧∨の設定を引けるようにする / lets setSteppedFieldUnit() find the options */
}

// -----------------------------------------
// 値の計算 / Value helpers
// -----------------------------------------
/**
 * 押された修飾キーに応じて、1回分増減した値を返す
 * （shift なら STEPPER_SHIFT_MULTIPLE の倍数へ、option なら STEPPER_OPTION_STEP ずつ、それ以外は step の倍数へ（1.5→2、1.5→1）。
 * 整数の欄では option を無視して step の倍数へ）
 * @param {number} value - 元の値
 * @param {number} direction - 増やすなら 1、減らすなら -1
 * @param {Object} stepOptions - step（通常の増減量。省略時は 1）/ integer
 * @returns {number} 増減した値（下限・上限は未適用）
 */
function computeSteppedValue(value, direction, stepOptions) {
    var keyState = ScriptUI.environment.keyboardState;
    if (keyState.shiftKey) return snapStepperToNextMultiple(value, STEPPER_SHIFT_MULTIPLE, direction);
    if (keyState.altKey && !stepOptions.integer) return value + direction * STEPPER_OPTION_STEP;
    return snapStepperToNextMultiple(value, stepOptions.step || 1, direction);
}

/**
 * 値を、指定した方向にある次の倍数へ移す（230→240、232→240、下げるときは 232→230、230→220）
 * @param {number} value - 元の値
 * @param {number} multiple - 倍数の単位（例 10）
 * @param {number} direction - 上げるなら 1、下げるなら -1
 * @returns {number} 移した値
 */
function snapStepperToNextMultiple(value, multiple, direction) {
    /* 0.29 / 0.01 = 28.999… のような浮動小数の誤差で同じ値に戻らないよう、商を丸めてから切り捨て・切り上げる
       round the quotient first so float error (0.29 / 0.01 = 28.999…) does not step back to the same value */
    var quotient = Math.round(value / multiple * 1e6) / 1e6;
    if (direction > 0) return Math.round((Math.floor(quotient) + 1) * multiple * 1e6) / 1e6;
    return Math.round((Math.ceil(quotient) - 1) * multiple * 1e6) / 1e6;
}

/**
 * 値を下限・上限の範囲に収める
 * @param {number} value - 数値
 * @param {Object} rangeOptions - min / max（どちらも省略可）
 * @returns {number} 範囲に収めた値
 */
function clampSteppedValue(value, rangeOptions) {
    if (rangeOptions.min !== undefined && value < rangeOptions.min) return rangeOptions.min;
    if (rangeOptions.max !== undefined && value > rangeOptions.max) return rangeOptions.max;
    return value;
}

/**
 * 入力欄の文字列を四則演算（+ - * / と括弧）として計算する。eval は使わない。
 * 数値の後ろの単位は UnitValue で欄の単位へ換算する（mm の欄に「1in」→ 25.4、「1p6」は1パイカ6ポイント）。単位のない数値は欄の単位とみなす。
 * 全角の数字・記号と × ÷ は半角に直す
 * @param {string} text - 入力欄の文字列
 * @param {string} [fieldUnit] - 欄の単位（例 " mm"。前後の空白は無視）
 * @returns {number} 欄の単位での計算結果（式として読めない・換算できない単位・0で割ったときは NaN）
 */
function evaluateArithmetic(text, fieldUnit) {
    var source = String(text)
        .replace(/[！-～]/g, function (ch) { return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0); })
        .replace(/×/g, "*")
        .replace(/÷/g, "/")
        .replace(/[−–—]/g, "-")
        .replace(/\s/g, "");
    if (source === "") return NaN;
    var fieldUnitKey = String(fieldUnit || "").replace(/^\s+|\s+$/g, "").toLowerCase();
    var fieldUnitValue = createStepperUnitValue(1, fieldUnitKey); /* 欄の単位の1単位（換算できない欄は null） / one field unit */
    var position = 0;

    /**
     * 加減算の並び（項 ± 項 …）を読む
     * @returns {number} 値（読めなければ NaN）
     */
    function readSum() {
        var total = readProduct();
        while (position < source.length && (source.charAt(position) === "+" || source.charAt(position) === "-")) {
            var operator = source.charAt(position++);
            var operand = readProduct();
            total = (operator === "+") ? total + operand : total - operand;
        }
        return total;
    }

    /**
     * 乗除算の並び（因子 × 因子 …）を読む
     * @returns {number} 値（読めなければ NaN）
     */
    function readProduct() {
        var total = readFactor();
        while (position < source.length && (source.charAt(position) === "*" || source.charAt(position) === "/")) {
            var operator = source.charAt(position++);
            var operand = readFactor();
            if (operator === "/" && operand === 0) return NaN;
            total = (operator === "*") ? total * operand : total / operand;
        }
        return total;
    }

    /**
     * 符号付きの数値（単位付きなら欄の単位へ換算）か、括弧で囲んだ式を読む
     * @returns {number} 値（読めなければ NaN）
     */
    function readFactor() {
        var ch = source.charAt(position);
        if (ch === "+" || ch === "-") {
            position++;
            var signedValue = readFactor();
            return (ch === "-") ? -signedValue : signedValue;
        }
        if (ch === "(") {
            position++;
            var innerValue = readSum();
            if (source.charAt(position) !== ")") return NaN;
            position++;
            return innerValue;
        }
        var numberMatch = /^(\d+\.?\d*|\.\d+)/.exec(source.substring(position));
        if (!numberMatch) return NaN;
        position += numberMatch[0].length;
        return readUnitSuffix(parseFloat(numberMatch[0]));
    }

    /**
     * 数値の直後の単位を読み、欄の単位へ換算する
     * @param {number} value - 単位の前の数値
     * @returns {number} 欄の単位での値（換算できない単位なら NaN）
     */
    function readUnitSuffix(value) {
        var unitMatch = /^(ft\/in|[A-Za-z]+|%|°)/i.exec(source.substring(position));
        if (!unitMatch) return value; /* 単位なしは欄の単位 / no unit means the field's unit */
        position += unitMatch[0].length;
        var unitKey = unitMatch[0].toLowerCase();
        if (unitKey === fieldUnitKey) return value;
        var typedValue = createStepperUnitValue(value, unitKey);
        if (!typedValue || !fieldUnitValue) return NaN; /* 知らない単位・単位のない欄 / unknown unit or unitless field */
        var points = typedValue.as("pt");
        /* 「1p6」＝1パイカ6ポイント / pica-point notation */
        if (unitKey === "p") {
            var pointMatch = /^(\d+\.?\d*|\.\d+)/.exec(source.substring(position));
            if (pointMatch) {
                position += pointMatch[0].length;
                points += parseFloat(pointMatch[0]);
            }
        }
        return points / fieldUnitValue.as("pt");
    }

    var result = readSum();
    if (position !== source.length || !isFinite(result)) return NaN; /* 読み残しがあれば式として不正 / leftovers mean a malformed expression */
    return result;
}

/**
 * 数値と単位から UnitValue を作る。Q・H・p は STEPPER_UNIT_ALIASES で UnitValue の単位に読み替える。
 * %（percent）は基準の長さが無いと換算できないので扱わない
 * @param {number} value - 数値
 * @param {string} unitKey - 単位（小文字。例 "mm"、"inches"、"q"）
 * @returns {UnitValue|null} UnitValue（UnitValue が知らない単位・空・% なら null）
 */
function createStepperUnitValue(value, unitKey) {
    if (unitKey === "" || unitKey === "%") return null;
    var alias = STEPPER_UNIT_ALIASES[unitKey];
    var unitValue = alias ? new UnitValue(value * alias.amount, alias.unit) : new UnitValue(value, unitKey);
    if (unitValue.type === "?" || unitValue.type === "%") return null; /* 知らない単位は例外にならず "?" になる。"percent" も除く / unknown units become "?" */
    return unitValue;
}

/**
 * 値を整数化・下限・上限でそろえ、単位を付けて入力欄に書き込む（直前の正しい値としても控える）
 * @param {EditText} numberInput - 書き込む入力欄
 * @param {number} value - 数値
 * @param {Object} valueOptions - integer / min / max / unit（どれも省略可）
 * @returns {void}
 */
function writeSteppedValue(numberInput, value, valueOptions) {
    numberInput.text = formatSteppedValue(value, valueOptions);
    numberInput.lastValidText = numberInput.text;
}

/**
 * 値を整数化・下限・上限でそろえ、丸めて単位を付けた表示用の文字列にする。
 * 整数化してから下限で止めるので、「整数・下限1」の欄に 0.4 が入っても 1 になる
 * @param {number} value - 数値
 * @param {Object} valueOptions - integer / min / max / unit（どれも省略可）
 * @returns {string} 入力欄に入れる文字列（例 "20 mm"）
 */
function formatSteppedValue(value, valueOptions) {
    if (valueOptions.integer) value = Math.round(value);
    return formatStepperNumber(clampSteppedValue(value, valueOptions)) + (valueOptions.unit || "");
}

/**
 * 小数第2位で丸めた数値を文字列で返す
 * @param {number} value - 数値
 * @returns {string} 表示用の数値文字列
 */
function formatStepperNumber(value) {
    return String(Math.round(value * 100) / 100);
}

// -----------------------------------------
// ∧∨ボタンの描画 / Drawing
// -----------------------------------------
/**
 * 山形（∧／∨）の極小ボタンを作成する。
 * 上下2つを隙間なく積んで1つの枠に見えるよう、枠線は外側の辺だけ描き（上ボタンは上側、下ボタンは下側）、
 * 継ぎ目に線は引かない
 * @param {Group|Panel} parent - 追加先
 * @param {string} direction - "up" または "down"
 * @param {Function} onClickFn - クリック時の処理
 * @returns {Group} ボタンとして使う group
 */
function makeStepperChevronButton(parent, direction, onClickFn) {
    var buttonWidth = STEPPER_BUTTON_WIDTH;
    var buttonHeight = STEPPER_BUTTON_HEIGHT;
    var isUp = (direction === "up");
    var chevronBox = parent.add("group");
    chevronBox.margins = 0;
    chevronBox.spacing = 0;
    chevronBox.preferredSize = [buttonWidth, buttonHeight];
    chevronBox.minimumSize = [buttonWidth, buttonHeight];
    chevronBox.maximumSize = [buttonWidth, buttonHeight];
    chevronBox.isPressed = false;
    chevronBox.isStepperButton = true; /* redrawSteppersIn() の目印 / marker for redrawSteppersIn() */

    chevronBox.onDraw = function () {
        var boxGraphics = chevronBox.graphics;
        /* 自作描画は自動でディムにならないため、無効なら薄い色で描く。親の無効化は子の enabled に出ないので親も見る
           Custom drawing is not dimmed automatically; the parent's state does not reach the child's enabled */
        var isDimmed = !isStepperEnabledInTree(chevronBox);

        /* 枠線の内側の地（押下中は押下色） / background inside the frame, pressed color while pressed */
        var fillColor = isDimmed ? STEPPER_DIM_FILL_COLOR : (chevronBox.isPressed ? STEPPER_PRESSED_COLOR : STEPPER_FILL_COLOR);
        boxGraphics.newPath();
        boxGraphics.rectPath(1, isUp ? 1 : 0, buttonWidth - 2, buttonHeight - 1);
        boxGraphics.fillPath(boxGraphics.newBrush(boxGraphics.BrushType.SOLID_COLOR, fillColor));

        drawStepperFrame(boxGraphics, buttonWidth, buttonHeight, isUp, isDimmed ? STEPPER_DIM_FRAME_COLOR : STEPPER_FRAME_COLOR);
        drawStepperChevron(boxGraphics, buttonWidth, buttonHeight, isUp, isDimmed ? STEPPER_DIM_CHEVRON_COLOR : STEPPER_CHEVRON_COLOR);
    };

    /**
     * 押下状態を変えて描き直す
     * @param {boolean} isPressed - 押下中なら true
     * @returns {void}
     */
    function repaint(isPressed) {
        if (chevronBox.isPressed === isPressed) return;
        chevronBox.isPressed = isPressed;
        redrawStepperGroup(chevronBox);
    }
    chevronBox.addEventListener("mousedown", function () {
        if (!isStepperEnabledInTree(chevronBox)) return;
        repaint(true);
        if (onClickFn) onClickFn();
    });
    chevronBox.addEventListener("mouseup", function () { repaint(false); });
    /* 押したまま外へ出たときも押下色を残さない / reset when the pointer leaves while pressed */
    chevronBox.addEventListener("mouseout", function () { repaint(false); });
    return chevronBox;
}

/**
 * 外側の辺だけの枠を描く（角は丸める）。継ぎ目側は開けておき、上下2つで1つの枠に見せる。
 * ScriptUI は円弧を描けないため、角丸は短い線分で近似する
 * @param {ScriptUIGraphics} boxGraphics - 描画先
 * @param {number} boxWidth - ボタンの幅
 * @param {number} boxHeight - ボタンの高さ
 * @param {boolean} isUp - 上のボタンなら true（上側に枠を描く）
 * @param {number[]} frameColor - [r, g, b, a]
 * @returns {void}
 */
function drawStepperFrame(boxGraphics, boxWidth, boxHeight, isUp, frameColor) {
    var frameLeft = 0.5;
    var frameRight = boxWidth - 0.5;
    var outerY = isUp ? 0.5 : boxHeight - 0.5;
    var seamY = isUp ? boxHeight : 0;
    var towardSeam = isUp ? 1 : -1; /* 外側の辺から継ぎ目へ向かう向き / direction from the outer edge to the seam */
    var radius = STEPPER_CORNER_RADIUS;
    var arcSteps = 4; /* 角丸1つを何本の線分で近似するか / segments per corner */
    var angle, k;

    boxGraphics.newPath();
    boxGraphics.moveTo(frameLeft, seamY);
    /* 左の角丸 / left corner */
    for (k = 0; k <= arcSteps; k++) {
        angle = (Math.PI / 2) * k / arcSteps;
        boxGraphics.lineTo(frameLeft + radius - radius * Math.cos(angle), outerY + towardSeam * (radius - radius * Math.sin(angle)));
    }
    /* 右の角丸 / right corner */
    for (k = 0; k <= arcSteps; k++) {
        angle = (Math.PI / 2) * k / arcSteps;
        boxGraphics.lineTo(frameRight - radius + radius * Math.sin(angle), outerY + towardSeam * (radius - radius * Math.cos(angle)));
    }
    boxGraphics.lineTo(frameRight, seamY);
    boxGraphics.strokePath(boxGraphics.newPen(boxGraphics.PenType.SOLID_COLOR, frameColor, 1));
}

/**
 * 山形（∧／∨）を描く。文字グリフの▲▼は上下で大きさやベースラインが揃わないため、線で描く
 * @param {ScriptUIGraphics} boxGraphics - 描画先
 * @param {number} boxWidth - ボタンの幅
 * @param {number} boxHeight - ボタンの高さ
 * @param {boolean} isUp - ∧なら true、∨なら false
 * @param {number[]} chevronColor - [r, g, b, a]
 * @returns {void}
 */
function drawStepperChevron(boxGraphics, boxWidth, boxHeight, isUp, chevronColor) {
    var centerX = boxWidth / 2;
    var centerY = isUp ? boxHeight / 2 + 0.5 : boxHeight / 2 - 0.5; /* 継ぎ目から少し離す / nudged away from the seam */
    var halfWidth = 3.6; /* 山形の半幅（高さ1.8に対して開き約127°） / half width of the chevron */
    var tipOffsetY = isUp ? -1.8 : 1.8; /* 頂点の中心からのずれ（上向きは上、下向きは下） */
    boxGraphics.newPath();
    boxGraphics.moveTo(centerX - halfWidth, centerY - tipOffsetY);
    boxGraphics.lineTo(centerX, centerY + tipOffsetY);
    boxGraphics.lineTo(centerX + halfWidth, centerY - tipOffsetY);
    boxGraphics.strokePath(boxGraphics.newPen(boxGraphics.PenType.SOLID_COLOR, chevronColor, 1.2));
}

/**
 * コントロールと、その親をたどってすべて有効かを返す（親の無効化は子の enabled に出ない）
 * @param {Object} control - 対象のコントロール
 * @returns {boolean} すべて有効なら true
 */
function isStepperEnabledInTree(control) {
    for (var node = control; node; node = node.parent) {
        if (!node.enabled) return false;
    }
    return true;
}

/**
 * コンテナ以下にある∧∨ボタンをすべて描き直す。行やパネルの enabled を切り替えたあとに呼ぶ
 * @param {Object} container - 行・グループ・パネルなど
 * @returns {void}
 */
function redrawSteppersIn(container) {
    if (!container.children) return;
    for (var i = 0; i < container.children.length; i++) {
        var child = container.children[i];
        if (child.isStepperButton) redrawStepperGroup(child);
        else redrawSteppersIn(child);
    }
}

/**
 * group の onDraw を呼び直す。group には notify() が無いため、隠して再表示して描き直させる
 * @param {Group} targetGroup - 描き直す group
 * @returns {void}
 */
function redrawStepperGroup(targetGroup) {
    targetGroup.hide();
    targetGroup.show();
}

// ステップボタン（再利用パーツ）ここまで / End of the reusable stepper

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
        pageCount: { ja: "ページ数", en: "Pages" },
        width:     { ja: "幅", en: "Width" },
        height:    { ja: "高さ", en: "Height" },
        binding:   { ja: "綴じ方向", en: "Binding" }
    },
    pageInfo: {
        count:            { ja: "{count}", en: "{count}" },
        countAddedPages:  { ja: "{count}（{added} ページ追加）", en: "{count} (adds {added} pages)" },
        countAddedSpreads: { ja: "{count}（{added} 見開き追加）", en: "{count} (adds {added} spreads)" },
        unknown:          { ja: "読み取れません（配置しながら数えます）", en: "Unknown (counted while placing)" }
    },
    panel: {
        target:      { ja: "配置先", en: "Place Into" },
        newDocument: { ja: "新規ドキュメント", en: "New Document" },
        placeUnit:   { ja: "貼り込み", en: "Place On" },
        startPage:   { ja: "開始ページ", en: "Start Page" },
        placement:   { ja: "配置", en: "Placement" },
        crop:        { ja: "トリミング", en: "Crop to" }
    },
    radio: {
        frontDocument: { ja: "最前面のドキュメント", en: "Frontmost document" },
        newDocument:   { ja: "新規ドキュメント", en: "New document" },
        sizeFromPdf:   { ja: "PDF の1ページ目に合わせる", en: "Match the first PDF page" },
        sizeCustom:    { ja: "サイズを指定", en: "Custom size" },
        leftBinding:   { ja: "左綴じ", en: "Left" },
        rightBinding:  { ja: "右綴じ", en: "Right" },
        singlePage:    { ja: "単一ページ", en: "Single pages" },
        spread:        { ja: "見開きページ", en: "Spreads" },
        firstPage:     { ja: "1ページ目", en: "First page" },
        currentPage:   { ja: "現在のページ（{name}）", en: "Current page ({name})" },
        center:        { ja: "原寸でページの中央", en: "Actual size, centered" },
        fitProportional: { ja: "ページに合わせる（縦横比保持）", en: "Fit to page (proportional)" },
        fitStretch:    { ja: "ページに合わせる（強制）", en: "Fit to page (stretch)" }
    },
    checkbox: {
        facingPages: { ja: "見開きで作成", en: "Facing pages" }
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
        currentPage: { ja: "レイアウトウィンドウに表示中のページ（見開きページでは、そのページを含む見開き）から配置します", en: "Start from the page shown in the layout window (its spread when placing on spreads)" },
        sizeFromPdf: { ja: "選んだトリミングで測った PDF の1ページ目の大きさにします（見開きページでは幅の半分を1ページに）", en: "Use the size of the first PDF page with the chosen crop (half its width per page when placing on spreads)" },
        binding:     { ja: "初期値は PDF の綴じ方向から決めます", en: "The default comes from the PDF's binding direction" },
        facingPages: { ja: "見開きページに貼り込むときは、いつも見開きで作成します", en: "Always on when placing on spreads" },
        spread:      { ja: "PDF の1ページを、見開きの左右のページにまたがって配置します", en: "Places each PDF page across both pages of a spread" },
        fitProportional: { ja: "縦横比を保ったまま、ページに収まる大きさにします", en: "Scale proportionally to fit the page" },
        fitStretch:  { ja: "縦横比を変えて、ページの大きさに合わせます", en: "Stretch to the page size, ignoring the proportions" },
        stepUp: {
            ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
            en: "Increase (Shift-click to snap to 10s, Option-click by 0.1)"
        },
        stepDown: {
            ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
            en: "Decrease (Shift-click to snap to 10s, Option-click by 0.1)"
        },
        stepUpInteger: { ja: "値を増やす（shift＋クリックで10の倍数へ）", en: "Increase (Shift-click to snap to 10s)" },
        stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" }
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
        layerUnavailable: {
            ja: "作業中のレイヤー「{name}」がロックされているか、非表示です。",
            en: "The active layer \"{name}\" is locked or hidden."
        },
        invalidSize: {
            ja: "幅と高さは {min}〜{max} mm で入力してください。",
            en: "Enter a width and height from {min} to {max} mm."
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
 * PDF の綴じ方向を判定する。先頭の BINDING_SCAN_LINE_LIMIT 行に /Direction /R2L があれば右綴じとみなす（ai-scripts の SlideCollage から移植）
 * @param {File} sourceFile - PDF
 * @returns {boolean} 右綴じなら true。読めないときは false
 */
function isRightBoundFile(sourceFile) {
    if (!sourceFile.open("r")) return false;
    try {
        for (var i = 0; i < BINDING_SCAN_LINE_LIMIT && !sourceFile.eof; i++) {
            if (/\/Direction\s*\/R2L/.test(sourceFile.readln())) return true;
        }
    } catch (e) {
        return false; /* 読めないファイルは左綴じとみなす / treat unreadable files as left-bound */
    } finally {
        sourceFile.close();
    }
    return false;
}

/**
 * ダイアログのページ数の行の文言を作る
 * @param {number} pdfPageCount - PDF のページ数（読めなければ 0）
 * @param {number} targetUnitCount - 配置先のページ数（見開きに貼り込むときは見開きの数）
 * @param {number} startIndex - 配置を始めるページ（見開き）の位置（0 から）
 * @param {boolean} placeBySpread - 見開きに貼り込むなら true
 * @returns {string} 「12（2 ページ追加）」など
 */
function buildPageCountText(pdfPageCount, targetUnitCount, startIndex, placeBySpread) {
    if (!(pdfPageCount > 0)) return getLabel("pageInfo.unknown");
    var addedCount = Math.max(0, startIndex + pdfPageCount - targetUnitCount);
    if (addedCount === 0) return getLabel("pageInfo.count", { count: pdfPageCount });
    return getLabel(placeBySpread ? "pageInfo.countAddedSpreads" : "pageInfo.countAddedPages", { count: pdfPageCount, added: addedCount });
}

/**
 * 数値欄の値を mm で読む（範囲外・数値でなければ NaN）
 * @param {EditText} numberInput - addSteppedField() の入力欄（「210 mm」の形）
 * @returns {number} mm の値
 */
function readSizeMm(numberInput) {
    var value = parseFloat(numberInput.text);
    if (isNaN(value) || value < PAGE_SIZE_MIN_MM || value > PAGE_SIZE_MAX_MM) return NaN;
    return value;
}

/**
 * 配置のオプションのダイアログを表示する
 * @param {File} pdfFile - 配置する PDF
 * @param {number} pdfPageCount - PDF のページ数（読めなければ 0）
 * @param {Document|null} frontDocument - 最前面のドキュメント（無ければ null）
 * @param {Page|null} currentPage - 表示中のドキュメントページ（無ければ null）
 * @param {Array<{labelKey: string, cropValue: PDFCrop}>} cropChoices - トリミングの選択肢
 * @param {boolean} isRightBound - PDF が右綴じなら true（綴じ方向の初期値）
 * @returns {Object|null} 設定（useNewDocument / placeBySpread / startIndex / fitMode / cropValue / newDocument）。キャンセルなら null
 */
function showPlaceOptionsDialog(pdfFile, pdfPageCount, frontDocument, currentPage, cropChoices, isRightBound) {
    var placeDialog = new Window("dialog", getLabel("dialog.title"));
    setupWindow(placeDialog);

    /* 最前面のドキュメントのページ数・見開きの数と、表示中のページの位置 / page and spread counts of the front document, and the current page's position */
    var frontPageCount = frontDocument ? frontDocument.pages.length : 0;
    var frontSpreadCount = frontDocument ? frontDocument.spreads.length : 0;
    var currentPageIndex = currentPage ? currentPage.documentOffset : 0;
    var currentSpreadIndex = currentPage ? currentPage.parent.index : 0;

    /* PDF の名前（パスはツールチップ）/ PDF name, full path in the tooltip */
    var fileRow = placeDialog.add("group");
    setupRow(fileRow, "left", 6);
    fileRow.add("statictext", undefined, labelText("field.pdf"));
    var fileNameText = fileRow.add("statictext", undefined, shortenFileName(decodeURI(pdfFile.name), FILE_NAME_MAX_LENGTH));
    fileNameText.helpTip = pdfFile.fsName;

    /* PDF のページ数と、追加するページ数（設定で変わる）/ PDF page count and pages to add (depends on the settings) */
    var pageCountRow = placeDialog.add("group");
    setupRow(pageCountRow, "left", 6);
    pageCountRow.add("statictext", undefined, labelText("field.pageCount"));
    /* 幅はいちばん長い文言で決め、表示した時点で今の設定の文言にする / size with the longest text, then show the current one */
    var pageCountCandidates = [
        buildPageCountText(pdfPageCount, 1, 0, false),
        buildPageCountText(pdfPageCount, 1, 0, true),
        buildPageCountText(pdfPageCount, frontPageCount, 0, false),
        buildPageCountText(pdfPageCount, frontSpreadCount, 0, true),
        buildPageCountText(pdfPageCount, frontPageCount, currentPageIndex, false),
        buildPageCountText(pdfPageCount, frontSpreadCount, currentSpreadIndex, true)
    ];
    var longestPageCountText = "";
    for (var c = 0; c < pageCountCandidates.length; c++) {
        if (pageCountCandidates[c].length > longestPageCountText.length) longestPageCountText = pageCountCandidates[c];
    }
    var pageCountText = pageCountRow.add("statictext", undefined, longestPageCountText);

    /* 左に配置先・新規ドキュメント・配置、右に貼り込み・開始ページ・トリミング
       Target, new document and placement on the left; place-on, start page and crop on the right */
    var columnsGroup = placeDialog.add("group");
    columnsGroup.orientation = "row";
    columnsGroup.alignChildren = ["fill", "top"];
    columnsGroup.spacing = COLUMN_SPACING;

    var leftColumn = columnsGroup.add("group");
    leftColumn.orientation = "column";
    leftColumn.alignChildren = ["fill", "top"];
    leftColumn.spacing = WINDOW_SPACING;

    var rightColumn = columnsGroup.add("group");
    rightColumn.orientation = "column";
    rightColumn.alignChildren = ["fill", "top"];
    rightColumn.spacing = WINDOW_SPACING;

    /* 配置先 / Target */
    var targetPanel = leftColumn.add("panel", undefined, getLabel("panel.target"));
    setupPanel(targetPanel, 6);
    var rbFrontDocument = targetPanel.add("radiobutton", undefined, getLabel("radio.frontDocument"));
    var rbNewDocument = targetPanel.add("radiobutton", undefined, getLabel("radio.newDocument"));
    rbFrontDocument.enabled = (frontDocument !== null);
    if (frontDocument) rbFrontDocument.value = true;
    else rbNewDocument.value = true;

    /* 新規ドキュメントのサイズ・見開き・綴じ方向 / New document size, facing pages and binding */
    var newDocumentPanel = leftColumn.add("panel", undefined, getLabel("panel.newDocument"));
    setupPanel(newDocumentPanel, 6);
    var sizeModeGroup = newDocumentPanel.add("group");
    sizeModeGroup.orientation = "column";
    sizeModeGroup.alignChildren = ["left", "top"];
    sizeModeGroup.spacing = 6;
    var rbSizeFromPdf = sizeModeGroup.add("radiobutton", undefined, getLabel("radio.sizeFromPdf"));
    rbSizeFromPdf.helpTip = getLabel("tooltip.sizeFromPdf");
    var rbSizeCustom = sizeModeGroup.add("radiobutton", undefined, getLabel("radio.sizeCustom"));
    rbSizeFromPdf.value = true;

    var sizeFieldsGroup = newDocumentPanel.add("group");
    sizeFieldsGroup.orientation = "column";
    sizeFieldsGroup.alignChildren = ["left", "center"];
    sizeFieldsGroup.spacing = 6;
    sizeFieldsGroup.margins = [18, 0, 0, 0]; /* ［サイズを指定］の下に字下げ / indent under Custom size */
    var widthInput = addSteppedField(sizeFieldsGroup, {
        label: labelText("field.width"), labelWidth: SIZE_LABEL_WIDTH,
        text: DEFAULT_PAGE_WIDTH_MM + " mm", characters: 7, step: 1,
        min: PAGE_SIZE_MIN_MM, max: PAGE_SIZE_MAX_MM, unit: " mm"
    });
    var heightInput = addSteppedField(sizeFieldsGroup, {
        label: labelText("field.height"), labelWidth: SIZE_LABEL_WIDTH,
        text: DEFAULT_PAGE_HEIGHT_MM + " mm", characters: 7, step: 1,
        min: PAGE_SIZE_MIN_MM, max: PAGE_SIZE_MAX_MM, unit: " mm"
    });

    var cbFacingPages = newDocumentPanel.add("checkbox", undefined, getLabel("checkbox.facingPages"));
    cbFacingPages.helpTip = getLabel("tooltip.facingPages");
    var userFacingPages = app.documentPreferences.facingPages; /* ［単一ページ］のときの値 / the value for single pages */
    cbFacingPages.value = userFacingPages;
    cbFacingPages.onClick = function () {
        userFacingPages = cbFacingPages.value;
    };

    var bindingRow = newDocumentPanel.add("group");
    setupRow(bindingRow, "left", 6);
    var bindingLabel = bindingRow.add("statictext", undefined, labelText("field.binding"));
    bindingLabel.helpTip = getLabel("tooltip.binding");
    var rbLeftBinding = bindingRow.add("radiobutton", undefined, getLabel("radio.leftBinding"));
    var rbRightBinding = bindingRow.add("radiobutton", undefined, getLabel("radio.rightBinding"));
    rbRightBinding.value = isRightBound;
    rbLeftBinding.value = !isRightBound;

    /* 配置（大きさ）/ Placement (size) */
    var placementPanel = leftColumn.add("panel", undefined, getLabel("panel.placement"));
    setupPanel(placementPanel, 6);
    var rbCenter = placementPanel.add("radiobutton", undefined, getLabel("radio.center"));
    var rbFitProportional = placementPanel.add("radiobutton", undefined, getLabel("radio.fitProportional"));
    rbFitProportional.helpTip = getLabel("tooltip.fitProportional");
    var rbFitStretch = placementPanel.add("radiobutton", undefined, getLabel("radio.fitStretch"));
    rbFitStretch.helpTip = getLabel("tooltip.fitStretch");
    rbCenter.value = true;

    /* 貼り込み（単一ページ／見開きページ）/ Place on single pages or spreads */
    var placeUnitPanel = rightColumn.add("panel", undefined, getLabel("panel.placeUnit"));
    setupPanel(placeUnitPanel, 6);
    var rbSinglePage = placeUnitPanel.add("radiobutton", undefined, getLabel("radio.singlePage"));
    var rbSpread = placeUnitPanel.add("radiobutton", undefined, getLabel("radio.spread"));
    rbSpread.helpTip = getLabel("tooltip.spread");
    rbSinglePage.value = true;

    /* 開始ページ / Start page */
    var startPagePanel = rightColumn.add("panel", undefined, getLabel("panel.startPage"));
    setupPanel(startPagePanel, 6);
    var rbFirstPage = startPagePanel.add("radiobutton", undefined, getLabel("radio.firstPage"));
    var rbCurrentPage = startPagePanel.add("radiobutton", undefined,
        getLabel("radio.currentPage", { name: currentPage ? currentPage.name : "-" }));
    rbCurrentPage.helpTip = getLabel("tooltip.currentPage");
    rbFirstPage.value = true;

    /* トリミング / Crop */
    var cropPanel = rightColumn.add("panel", undefined, getLabel("panel.crop"));
    setupPanel(cropPanel, 6);
    var cropRadios = [];
    for (var i = 0; i < cropChoices.length; i++) {
        cropRadios.push(cropPanel.add("radiobutton", undefined, getLabel(cropChoices[i].labelKey)));
    }
    if (cropRadios.length > 0) cropRadios[findCurrentCropIndex(cropChoices)].value = true;

    /**
     * 配置を始めるページ（見開き）の位置を返す
     * @returns {number} 位置（0 から）。新規ドキュメント・1ページ目なら 0
     */
    function getStartIndex() {
        if (rbNewDocument.value || !rbCurrentPage.value || !currentPage) return 0;
        return rbSpread.value ? currentSpreadIndex : currentPageIndex;
    }

    /**
     * 設定に合わせて、有効／無効とページ数の行を切り替える
     * @returns {void}
     */
    function updateDialogState() {
        var isNewDocument = rbNewDocument.value;
        var isSpread = rbSpread.value;
        newDocumentPanel.enabled = isNewDocument;
        setSteppedFieldEnabled(widthInput, isNewDocument && rbSizeCustom.value);
        setSteppedFieldEnabled(heightInput, isNewDocument && rbSizeCustom.value);
        /* 見開きに貼り込むなら新規ドキュメントは必ず見開き / spreads need facing pages */
        cbFacingPages.enabled = isNewDocument && !isSpread;
        cbFacingPages.value = isSpread ? true : userFacingPages;
        startPagePanel.enabled = !isNewDocument;
        rbCurrentPage.enabled = !isNewDocument && (currentPage !== null);
        redrawSteppersIn(newDocumentPanel);

        var targetUnitCount = isNewDocument ? 1 : (isSpread ? frontSpreadCount : frontPageCount);
        pageCountText.text = buildPageCountText(pdfPageCount, targetUnitCount, getStartIndex(), isSpread);
    }
    var stateControls = [rbFrontDocument, rbNewDocument, rbSizeFromPdf, rbSizeCustom, rbSinglePage, rbSpread, rbFirstPage, rbCurrentPage];
    for (var k = 0; k < stateControls.length; k++) stateControls[k].onClick = updateDialogState;
    placeDialog.addEventListener("show", updateDialogState);

    /* ボタン行 / Button row */
    var buttonRow = addButtonRow(placeDialog);
    /* キャンセルは name: "cancel" の既定動作（クリック・ESC で閉じる）に任せる / Cancel relies on the built-in behavior of name: "cancel" */
    var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
    var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
    alignRightOnlyButtonRow(buttonRow);

    var placeSettings = null;
    btnOK.onClick = function () {
        var newDocumentSettings = null;
        if (rbNewDocument.value) {
            var widthMm = NaN;
            var heightMm = NaN;
            if (rbSizeCustom.value) {
                widthMm = readSizeMm(widthInput);
                heightMm = readSizeMm(heightInput);
                if (isNaN(widthMm) || isNaN(heightMm)) {
                    alert(getLabel("alert.invalidSize", { min: PAGE_SIZE_MIN_MM, max: PAGE_SIZE_MAX_MM }));
                    return;
                }
            }
            newDocumentSettings = {
                matchPdfSize: rbSizeFromPdf.value,
                widthMm: widthMm,
                heightMm: heightMm,
                facingPages: cbFacingPages.value,
                rightBinding: rbRightBinding.value
            };
        }
        var cropValue = cropChoices.length > 0 ? cropChoices[0].cropValue : undefined;
        for (var j = 0; j < cropRadios.length; j++) {
            if (cropRadios[j].value) cropValue = cropChoices[j].cropValue;
        }
        placeSettings = {
            useNewDocument: rbNewDocument.value,
            placeBySpread: rbSpread.value,
            startIndex: getStartIndex(),
            fitMode: rbFitStretch.value ? "stretch" : (rbFitProportional.value ? "proportional" : "center"),
            cropValue: cropValue,
            newDocument: newDocumentSettings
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
 * 配置先のページ（見開き）が無ければ、最後にページを足して用意する。
 * 見開きに貼り込むときは、足した見開きが左右そろうまでページを足す（見開きのドキュメントだけ）
 * @param {Document} targetDocument - 対象のドキュメント
 * @param {number} targetIndex - 配置先のページ（見開き）の位置
 * @param {boolean} placeBySpread - 見開きに貼り込むなら true
 * @returns {Page[]} 足したページ（終わりを確かめる配置のあとで消すため）
 */
function ensurePlaceTarget(targetDocument, targetIndex, placeBySpread) {
    var addedPages = [];
    if (!placeBySpread) {
        while (targetDocument.pages.length <= targetIndex) addedPages.push(addPageAtEnd(targetDocument));
        return addedPages;
    }
    while (targetDocument.spreads.length <= targetIndex) addedPages.push(addPageAtEnd(targetDocument));
    if (addedPages.length > 0 && targetDocument.documentPreferences.facingPages) {
        /* 新しい見開きは1ページで始まるので、もう1ページ足して左右をそろえる / a new spread starts with one page: add its partner */
        for (var i = 0; i < 2 && targetDocument.spreads[targetIndex].pages.length < 2; i++) {
            addedPages.push(addPageAtEnd(targetDocument));
        }
    }
    return addedPages;
}

/**
 * ページ（見開き）の範囲を返す。見開きはページの範囲を合わせたもの
 * @param {Page|Spread} placeTarget - ページまたは見開き
 * @returns {number[]} [上, 左, 下, 右]
 */
function getPlaceTargetBounds(placeTarget) {
    if (!(placeTarget instanceof Spread)) return placeTarget.bounds;
    var unionBounds = null;
    for (var i = 0; i < placeTarget.pages.length; i++) {
        var pageBounds = placeTarget.pages[i].bounds;
        if (!unionBounds) {
            unionBounds = [pageBounds[0], pageBounds[1], pageBounds[2], pageBounds[3]];
            continue;
        }
        unionBounds[0] = Math.min(unionBounds[0], pageBounds[0]);
        unionBounds[1] = Math.min(unionBounds[1], pageBounds[1]);
        unionBounds[2] = Math.max(unionBounds[2], pageBounds[2]);
        unionBounds[3] = Math.max(unionBounds[3], pageBounds[3]);
    }
    return unionBounds;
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
 * ドキュメントのページサイズを、配置した PDF のフレームの大きさにする（見開きに貼り込むときは幅の半分を1ページに）。
 * 単位はポイントにしてから呼ぶ
 * @param {Document} targetDocument - 対象のドキュメント
 * @param {Rectangle} placedFrame - PDF を入れたフレーム（原寸）
 * @param {boolean} placeBySpread - 見開きに貼り込むなら true
 * @returns {void}
 */
function matchPageSizeToFrame(targetDocument, placedFrame, placeBySpread) {
    var frameBounds = placedFrame.geometricBounds;
    var frameWidth = frameBounds[3] - frameBounds[1];
    var frameHeight = frameBounds[2] - frameBounds[0];
    var docPrefs = targetDocument.documentPreferences;
    docPrefs.pageWidth = (placeBySpread ? frameWidth / 2 : frameWidth) + "pt";
    docPrefs.pageHeight = frameHeight + "pt";
}

/**
 * 配置した PDF のフレームを、ページ（見開き）に合わせて置く
 * @param {Rectangle} placedFrame - PDF を入れたフレーム
 * @param {number[]} targetBounds - ページ（見開き）の範囲 [上, 左, 下, 右]
 * @param {string} fitMode - "center"（原寸で中央）/ "proportional"（縦横比保持）/ "stretch"（強制）
 * @returns {void}
 */
function positionPlacedFrame(placedFrame, targetBounds, fitMode) {
    if (fitMode === "proportional") {
        /* フレームをページの大きさにし、中身を縦横比を保って収めて中央へ。最後にフレームを中身に合わせる
           Frame to page size, fit the content proportionally and center it, then shrink the frame to the content */
        placedFrame.geometricBounds = targetBounds;
        placedFrame.fit(FitOptions.PROPORTIONALLY);
        placedFrame.fit(FitOptions.CENTER_CONTENT);
        placedFrame.fit(FitOptions.FRAME_TO_CONTENT);
        return;
    }
    if (fitMode === "stretch") {
        /* フレームをページの大きさにし、中身を縦横比を変えて合わせる / frame to page size, content stretched to the frame */
        placedFrame.geometricBounds = targetBounds;
        placedFrame.fit(FitOptions.CONTENT_TO_FRAME);
        return;
    }
    var frameBounds = placedFrame.geometricBounds;
    var deltaX = (targetBounds[1] + targetBounds[3]) / 2 - (frameBounds[1] + frameBounds[3]) / 2;
    var deltaY = (targetBounds[0] + targetBounds[2]) / 2 - (frameBounds[0] + frameBounds[2]) / 2;
    placedFrame.move(undefined, [deltaX, deltaY]);
}

/**
 * PDF の1ページ目から順に、ドキュメントの1ページ（見開き）に1つずつ配置する。ページが足りなければ最後に足す
 * @param {Document} targetDocument - 配置先のドキュメント
 * @param {File} pdfFile - 配置する PDF
 * @param {{startIndex: number, placeBySpread: boolean, fitMode: string, matchPageSizeToPdf: boolean}} placeSettings - 設定
 * @param {Layer} placeLayer - 配置先のレイヤー
 * @param {Window|null} progressWindow - 進捗ウィンドウ
 * @param {number} pdfPageCount - ファイルから読んだ PDF のページ数（進捗の表示だけに使う。読めなければ 0）
 * @returns {{placedCount: number, addedPageCount: number, errorMessage: string}} 結果
 */
function placePdfPages(targetDocument, pdfFile, placeSettings, placeLayer, progressWindow, pdfPageCount) {
    var placeResult = { placedCount: 0, addedPageCount: 0, errorMessage: "" };
    /* 座標はスプレッド基準・ポイントで測る（ページ基準だと見開きの右ページで原点が変わる）/ Measure in points from the spread origin */
    var viewPrefs = targetDocument.viewPreferences;
    var savedRulerOrigin = viewPrefs.rulerOrigin;
    var savedHorizontalUnits = viewPrefs.horizontalMeasurementUnits;
    var savedVerticalUnits = viewPrefs.verticalMeasurementUnits;
    viewPrefs.rulerOrigin = RulerOrigin.SPREAD_ORIGIN;
    viewPrefs.horizontalMeasurementUnits = MeasurementUnits.POINTS;
    viewPrefs.verticalMeasurementUnits = MeasurementUnits.POINTS;
    try {
        for (var pdfPageNumber = 1; pdfPageNumber <= PDF_PAGE_LIMIT; pdfPageNumber++) {
            updateProgressWindow(progressWindow, pdfPageNumber, pdfPageCount);
            var targetIndex = placeSettings.startIndex + pdfPageNumber - 1;
            var addedPages = ensurePlaceTarget(targetDocument, targetIndex, placeSettings.placeBySpread);
            var placeTarget = placeSettings.placeBySpread ? targetDocument.spreads[targetIndex] : targetDocument.pages[targetIndex];
            var targetBounds = getPlaceTargetBounds(placeTarget);

            app.pdfPlacePreferences.pageNumber = pdfPageNumber;
            var placedGraphic = placeTarget.place(pdfFile, [targetBounds[1], targetBounds[0]], placeLayer, false)[0];

            /* 最後のページを過ぎると、InDesign は頼んだのと別のページを置く。そこで終わり
               Past the last page InDesign places a page other than the one asked for: that is the end */
            if (pdfPageNumber > 1 && getPlacedPdfPageNumber(placedGraphic) !== pdfPageNumber) {
                placedGraphic.parent.remove();
                for (var i = addedPages.length - 1; i >= 0; i--) addedPages[i].remove();
                break;
            }

            var placedFrame = placedGraphic.parent;
            if (pdfPageNumber === 1 && placeSettings.matchPageSizeToPdf) {
                matchPageSizeToFrame(targetDocument, placedFrame, placeSettings.placeBySpread);
                targetBounds = getPlaceTargetBounds(placeTarget);
            }
            positionPlacedFrame(placedFrame, targetBounds, placeSettings.fitMode);
            placeResult.placedCount++;
            placeResult.addedPageCount += addedPages.length;
        }
    } catch (e) {
        placeResult.errorMessage = e.message;
    } finally {
        viewPrefs.rulerOrigin = savedRulerOrigin;
        viewPrefs.horizontalMeasurementUnits = savedHorizontalUnits;
        viewPrefs.verticalMeasurementUnits = savedVerticalUnits;
    }
    return placeResult;
}

/**
 * 新規ドキュメントを作る（見開き・綴じ方向・サイズ）。見開きに貼り込むときは、開始ページ番号を2にして1つ目から左右そろった見開きにする
 * @param {{matchPdfSize: boolean, widthMm: number, heightMm: number, facingPages: boolean, rightBinding: boolean}} newDocumentSettings - ダイアログの設定
 * @param {boolean} placeBySpread - 見開きに貼り込むなら true
 * @returns {Document} 作ったドキュメント
 */
function createNewDocument(newDocumentSettings, placeBySpread) {
    var newDocument = app.documents.add(true);
    var docPrefs = newDocument.documentPreferences;
    docPrefs.facingPages = newDocumentSettings.facingPages;
    docPrefs.pageBinding = newDocumentSettings.rightBinding ? PageBindingOptions.RIGHT_TO_LEFT : PageBindingOptions.LEFT_TO_RIGHT;
    if (!newDocumentSettings.matchPdfSize) {
        docPrefs.pageWidth = newDocumentSettings.widthMm + "mm";
        docPrefs.pageHeight = newDocumentSettings.heightMm + "mm";
    }
    if (placeBySpread) {
        /* 偶数始まりにすると、最初の見開きから2ページそろう / an even start number gives a two-page first spread */
        newDocument.sections[0].continueNumbering = false;
        newDocument.sections[0].pageNumberStart = 2;
        docPrefs.pagesPerDocument = 2;
    } else {
        docPrefs.pagesPerDocument = 1;
    }
    return newDocument;
}

// =========================================
// 実行 / Run
// =========================================

/**
 * PDF を選び、オプションを決めて、1ページずつ配置する
 * @returns {void}
 */
function main() {
    var frontDocument = (app.documents.length > 0) ? app.activeDocument : null;

    var pdfFile = choosePdfFile();
    if (!pdfFile) return;

    var pdfPageCount = readPageCountFromFile(pdfFile);
    var placeSettings = showPlaceOptionsDialog(pdfFile, pdfPageCount, frontDocument,
        frontDocument ? getActiveDocumentPage() : null, getAvailableCropChoices(), isRightBoundFile(pdfFile));
    if (!placeSettings) return;

    var targetDocument = frontDocument;
    if (!placeSettings.useNewDocument) {
        var frontLayer = targetDocument.activeLayer;
        if (frontLayer.locked || !frontLayer.visible) {
            alert(getLabel("alert.layerUnavailable", { name: frontLayer.name }));
            return;
        }
    }

    /* トリミングは InDesign の［配置］の設定にも残す（次の配置の既定になる）。ページ番号だけ元に戻す
       The crop stays in InDesign's place preferences as the next default; only the page number is restored */
    var pdfPlacePrefs = app.pdfPlacePreferences;
    var savedPageNumber = pdfPlacePrefs.pageNumber;
    if (placeSettings.cropValue !== undefined) pdfPlacePrefs.pdfCrop = placeSettings.cropValue;

    if (placeSettings.useNewDocument) {
        targetDocument = createNewDocument(placeSettings.newDocument, placeSettings.placeBySpread);
    }
    placeSettings.matchPageSizeToPdf = placeSettings.useNewDocument && placeSettings.newDocument.matchPdfSize;

    var progressWindow = createProgressWindow();
    var placeResult = null;
    try {
        /* 一括で取り消せるよう doScript で包む / Wrap in doScript so one undo removes everything */
        app.doScript(function () {
            placeResult = placePdfPages(targetDocument, pdfFile, placeSettings, targetDocument.activeLayer, progressWindow, pdfPageCount);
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
