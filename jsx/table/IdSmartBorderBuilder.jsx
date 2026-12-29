#target indesign
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("InDesign") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "InDesign向けのスクリプトです" : "This script is for InDesign");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.indesign.IdSmartBorderBuilder
Meta-Default-language=ja
Name=表の罫線をプレビュー付きで描画・消去
Name[en]=Draw and clear table borders with a preview
Author=Masahiro Takano (@swwwitch)
Target-App=InDesign
Version=1.7.8
Release-Date=2026-04-11
Tags=table,表
X-com.swwwitch-Script-Name=IdSmartBorderBuilder
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdSmartBorderBuilder.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdSmartBorderBuilder.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n8c1bcb9a2844
X-com.swwwitch-Source-URL=https://github.com/swwwitch/indesign-scripts/blob/main/jsx/table/IdSmartBorderBuilder.jsx
Description-BEGIN
[ja]
選択した表セルに対して、モード・線幅・カラー・濃淡を指定しながら罫線をプレビュー付きで描画・消去します。
[en]
Draws and clears strokes on the selected table cells with a live preview, choosing the mode, stroke weight, color and tint.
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
    "Version": "1.7.8",
    "Author": "Masahiro Takano (@swwwitch)",
    "Release-Date": "2026-04-11",
    "Name": "表の罫線をプレビュー付きで描画・消去",
    "X-com.swwwitch-Script-Name": "IdSmartBorderBuilder",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdSmartBorderBuilder.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdSmartBorderBuilder.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n8c1bcb9a2844",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/indesign-scripts/blob/main/jsx/table/IdSmartBorderBuilder.jsx"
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

/* 前回設定を持ち回すためのグローバルキー / Global key that carries the previous settings between runs */
var SESSION_STATE_KEY = "__SmartBorderBuilderLast";

/* 線幅プリセットの候補（現在の線幅単位で解釈。先頭に「なし」が付く）/ Weight presets, read in the current stroke unit ("None" is added first) */
var WEIGHT_PRESET_VALUES = ["0.1", "0.2", "0.25", "0.35", "0.5"];

/* 濃淡（Tint）の初期値と範囲 / Initial value and range of the tint control */
var TINT_DEFAULT = 100;
var TINT_MIN     = 0;
var TINT_MAX     = 100;

/* Shift を押しながらスライダーを動かしたときの濃淡の刻み / Tint step while dragging the slider with Shift */
var TINT_SNAP_STEP = 10;

/* ［既存の罫線を消してから引く］を切り替えるショートカットキー / Shortcut key that toggles Clear Existing Borders First */
var CLEAR_FIRST_SHORTCUT_KEY = "M";

// =========================================
// レイアウト設定 / Layout settings
// =========================================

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

/* 入力欄の行・ボタン同士の間隔 / Spacing inside input rows and between buttons */
var CONTROL_SPACING = 8;

/* パネルを持たないオプション群の余白 [左,上,右,下] / Margins of the option groups that have no panel */
var OPTION_GROUP_MARGINS = [16, 10, 16, 10];

/* 線幅プリセットのラジオボタンの間隔 / Spacing between the weight preset radio buttons */
var WEIGHT_PRESET_SPACING = 4;

/* 線幅入力欄・濃淡入力欄の文字数と最小幅（px）/ Character width and minimum width of the weight and tint fields (px) */
var WEIGHT_INPUT_CHARACTERS = 6;
var WEIGHT_INPUT_MIN_WIDTH  = 60;
var TINT_INPUT_CHARACTERS   = 4;
var TINT_INPUT_MIN_WIDTH    = 45;

/* カラーの色見本とドロップダウンの寸法（px）/ Sizes of the swatch chip and dropdown (px) */
var SWATCH_PREVIEW_SIZE        = 18;
var SWATCH_ROW_SPACING         = 6;
var SWATCH_DROPDOWN_WIDTH      = 90;
var SWATCH_DROPDOWN_MIN_HEIGHT = 22;

/**
 * 行に「∧∨＋入力欄」を隙間0で突き合わせる group を足し、∧∨を置く。入力欄は戻り値の .parent に続けて追加する
 * @param {Group} parentRow 追加先の行
 * @param {function} getNumberInput 対象の入力欄を返す関数
 * @param {object} stepOptions addStepper() に渡す増減の設定
 * @returns {Group} ∧∨をまとめた group
 */
function addStepperInputPair(parentRow, getNumberInput, stepOptions) {
    var pairGroup = parentRow.add("group");
    pairGroup.orientation = "row";
    pairGroup.alignChildren = ["left", "center"];
    pairGroup.spacing = 0; /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
    pairGroup.margins = 0;
    return addStepper(pairGroup, getNumberInput, stepOptions);
}

/**
 * ∧∨で増減したあと、手入力と同じ onChange を通す
 * @param {EditText} numberInput 増減した入力欄
 * @returns {void}
 */
function runInputOnChange(numberInput) {
    if (numberInput.onChange) numberInput.onChange();
}

/**
 * 入力欄と∧∨の有効／無効をまとめて切り替え、∧∨を描き直す
 * @param {EditText} numberInput 対象の入力欄（.stepperGroup に∧∨を控えておく）
 * @param {boolean} isEnabled 有効にするなら true
 * @returns {void}
 */
function setStepperInputEnabled(numberInput, isEnabled) {
    numberInput.enabled = isEnabled;
    numberInput.stepperGroup.enabled = isEnabled;
    /* 自作描画なのでディム表示を描き直す。表示前は最初の描画で反映されるので描き直さない
       redraw the custom-drawn dimming; before the window is shown the first draw picks it up */
    if (numberInput.window && numberInput.window.visible) redrawSteppersIn(numberInput.stepperGroup);
}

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
    "q": { unit: "mm", amount: 0.25 }, /* 級 / Q */
    "h": { unit: "mm", amount: 0.25 }, /* 歯 / H */
    "p": { unit: "pc", amount: 1 }     /* パイカ / pica */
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
        if (!hasOperator && value === parseFloat(numberInput.text)) return;
        numberInput.text = formatStepperNumber(value) + (fieldUnit || "");
    });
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
        var unitMatch = /^([A-Za-z]+|%|°)/.exec(source.substring(position));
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

// プレビュー画面モード（再利用パーツ） / Preview screen mode (reusable)

/**
 * 作業中のウィンドウがプレビュー画面モードかどうかを返す
 * @returns {boolean} プレビューなら true。ストーリーエディターなど screenMode の無いウィンドウでは false
 */
function isPreviewScreenMode() {
    try {
        var docWindow = app.activeWindow;
        return !!(docWindow && docWindow.screenMode === ScreenModeOptions.PREVIEW_TO_PAGE);
    } catch (e) {
        /* ストーリーエディターのウィンドウには screenMode が無い / Story editor windows have no screenMode */
        return false;
    }
}

/**
 * 作業中のウィンドウの画面モードを、標準モードとプレビューで切り替える
 * @returns {void}
 */
function togglePreviewScreenMode() {
    try {
        var docWindow = app.activeWindow;
        if (!docWindow) return;
        docWindow.screenMode = isPreviewScreenMode() ? ScreenModeOptions.PREVIEW_OFF : ScreenModeOptions.PREVIEW_TO_PAGE;
    } catch (e) {
        /* screenMode の無いウィンドウでは何もしない / Nothing to do for windows without a screenMode */
    }
}

/**
 * 画面モードの切り替えボタンの文字（押すと切り替わる先）を返す
 * @returns {string} プレビュー中は「標準モード」、それ以外は「プレビュー」
 */
function getScreenModeButtonLabel() {
    return getLabel(isPreviewScreenMode() ? LABELS.button.screenModeNormal : LABELS.button.screenModePreview);
}

/**
 * 画面モードの切り替えボタンを足す
 * @param {Group} parent - ボタンを足す先（ふつうはボタン行の左のグループ）
 * @param {Function} [onToggle] - 切り替えたあとに呼ぶ関数
 * @returns {Button} 足したボタン
 */
function addScreenModeButton(parent, onToggle) {
    var btnScreenMode = parent.add("button", undefined, getScreenModeButtonLabel());
    btnScreenMode.helpTip = getLabel(LABELS.tooltip.screenMode);
    btnScreenMode.onClick = function () {
        togglePreviewScreenMode();
        btnScreenMode.text = getScreenModeButtonLabel();
        if (onToggle) onToggle();
    };
    return btnScreenMode;
}

// プレビュー画面モード（再利用パーツ）ここまで / End of the reusable preview screen mode

var LABELS = {
    dialog: {
        title: { ja: "罫線の設定", en: "Border Settings" }
    },
    panel: {
        mode:   { ja: "モード", en: "Mode" },
        style:  { ja: "線の設定", en: "Stroke" },
        weight: { ja: "線幅", en: "Weight" },
        color:  { ja: "カラー", en: "Color" }
    },
    radio: {
        all:            { ja: "すべて", en: "All Borders" },
        outer:          { ja: "外枠のみ", en: "Outer Borders" },
        innerOnly:      { ja: "内側のみ", en: "Inner Borders" },
        horizontal:     { ja: "水平線のみ", en: "Horizontal Borders" },
        vertical:       { ja: "垂直線のみ", en: "Vertical Borders" },
        bottomOnly:     { ja: "下端のみ", en: "Bottom Edge Only" },
        rightOnly:      { ja: "右端のみ", en: "Right Edge Only" },
        headerRow:      { ja: "見出し行", en: "Header Row" },
        headerColumn:   { ja: "見出し列", en: "Header Column" },
        clearLeftRight: { ja: "左右の外枠を消去", en: "Clear Outer Left/Right Borders" },
        allOff:         { ja: "すべて消去", en: "Clear All Borders" },
        weightNone:     { ja: "なし", en: "None" }
    },
    checkbox: {
        clearFirst: { ja: "既存の罫線を消してから引く", en: "Clear Existing Borders First" }
    },
    fieldLabel: {
        tint: { ja: "濃淡", en: "Tint" }
    },
    swatch: {
        black: { ja: "黒", en: "Black" },
        paper: { ja: "紙色", en: "Paper" },
        none:  { ja: "なし", en: "None" }
    },
    button: {
        ok:                { ja: "OK", en: "OK" },
        cancel:            { ja: "キャンセル", en: "Cancel" },
        screenModePreview: { ja: "プレビュー", en: "Preview" },
        screenModeNormal:  { ja: "標準モード", en: "Normal Mode" }
    },
    tooltip: {
        all: {
            ja: "ショートカット：A／Option（Alt）+クリックで［既存の罫線を消してから引く］を切り替え",
            en: "Shortcut: A / Option (Alt)-click toggles Clear Existing Borders First"
        },
        outer: {
            ja: "ショートカット：E／Option（Alt）+クリックで［既存の罫線を消してから引く］を切り替え",
            en: "Shortcut: E / Option (Alt)-click toggles Clear Existing Borders First"
        },
        innerOnly: {
            ja: "ショートカット：I／Option（Alt）+クリックで［既存の罫線を消してから引く］を切り替え",
            en: "Shortcut: I / Option (Alt)-click toggles Clear Existing Borders First"
        },
        horizontal: {
            ja: "外枠の上下を含む、すべての水平線を引きます。\nショートカット：H／Option（Alt）+クリックで［既存の罫線を消してから引く］を切り替え",
            en: "Draws every horizontal line, including the outer top and bottom.\nShortcut: H / Option (Alt)-click toggles Clear Existing Borders First"
        },
        vertical: {
            ja: "外枠の左右を含む、すべての垂直線を引きます。\nショートカット：V／Option（Alt）+クリックで［既存の罫線を消してから引く］を切り替え",
            en: "Draws every vertical line, including the outer left and right.\nShortcut: V / Option (Alt)-click toggles Clear Existing Borders First"
        },
        bottomOnly: {
            ja: "ショートカット：B／Option（Alt）+クリックで［既存の罫線を消してから引く］を切り替え",
            en: "Shortcut: B / Option (Alt)-click toggles Clear Existing Borders First"
        },
        rightOnly: {
            ja: "Option（Alt）+クリックで［既存の罫線を消してから引く］を切り替え",
            en: "Option (Alt)-click toggles Clear Existing Borders First"
        },
        headerRow: {
            ja: "表の上端・1行目の下・表の下端に線を引きます。表全体を選択しているときに使えます。\nショートカット：U／Option（Alt）+クリックで［既存の罫線を消してから引く］を切り替え",
            en: "Draws the top edge, the line below the first row, and the bottom edge. Available when the whole table is selected.\nShortcut: U / Option (Alt)-click toggles Clear Existing Borders First"
        },
        headerColumn: {
            ja: "表の左端・1列目の右・表の右端に線を引きます。表全体を選択しているときに使えます。\nショートカット：L／Option（Alt）+クリックで［既存の罫線を消してから引く］を切り替え",
            en: "Draws the left edge, the line right of the first column, and the right edge. Available when the whole table is selected.\nShortcut: L / Option (Alt)-click toggles Clear Existing Borders First"
        },
        clearLeftRight: {
            ja: "ショートカット：R／Option（Alt）+クリックで［既存の罫線を消してから引く］を切り替え",
            en: "Shortcut: R / Option (Alt)-click toggles Clear Existing Borders First"
        },
        allOff: {
            ja: "ショートカット：C／Option（Alt）+クリックで［既存の罫線を消してから引く］を切り替え",
            en: "Shortcut: C / Option (Alt)-click toggles Clear Existing Borders First"
        },
        clearFirst: {
            ja: "オンにすると、選択範囲の罫線をいったん消してから引きます。\nMキーでも切り替えられます。",
            en: "When on, borders in the selection are cleared before drawing.\nPress M to toggle."
        },
        weightInput: {
            ja: "↑↓キーで0.1ずつ、Shift+↑↓キーで次の10の倍数へ増減します。",
            en: "Up/Down arrow keys change the value by 0.1, or snap to the next multiple of 10 with Shift."
        },
        swatchDropdown: {
            ja: "「なし」と「紙色」では濃淡を指定できません。",
            en: "Tint is not available for None or Paper."
        },
        tintInput: {
            ja: "↑↓キーで1ずつ、Shift+↑↓キーで10ずつ増減します。",
            en: "Up/Down arrow keys change the value by 1, or by 10 with Shift."
        },
        tintSlider: { ja: "Shift+ドラッグで10%刻み", en: "Shift-drag to snap to 10% steps" },
        /* ステップボタン用 / for the stepper */
        stepUp: {
            ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
            en: "Increase (Shift-click to snap to 10s, Option-click by 0.1)"
        },
        stepDown: {
            ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
            en: "Decrease (Shift-click to snap to 10s, Option-click by 0.1)"
        },
        stepUpInteger:   { ja: "値を増やす（shift＋クリックで10の倍数へ）", en: "Increase (Shift-click to snap to 10s)" },
        stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" },
        screenMode: {
            ja: "ドキュメントウィンドウの画面モードを、標準モードとプレビューで切り替えます。",
            en: "Switches the document window between the Normal and Preview screen modes."
        }
    },
    alert: {
        noCellSelection: { ja: "表のセルを選択してください。", en: "Please select table cells." },
        invalidWeight:   { ja: "線幅には0以上の数値を入力してください。", en: "Enter a value of 0 or greater for the stroke weight." },
        invalidTint:     { ja: "濃淡には0〜100の数値を入力してください。", en: "Enter a value between 0 and 100 for tint." }
    },
    undo: {
        previewBorders: { ja: "罫線プレビュー", en: "Border Preview" },
        applyBorders:   { ja: "罫線の設定", en: "Apply Border Settings" }
    }
};

// =========================================
// 罫線モード / Border modes
// =========================================

/**
 * @typedef {object} BorderMode
 * @property {string} id 識別子。LABELS.radio / LABELS.tooltip のキーと、前回設定の保存値を兼ねる
 * @property {string} shortcutKey 選択用のショートカットキー。無い場合は空文字
 * @property {boolean} needsWholeTable 表全体を選択しているときだけ使えるか
 * @property {function(BorderTarget, BorderStroke, boolean): void} apply 罫線を適用する関数
 */

/* ラジオボタンの並び順どおりに定義する / Listed in radio-button order */
var BORDER_MODES = [
    { id: "all",            shortcutKey: "A", needsWholeTable: false, apply: applyAllBorders },
    { id: "outer",          shortcutKey: "E", needsWholeTable: false, apply: applyOuterBorders },
    { id: "innerOnly",      shortcutKey: "I", needsWholeTable: false, apply: applyInnerBorders },
    { id: "horizontal",     shortcutKey: "H", needsWholeTable: false, apply: applyHorizontalBorders },
    { id: "vertical",       shortcutKey: "V", needsWholeTable: false, apply: applyVerticalBorders },
    { id: "bottomOnly",     shortcutKey: "B", needsWholeTable: false, apply: applyBottomEdgeBorder },
    { id: "rightOnly",      shortcutKey: "",  needsWholeTable: false, apply: applyRightEdgeBorder },
    { id: "headerRow",      shortcutKey: "U", needsWholeTable: true,  apply: applyHeaderRowBorders },
    { id: "headerColumn",   shortcutKey: "L", needsWholeTable: true,  apply: applyHeaderColumnBorders },
    { id: "clearLeftRight", shortcutKey: "R", needsWholeTable: false, apply: clearOuterLeftRightBorders },
    { id: "allOff",         shortcutKey: "C", needsWholeTable: false, apply: clearAllBorders }
];

/**
 * ショートカットキーに対応するモードを探す
 * @param {string} keyName 押されたキーの名前
 * @returns {BorderMode|null} 該当するモード。無い場合は null
 */
function findModeByShortcutKey(keyName) {
    for (var i = 0; i < BORDER_MODES.length; i++) {
        if (BORDER_MODES[i].shortcutKey !== "" && BORDER_MODES[i].shortcutKey === keyName) return BORDER_MODES[i];
    }
    return null;
}

// =========================================
// 前回設定の保存と復元 / Remembering the previous settings
// =========================================

/**
 * 前回 OK で確定した設定を読み込む
 * @returns {object|null} 前回の設定。保存されていない場合は null
 */
function loadLastSettings() {
    return $.global[SESSION_STATE_KEY] || null;
}

/**
 * 次回起動時に復元できるよう、確定した設定を保存する
 * @param {object} settings 保存する設定
 * @returns {void}
 */
function saveLastSettings(settings) {
    $.global[SESSION_STATE_KEY] = settings;
}

// =========================================
// セルの取得 / Cell lookup
// =========================================

/**
 * @typedef {object} CellRange
 * @property {number} startRow 開始行
 * @property {number} endRow 終了行
 * @property {number} startCol 開始列
 * @property {number} endCol 終了列
 */

/**
 * @typedef {object} CellEntry
 * @property {Cell} cell セル
 * @property {CellRange} range 結合を考慮した占有範囲
 */

/**
 * @typedef {object} CellBounds
 * @property {number} minRow 最初の行
 * @property {number} maxRow 最後の行
 * @property {number} minCol 最初の列
 * @property {number} maxCol 最後の列
 */

/**
 * @typedef {object} BorderTarget
 * @property {CellBounds} bounds 選択範囲の行・列の範囲
 * @property {CellEntry[]} selectedEntries 選択したセル
 * @property {CellEntry[]} blockEntries 選択範囲の矩形に掛かるセル
 */

/**
 * 選択オブジェクトから表セルを取り出す
 * @param {object} selectionItem 選択オブジェクト
 * @returns {Cell[]} 表セルの配列
 */
function getCellsFromSelectionItem(selectionItem) {
    var cells = [];
    try {
        if (selectionItem.constructor.name === "Cell") {
            cells.push(selectionItem);
        } else if (selectionItem.hasOwnProperty("cells") && selectionItem.cells.length > 0) {
            for (var i = 0; i < selectionItem.cells.length; i++) {
                cells.push(selectionItem.cells[i]);
            }
        } else if (selectionItem.parent && selectionItem.parent.constructor.name === "Cell") {
            cells.push(selectionItem.parent);
        }
    } catch (e) {}
    return cells;
}

/**
 * 選択から対象の表セルを重複なく集める
 * @param {Array} selectionItems 現在の選択
 * @returns {CellEntry[]} 選択されたセル
 */
function collectSelectedCellEntries(selectionItems) {
    var entries = [];
    var seenKeys = {};
    var i, j, cells, range, cellKey;

    for (i = 0; i < selectionItems.length; i++) {
        cells = getCellsFromSelectionItem(selectionItems[i]);
        for (j = 0; j < cells.length; j++) {
            range = getCellRange(cells[j]);
            cellKey = [cells[j].parent.id, range.startRow, range.endRow, range.startCol, range.endCol].join(":");
            if (seenKeys[cellKey]) continue;
            seenKeys[cellKey] = true;
            entries.push({ cell: cells[j], range: range });
        }
    }
    return entries;
}

/**
 * セルの結合数を読む。読めない場合は 1 とみなす
 * @param {Cell} cell 対象のセル
 * @param {string} propertyName "rowSpan" または "columnSpan"
 * @returns {number} 1 以上の結合数
 */
function readCellSpan(cell, propertyName) {
    try {
        return Math.max(1, Number(cell[propertyName]) || 1);
    } catch (e) {
        return 1;
    }
}

/**
 * 結合を考慮したセルの占有範囲を求める
 * @param {Cell} cell 対象のセル
 * @returns {CellRange} 行と列の占有範囲
 */
function getCellRange(cell) {
    var startRow = cell.parentRow.index;
    var startCol = cell.parentColumn.index;
    return {
        startRow: startRow,
        endRow: startRow + readCellSpan(cell, "rowSpan") - 1,
        startCol: startCol,
        endCol: startCol + readCellSpan(cell, "columnSpan") - 1
    };
}

/**
 * 2 つの区間が重なるかを判定する
 * @param {number} startA 区間 A の始まり
 * @param {number} endA 区間 A の終わり
 * @param {number} startB 区間 B の始まり
 * @param {number} endB 区間 B の終わり
 * @returns {boolean} 重なっていれば true
 */
function spansOverlap(startA, endA, startB, endB) {
    return !(endA < startB || endB < startA);
}

/**
 * セル全体の行・列の範囲を求める
 * @param {CellEntry[]} entries 対象のセル
 * @returns {CellBounds} 行と列の範囲
 */
function getEntriesBounds(entries) {
    var bounds = { minRow: 999999, maxRow: -1, minCol: 999999, maxCol: -1 };
    var range;
    for (var i = 0; i < entries.length; i++) {
        range = entries[i].range;
        if (range.startRow < bounds.minRow) bounds.minRow = range.startRow;
        if (range.endRow > bounds.maxRow) bounds.maxRow = range.endRow;
        if (range.startCol < bounds.minCol) bounds.minCol = range.startCol;
        if (range.endCol > bounds.maxCol) bounds.maxCol = range.endCol;
    }
    return bounds;
}

/**
 * 表のセルのうち、指定した範囲に掛かるものを集める
 * @param {Table} table 対象の表
 * @param {CellBounds} bounds 行と列の範囲
 * @returns {CellEntry[]} 範囲に掛かるセル
 */
function collectCellEntriesInBounds(table, bounds) {
    var tableCells = table.cells;
    var cellCount = tableCells.length;
    var entries = [];
    var i, cell, range;

    for (i = 0; i < cellCount; i++) {
        cell = tableCells[i];
        range = getCellRange(cell);
        if (spansOverlap(range.startRow, range.endRow, bounds.minRow, bounds.maxRow) &&
            spansOverlap(range.startCol, range.endCol, bounds.minCol, bounds.maxCol)) {
            entries.push({ cell: cell, range: range });
        }
    }
    return entries;
}

/**
 * 罫線を引く対象（範囲・選択セル・矩形内のセル）をまとめる
 * @param {CellEntry[]} selectedEntries 選択したセル
 * @returns {BorderTarget} 罫線の適用対象
 */
function buildBorderTarget(selectedEntries) {
    var bounds = getEntriesBounds(selectedEntries);
    return {
        bounds: bounds,
        selectedEntries: selectedEntries,
        blockEntries: collectCellEntriesInBounds(selectedEntries[0].cell.parent, bounds)
    };
}

/**
 * 表全体が選択されているかを判定する
 * @param {CellEntry[]} selectedEntries 選択したセル
 * @returns {boolean} 表全体なら true
 */
function isWholeTableSelected(selectedEntries) {
    return selectedEntries.length === selectedEntries[0].cell.parent.cells.length;
}

/**
 * 控えておいた選択状態を復元する
 * @param {Array} selectionItems 実行前の選択
 * @returns {void}
 */
function restoreSelection(selectionItems) {
    var validItems = [];
    for (var i = 0; i < selectionItems.length; i++) {
        if (selectionItems[i] && selectionItems[i].isValid !== false) validItems.push(selectionItems[i]);
    }
    if (validItems.length === 0) return;
    try {
        app.select(validItems);
    } catch (e) {}
}

// =========================================
// 線幅と濃淡の値 / Weight and tint values
// =========================================

/**
 * @typedef {object} StrokeUnitInfo
 * @property {string} label 入力欄の横に出す単位
 * @property {string} suffix 線幅の文字列に付ける単位
 * @property {string} defaultWeightText 線幅入力欄の初期値
 */

/**
 * ドキュメントの線幅単位を調べる
 * @returns {StrokeUnitInfo} 線幅単位の表示と初期値
 */
function getStrokeUnitInfo() {
    switch (app.activeDocument.viewPreferences.strokeMeasurementUnits) {
        case MeasurementUnits.POINTS:
            return { label: "pt", suffix: "pt", defaultWeightText: "0.25" };
        case MeasurementUnits.MILLIMETERS:
            return { label: "mm", suffix: "mm", defaultWeightText: "0.1" };
        case MeasurementUnits.CENTIMETERS:
            return { label: "cm", suffix: "cm", defaultWeightText: "0.1" };
        case MeasurementUnits.INCHES:
            return { label: "in", suffix: "in", defaultWeightText: "0.1" };
        case MeasurementUnits.PICAS:
            return { label: "pica", suffix: "p", defaultWeightText: "0.1" };
        case MeasurementUnits.Q:
            return { label: "Q", suffix: "q", defaultWeightText: "0.1" };
        default:
            return { label: "pt", suffix: "pt", defaultWeightText: "0.1" };
    }
}

/**
 * 線幅入力欄の文字列を取得する。空欄なら初期値を返す
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {string} 線幅を表す文字列
 */
function getWeightText(ui, state) {
    var weightText = String(ui.weightInput.text).replace(/^\s+|\s+$/g, "");
    return (weightText !== "") ? weightText : state.strokeUnit.defaultWeightText;
}

/**
 * 濃淡の文字列を数値にして有効範囲に収める
 * @param {string} text 濃淡の文字列
 * @returns {number} 範囲内に収めた値。数値でなければ NaN
 */
function parseTintText(text) {
    var tint = parseFloat(String(text));
    if (isNaN(tint)) return NaN;
    return Math.min(TINT_MAX, Math.max(TINT_MIN, tint));
}

// =========================================
// スウォッチ / Swatches
// =========================================

/* 特別なスウォッチの名前（英語版・日本語版の表記を含む）/ Names of the built-in swatches, including Japanese variants */
var SPECIAL_SWATCH_NAMES = {
    none:         ["None", "[None]", "なし", "[なし]"],
    black:        ["Black", "[Black]", "ブラック", "黒"],
    paper:        ["Paper", "[Paper]", "紙色", "[紙色]"],
    registration: ["Registration", "[Registration]", "レジストレーション", "[レジストレーション]"]
};

/**
 * スウォッチ名が特別なスウォッチのどれに当たるかを調べる
 * @param {string} swatchName スウォッチ名
 * @returns {string} "none" / "black" / "paper" / "registration"。どれでもなければ空文字
 */
function getSpecialSwatchKind(swatchName) {
    var swatchKind, names, i;
    for (swatchKind in SPECIAL_SWATCH_NAMES) {
        if (!SPECIAL_SWATCH_NAMES.hasOwnProperty(swatchKind)) continue;
        names = SPECIAL_SWATCH_NAMES[swatchKind];
        for (i = 0; i < names.length; i++) {
            if (names[i] === swatchName) return swatchKind;
        }
    }
    return "";
}

/**
 * カラー候補として表示するスウォッチ一覧を作る（レジストレーションは除く）
 * @returns {Array<{swatchName: string, displayName: string}>} スウォッチ名と表示名の配列
 */
function getSwatchEntries() {
    var swatches = app.activeDocument.swatches;
    var entries = [];
    var i, swatchName, swatchKind;

    for (i = 0; i < swatches.length; i++) {
        swatchName = String(swatches[i].name);
        swatchKind = getSpecialSwatchKind(swatchName);
        if (swatchKind === "registration") continue;
        entries.push({
            swatchName: swatchName,
            displayName: swatchKind ? getLabel("swatch." + swatchKind) : swatchName
        });
    }
    return entries;
}

/**
 * 既定で選択するカラーの位置を求める（黒があれば黒）
 * @param {Array<{swatchName: string}>} swatchEntries スウォッチ一覧
 * @returns {number} 既定で選ぶ位置
 */
function getDefaultSwatchIndex(swatchEntries) {
    for (var i = 0; i < swatchEntries.length; i++) {
        if (getSpecialSwatchKind(swatchEntries[i].swatchName) === "black") return i;
    }
    return 0;
}

/**
 * 名前からスウォッチを取得する
 * @param {string} swatchName スウォッチ名
 * @returns {Swatch|null} スウォッチ。見つからない場合は null
 */
function getSwatchByName(swatchName) {
    if (!swatchName) return null;
    var swatch = app.activeDocument.swatches.itemByName(swatchName);
    return swatch.isValid ? swatch : null;
}

/**
 * 色見本の描画に使う RGBA 値を求める
 * @param {Swatch} swatch 対象のスウォッチ
 * @param {string} swatchKind getSpecialSwatchKind() の結果
 * @returns {number[]} 0〜1 の RGBA 値
 */
function getSwatchPreviewColor(swatch, swatchKind) {
    var colorValue, cyan, magenta, yellow, black;

    if (swatchKind === "none" || swatchKind === "paper") return [1, 1, 1, 1];
    if (swatchKind === "black" || swatchKind === "registration") return [0, 0, 0, 1];

    try {
        if (swatch.hasOwnProperty("colorValue")) {
            colorValue = swatch.colorValue;
            if (swatch.space === ColorSpace.RGB) {
                return [colorValue[0] / 255, colorValue[1] / 255, colorValue[2] / 255, 1];
            }
            if (swatch.space === ColorSpace.CMYK) {
                cyan = colorValue[0] / 100;
                magenta = colorValue[1] / 100;
                yellow = colorValue[2] / 100;
                black = colorValue[3] / 100;
                return [(1 - cyan) * (1 - black), (1 - magenta) * (1 - black), (1 - yellow) * (1 - black), 1];
            }
        }
    } catch (e) {}

    return [0.5, 0.5, 0.5, 1];
}

// =========================================
// UI構築 / Build UI
// =========================================

/**
 * 罫線設定ダイアログを組み立てる
 * @param {object} state 状態オブジェクト
 * @returns {object} ダイアログとコントロールをまとめた UI オブジェクト
 */
function buildDialog(state) {
    var dlg = new Window("dialog", getLabel("dialog.title"));
    var ui = { dlg: dlg };
    setupWindow(dlg);

    /* 左：モード、右：スタイル / Left: mode, right: style */
    var columnsGroup = dlg.add("group");
    columnsGroup.orientation = "row";
    columnsGroup.alignChildren = ["fill", "top"];
    columnsGroup.alignment = ["fill", "top"];
    columnsGroup.spacing = COLUMN_SPACING;

    var modeColumnGroup = columnsGroup.add("group");
    modeColumnGroup.orientation = "column";
    modeColumnGroup.alignChildren = ["fill", "top"];
    modeColumnGroup.alignment = ["fill", "top"];
    modeColumnGroup.spacing = WINDOW_SPACING;

    addModePanel(modeColumnGroup, ui, state.isWholeTableSelected);
    addClearFirstOption(modeColumnGroup, ui);

    var stylePanel = columnsGroup.add("panel", undefined, getLabel("panel.style"));
    setupPanel(stylePanel);
    stylePanel.alignment = ["fill", "top"]; /* 横並びの中でも縦に伸ばさない / Do not stretch vertically inside a row */
    addWeightPanel(stylePanel, ui, state);
    addColorPanel(stylePanel, ui);

    addDialogButtons(dlg, ui);
    return ui;
}

/**
 * モードのラジオボタンを並べたパネルを追加する
 * @param {Group} parent 追加先のグループ
 * @param {object} ui UI オブジェクト
 * @param {boolean} wholeTableSelected 表全体を選択しているか
 * @returns {void}
 */
function addModePanel(parent, ui, wholeTableSelected) {
    var modePanel = parent.add("panel", undefined, getLabel("panel.mode"));
    var i, borderMode, modeRadio;
    setupPanel(modePanel, 6);

    ui.modeRadios = {};
    for (i = 0; i < BORDER_MODES.length; i++) {
        borderMode = BORDER_MODES[i];
        modeRadio = modePanel.add("radiobutton", undefined, getLabel("radio." + borderMode.id));
        modeRadio.helpTip = getLabel("tooltip." + borderMode.id);
        if (borderMode.needsWholeTable) modeRadio.enabled = wholeTableSelected;
        ui.modeRadios[borderMode.id] = modeRadio;
    }
    ui.modeRadios.all.value = true;
}

/**
 * ［既存の罫線を消してから引く］チェックボックスを追加する
 * @param {Group} parent 追加先のグループ
 * @param {object} ui UI オブジェクト
 * @returns {void}
 */
function addClearFirstOption(parent, ui) {
    var clearFirstGroup = parent.add("group");
    clearFirstGroup.orientation = "column";
    clearFirstGroup.alignChildren = "left";
    clearFirstGroup.alignment = ["fill", "top"];
    clearFirstGroup.margins = OPTION_GROUP_MARGINS;

    ui.cbClearFirst = clearFirstGroup.add("checkbox", undefined, getLabel("checkbox.clearFirst"));
    ui.cbClearFirst.helpTip = getLabel("tooltip.clearFirst");
}

/**
 * 線幅の入力欄とプリセットを並べたパネルを追加する
 * @param {Panel} parent 追加先のパネル
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {void}
 */
function addWeightPanel(parent, ui, state) {
    var weightPanel = parent.add("panel", undefined, getLabel("panel.weight"));
    var presetTexts = ["0"].concat(WEIGHT_PRESET_VALUES);
    var i, presetLabel;
    setupPanel(weightPanel, CONTROL_SPACING);

    var weightInputRow = weightPanel.add("group");
    setupRow(weightInputRow, "left", CONTROL_SPACING);
    /* 増減後は手入力と同じ onChange（プリセットの同期とプレビュー。bindWeightEvents() で結線）を通す
       after stepping, run the same onChange as typing (preset sync and preview) */
    var weightStepperGroup = addStepperInputPair(weightInputRow, function () { return ui.weightInput; }, {
        step: 0.1,
        min: 0,
        onStep: runInputOnChange
    });
    ui.weightInput = weightStepperGroup.parent.add("edittext", undefined, state.strokeUnit.defaultWeightText);
    ui.weightInput.characters = WEIGHT_INPUT_CHARACTERS;
    ui.weightInput.minimumSize.width = WEIGHT_INPUT_MIN_WIDTH;
    ui.weightInput.helpTip = getLabel("tooltip.weightInput");
    bindSteppedArrowKeys(ui.weightInput, weightStepperGroup);
    weightInputRow.add("statictext", undefined, state.strokeUnit.label);

    var weightPresetGroup = weightPanel.add("group");
    weightPresetGroup.orientation = "column";
    weightPresetGroup.alignChildren = ["left", "center"];
    weightPresetGroup.alignment = ["fill", "top"];
    weightPresetGroup.margins = OPTION_GROUP_MARGINS;
    weightPresetGroup.spacing = WEIGHT_PRESET_SPACING;

    ui.weightPresets = [];
    for (i = 0; i < presetTexts.length; i++) {
        presetLabel = (i === 0) ? getLabel("radio.weightNone") : presetTexts[i];
        ui.weightPresets.push({
            text: presetTexts[i],
            radio: weightPresetGroup.add("radiobutton", undefined, presetLabel)
        });
    }
    syncWeightPresets(ui, state);
}

/**
 * カラーと濃淡のパネルを追加する
 * @param {Panel} parent 追加先のパネル
 * @param {object} ui UI オブジェクト
 * @returns {void}
 */
function addColorPanel(parent, ui) {
    var colorPanel = parent.add("panel", undefined, getLabel("panel.color"));
    setupPanel(colorPanel);

    var swatchRow = colorPanel.add("group");
    setupRow(swatchRow, "left", SWATCH_ROW_SPACING);

    ui.swatchPreviewBox = swatchRow.add("group");
    ui.swatchPreviewBox.preferredSize = [SWATCH_PREVIEW_SIZE, SWATCH_PREVIEW_SIZE];
    ui.swatchPreviewBox.minimumSize = [SWATCH_PREVIEW_SIZE, SWATCH_PREVIEW_SIZE];
    ui.swatchPreviewBox.maximumSize = [SWATCH_PREVIEW_SIZE, SWATCH_PREVIEW_SIZE];

    ui.swatchDropdown = addSwatchDropdown(swatchRow, getSwatchEntries());
    ui.swatchDropdown.helpTip = getLabel("tooltip.swatchDropdown");

    var tintInputRow = colorPanel.add("group");
    setupRow(tintInputRow, "fill", CONTROL_SPACING);
    tintInputRow.add("statictext", undefined, labelText("fieldLabel.tint"));
    /* 増減後は手入力と同じ onChange（スライダーの同期とプレビュー。bindColorEvents() で結線）を通す
       after stepping, run the same onChange as typing (slider sync and preview) */
    var tintStepperGroup = addStepperInputPair(tintInputRow, function () { return ui.tintInput; }, {
        step: 1,
        min: TINT_MIN,
        max: TINT_MAX,
        integer: true,
        onStep: runInputOnChange
    });
    ui.tintInput = tintStepperGroup.parent.add("edittext", undefined, String(TINT_DEFAULT));
    ui.tintInput.characters = TINT_INPUT_CHARACTERS;
    ui.tintInput.minimumSize.width = TINT_INPUT_MIN_WIDTH;
    ui.tintInput.helpTip = getLabel("tooltip.tintInput");
    ui.tintInput.stepperGroup = tintStepperGroup;
    bindSteppedArrowKeys(ui.tintInput, tintStepperGroup);

    ui.tintSlider = colorPanel.add("slider", undefined, TINT_DEFAULT, TINT_MIN, TINT_MAX);
    ui.tintSlider.helpTip = getLabel("tooltip.tintSlider");

    refreshSwatchControls(ui);
}

/**
 * スウォッチ選択のドロップダウンを追加する
 * @param {Group} parent 追加先のグループ
 * @param {Array<{swatchName: string, displayName: string}>} swatchEntries スウォッチ一覧
 * @returns {DropDownList} 追加したドロップダウン
 */
function addSwatchDropdown(parent, swatchEntries) {
    var displayNames = [];
    var i;
    for (i = 0; i < swatchEntries.length; i++) {
        displayNames.push(swatchEntries[i].displayName);
    }

    var swatchDropdown = parent.add("dropdownlist", undefined, displayNames);
    swatchDropdown.minimumSize.height = SWATCH_DROPDOWN_MIN_HEIGHT;
    swatchDropdown.minimumSize.width = SWATCH_DROPDOWN_WIDTH;
    swatchDropdown.preferredSize.width = SWATCH_DROPDOWN_WIDTH;

    /* 表示名とは別に実際のスウォッチ名を持たせる / Keep the real swatch name apart from the display name */
    for (i = 0; i < swatchDropdown.items.length; i++) {
        swatchDropdown.items[i]._swatchName = swatchEntries[i].swatchName;
    }
    if (swatchDropdown.items.length > 0) {
        swatchDropdown.selection = getDefaultSwatchIndex(swatchEntries);
    }
    return swatchDropdown;
}

/**
 * ダイアログ下部のボタン列を追加する（左：画面モード、右：キャンセル・OK）
 * @param {Window} dlg 対象のダイアログ
 * @param {object} ui UI オブジェクト
 * @returns {void}
 */
function addDialogButtons(dlg, ui) {
    var buttonRow = addButtonRow(dlg);
    ui.btnScreenMode = addScreenModeButton(buttonRow.leftGroup);
    var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
    var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
    alignRightOnlyButtonRow(buttonRow);
}

// =========================================
// UIの値の読み書き / Read and write UI values
// =========================================

/**
 * 選択中のモードを取得する
 * @param {object} ui UI オブジェクト
 * @returns {BorderMode|null} 選択中のモード。無い場合は null
 */
function getSelectedMode(ui) {
    for (var i = 0; i < BORDER_MODES.length; i++) {
        if (ui.modeRadios[BORDER_MODES[i].id].value) return BORDER_MODES[i];
    }
    return null;
}

/**
 * モードのラジオボタンを選択する。無効なモードは選ばない
 * @param {object} ui UI オブジェクト
 * @param {string} modeId モードの識別子
 * @returns {boolean} 選択できたら true
 */
function selectModeRadio(ui, modeId) {
    var modeRadio = ui.modeRadios[modeId];
    if (!modeRadio || !modeRadio.enabled) return false;
    modeRadio.value = true;
    return true;
}

/**
 * 線幅入力欄の値に合わせてプリセットの選択状態を揃える
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {void}
 */
function syncWeightPresets(ui, state) {
    var weightValue = parseFloat(getWeightText(ui, state));
    if (isNaN(weightValue)) return;
    for (var i = 0; i < ui.weightPresets.length; i++) {
        ui.weightPresets[i].radio.value = (parseFloat(ui.weightPresets[i].text) === weightValue);
    }
}

/**
 * ドロップダウンで選択中のスウォッチ名を取得する
 * @param {object} ui UI オブジェクト
 * @returns {string} スウォッチ名。未選択なら空文字
 */
function getSelectedSwatchName(ui) {
    var selectedItem = ui.swatchDropdown.selection;
    return selectedItem ? String(selectedItem._swatchName) : "";
}

/**
 * カラーのドロップダウンをスウォッチ名で選択する
 * @param {object} ui UI オブジェクト
 * @param {string} swatchName 選択したいスウォッチ名
 * @returns {void}
 */
function selectSwatchByName(ui, swatchName) {
    var dropdownItems = ui.swatchDropdown.items;
    for (var i = 0; i < dropdownItems.length; i++) {
        if (dropdownItems[i]._swatchName === swatchName) {
            ui.swatchDropdown.selection = i;
            return;
        }
    }
}

/**
 * 選択中のスウォッチに合わせて色見本と濃淡コントロールを更新する
 * @param {object} ui UI オブジェクト
 * @returns {void}
 */
function refreshSwatchControls(ui) {
    var swatchName = getSelectedSwatchName(ui);
    var swatchKind = getSpecialSwatchKind(swatchName);
    var swatch = getSwatchByName(swatchName);
    var previewGraphics = ui.swatchPreviewBox.graphics;
    var tintAdjustable = (swatchKind !== "none" && swatchKind !== "paper");

    if (swatch) {
        previewGraphics.backgroundColor = previewGraphics.newBrush(
            previewGraphics.BrushType.SOLID_COLOR,
            getSwatchPreviewColor(swatch, swatchKind)
        );
        ui.dlg.update();
    }
    setStepperInputEnabled(ui.tintInput, tintAdjustable);
    ui.tintSlider.enabled = tintAdjustable;
}

/**
 * 濃淡入力欄の値を整数に丸めて範囲に収め、スライダーへ反映する
 * @param {object} ui UI オブジェクト
 * @returns {void}
 */
function commitTintInput(ui) {
    var tint = parseTintText(ui.tintInput.text);
    if (isNaN(tint)) return;
    tint = Math.round(tint);
    ui.tintInput.text = String(tint);
    ui.tintSlider.value = tint;
}

/**
 * スライダーの値を入力欄へ反映する
 * @param {object} ui UI オブジェクト
 * @returns {void}
 */
function syncTintInputFromSlider(ui) {
    ui.tintInput.text = String(Math.round(ui.tintSlider.value));
}

/**
 * Shift を押していればスライダーを刻みに揃え、確定時は整数に丸める
 * @param {Slider} tintSlider 濃淡のスライダー
 * @param {boolean} roundToInteger Shift なしのときに整数へ丸めるか
 * @returns {void}
 */
function snapTintSlider(tintSlider, roundToInteger) {
    if (ScriptUI.environment.keyboardState.shiftKey) {
        tintSlider.value = Math.round(tintSlider.value / TINT_SNAP_STEP) * TINT_SNAP_STEP;
    } else if (roundToInteger) {
        tintSlider.value = Math.round(tintSlider.value);
    }
}

/**
 * @typedef {object} BorderStroke
 * @property {string|number} weight 線幅（単位付きの文字列、または 0）
 * @property {Swatch|null} swatch 罫線のカラー
 * @property {number} tint 濃淡
 */

/**
 * @typedef {object} BorderSettings
 * @property {BorderMode|null} mode 選択中のモード
 * @property {boolean} clearFirst 描画前に既存の罫線を消すか
 * @property {string} weightText 線幅入力欄の文字列
 * @property {string} swatchName 選択中のスウォッチ名
 * @property {boolean} isWeightValid 線幅が 0 以上の数値か
 * @property {boolean} isTintValid 濃淡が数値か
 * @property {BorderStroke} stroke 罫線に設定する値
 */

/**
 * ダイアログの値から罫線の設定を読み取る
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {BorderSettings} 罫線の設定
 */
function readBorderSettings(ui, state) {
    var weightText = getWeightText(ui, state);
    var weightValue = parseFloat(weightText);
    var swatchName = getSelectedSwatchName(ui);
    var tint = parseTintText(ui.tintInput.text);

    return {
        mode: getSelectedMode(ui),
        clearFirst: ui.cbClearFirst.value,
        weightText: weightText,
        swatchName: swatchName,
        isWeightValid: !isNaN(weightValue) && weightValue >= 0,
        isTintValid: !isNaN(tint),
        stroke: {
            weight: (weightValue === 0) ? 0 : String(weightValue) + state.strokeUnit.suffix,
            swatch: getSwatchByName(swatchName),
            tint: tint
        }
    };
}

/**
 * 罫線を適用できる設定かどうかを判定する
 * @param {BorderSettings} settings 罫線の設定
 * @returns {boolean} 適用できれば true
 */
function canApplySettings(settings) {
    return !!(settings.mode && settings.isWeightValid && settings.isTintValid && settings.stroke.swatch);
}

/**
 * 前回保存した設定をダイアログへ復元する
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {void}
 */
function restoreLastSettings(ui, state) {
    var lastSettings = loadLastSettings();
    if (!lastSettings) return;

    /* 使えないモード（表の一部選択時の見出し行など）は既定の［すべて］のまま / Unavailable modes keep the default "All" */
    if (lastSettings.mode) selectModeRadio(ui, String(lastSettings.mode));

    if (lastSettings.weight != null && String(lastSettings.weight).length > 0) {
        ui.weightInput.text = String(lastSettings.weight);
        syncWeightPresets(ui, state);
    }

    if (lastSettings.color) {
        selectSwatchByName(ui, String(lastSettings.color));
        refreshSwatchControls(ui);
    }

    if (lastSettings.tint != null && !isNaN(Number(lastSettings.tint))) {
        ui.tintInput.text = String(Number(lastSettings.tint));
        commitTintInput(ui);
    }

    if (typeof lastSettings.clearFirst === "boolean") {
        ui.cbClearFirst.value = lastSettings.clearFirst;
    }
}

// =========================================
// イベント / Events
// =========================================

/**
 * ダイアログのコントロールにイベントを結び付ける
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {void}
 */
function bindDialogEvents(ui, state) {
    bindModeEvents(ui, state);
    bindWeightEvents(ui, state);
    bindColorEvents(ui, state);
    bindShortcutKeys(ui, state);

    ui.cbClearFirst.onClick = function () {
        updatePreview(ui, state);
    };

    ui.dlg.onShow = function () {
        updatePreview(ui, state);
    };
}

/**
 * モードのラジオボタンのクリックを登録する（Option+クリックで［既存の罫線を消してから引く］を切り替え）
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {void}
 */
function bindModeEvents(ui, state) {
    for (var i = 0; i < BORDER_MODES.length; i++) {
        ui.modeRadios[BORDER_MODES[i].id].onClick = onModeRadioClick;
    }

    /**
     * モードのラジオボタンが押されたときの処理
     * @returns {void}
     */
    function onModeRadioClick() {
        if (ScriptUI.environment.keyboardState.altKey) {
            ui.cbClearFirst.value = !ui.cbClearFirst.value;
        }
        updatePreview(ui, state);
    }
}

/**
 * 線幅の入力欄とプリセットのイベントを登録する
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {void}
 */
function bindWeightEvents(ui, state) {
    for (var i = 0; i < ui.weightPresets.length; i++) {
        ui.weightPresets[i].radio.onClick = createWeightPresetClickHandler(ui.weightInput, ui.weightPresets[i].text, onWeightChanged);
    }
    ui.weightInput.onChange = onWeightChanged;

    /**
     * 線幅が変わったときの処理
     * @returns {void}
     */
    function onWeightChanged() {
        syncWeightPresets(ui, state);
        updatePreview(ui, state);
    }
}

/**
 * 線幅プリセットのクリック時の処理を作る
 * @param {EditText} weightInput 線幅の入力欄
 * @param {string} presetText プリセットの線幅文字列
 * @param {function} onWeightChanged 線幅を変えたあとに呼ぶ処理
 * @returns {function} クリック時の処理
 */
function createWeightPresetClickHandler(weightInput, presetText, onWeightChanged) {
    return function () {
        weightInput.text = presetText;
        onWeightChanged();
    };
}

/**
 * カラーと濃淡のイベントを登録する
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {void}
 */
function bindColorEvents(ui, state) {
    ui.swatchDropdown.onChange = function () {
        refreshSwatchControls(ui);
        updatePreview(ui, state);
    };

    ui.tintInput.onChange = onTintInputChanged;

    ui.tintSlider.onChanging = function () {
        snapTintSlider(ui.tintSlider, false);
        syncTintInputFromSlider(ui);
    };

    ui.tintSlider.onChange = function () {
        snapTintSlider(ui.tintSlider, true);
        syncTintInputFromSlider(ui);
        updatePreview(ui, state);
    };

    /**
     * 濃淡の入力欄が変わったときの処理
     * @returns {void}
     */
    function onTintInputChanged() {
        commitTintInput(ui);
        updatePreview(ui, state);
    }
}

/**
 * モード切り替えと［既存の罫線を消してから引く］のショートカットキーを登録する
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {void}
 */
function bindShortcutKeys(ui, state) {
    ui.dlg.addEventListener("keydown", function (event) {
        var keyName = String(event.keyName);
        var borderMode;

        if (keyName === CLEAR_FIRST_SHORTCUT_KEY) {
            ui.cbClearFirst.value = !ui.cbClearFirst.value;
        } else {
            borderMode = findModeByShortcutKey(keyName);
            if (!borderMode || !selectModeRadio(ui, borderMode.id)) return;
        }
        event.preventDefault();
        updatePreview(ui, state);
    });
}

// =========================================
// プレビューと確定 / Preview & Apply
// =========================================

/**
 * 罫線を1つの取り消し単位として適用する
 * @param {BorderTarget} target 罫線の適用対象
 * @param {BorderSettings} settings 罫線の設定
 * @param {string} undoName 取り消し履歴に出す名前
 * @returns {void}
 */
function applyBordersAsUndoStep(target, settings, undoName) {
    app.doScript(function () {
        settings.mode.apply(target, settings.stroke, settings.clearFirst);
    }, ScriptLanguage.JAVASCRIPT, undefined, UndoModes.ENTIRE_SCRIPT, undoName);
}

/**
 * 現在の設定で罫線のプレビューを描き直す
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {void}
 */
function updatePreview(ui, state) {
    var settings = readBorderSettings(ui, state);

    clearPreview(state);
    if (!canApplySettings(settings)) return;

    try {
        applyBordersAsUndoStep(state.target, settings, getLabel("undo.previewBorders"));
    } catch (e) {
        return;
    }
    state.previewed = true;
    app.activeDocument.recompose();
}

/**
 * プレビューとして適用した罫線を取り消す
 * @param {object} state 状態オブジェクト
 * @returns {void}
 */
function clearPreview(state) {
    if (!state.previewed) return;
    state.previewed = false;
    try {
        app.undo();
    } catch (e) {}
    app.activeDocument.recompose();
}

/**
 * ダイアログの設定を確定して罫線を適用し、次回のために設定を保存する
 * @param {object} ui UI オブジェクト
 * @param {object} state 状態オブジェクト
 * @returns {void}
 */
function applyDialogSettings(ui, state) {
    var settings = readBorderSettings(ui, state);

    clearPreview(state);
    if (!settings.isWeightValid) {
        alert(getLabel("alert.invalidWeight"));
        return;
    }
    if (!settings.isTintValid) {
        alert(getLabel("alert.invalidTint"));
        return;
    }
    if (!canApplySettings(settings)) return;

    applyBordersAsUndoStep(state.target, settings, getLabel("undo.applyBorders"));
    saveLastSettings({
        mode: settings.mode.id,
        weight: settings.weightText,
        color: settings.swatchName,
        tint: settings.stroke.tint,
        clearFirst: settings.clearFirst
    });
}

// =========================================
// 罫線の描画 / Draw borders
// =========================================

/* セルの4辺。線のプロパティ名の接頭辞を兼ねる / The four cell edges, also the prefixes of the stroke property names */
var CELL_EDGES = ["top", "bottom", "left", "right"];

/* 4辺すべてを対象にするフラグ / Flags that select all four edges */
var ALL_EDGE_FLAGS = { top: true, bottom: true, left: true, right: true };

/**
 * セルの1辺に線幅・カラー・濃淡を設定する
 * @param {Cell} cell 対象のセル
 * @param {string} edgeName "top" / "bottom" / "left" / "right"
 * @param {BorderStroke} stroke 設定する値
 * @returns {void}
 */
function setEdgeStroke(cell, edgeName, stroke) {
    cell[edgeName + "EdgeStrokeWeight"] = stroke.weight;
    cell[edgeName + "EdgeStrokeColor"] = stroke.swatch;
    cell[edgeName + "EdgeStrokeTint"] = stroke.tint;
}

/**
 * セルの1辺の罫線を消去する（線幅 0、カラーなし、濃淡 100）
 * @param {Cell} cell 対象のセル
 * @param {string} edgeName "top" / "bottom" / "left" / "right"
 * @returns {void}
 */
function clearEdgeStroke(cell, edgeName) {
    cell[edgeName + "EdgeStrokeWeight"] = 0;
    try {
        cell[edgeName + "EdgeStrokeColor"] = NothingEnum.NOTHING;
        cell[edgeName + "EdgeStrokeTint"] = 100;
    } catch (e) {}
}

/**
 * セルの4辺の線幅を 0 にする
 * @param {CellEntry[]} entries 対象のセル
 * @returns {void}
 */
function zeroEdgeWeights(entries) {
    for (var i = 0; i < entries.length; i++) {
        for (var j = 0; j < CELL_EDGES.length; j++) {
            entries[i].cell[CELL_EDGES[j] + "EdgeStrokeWeight"] = 0;
        }
    }
}

/**
 * セルごとに選んだ辺へ罫線を引く
 * @param {CellEntry[]} entries 対象のセル
 * @param {BorderStroke} stroke 設定する値
 * @param {boolean} clearFirst 先に4辺の線幅を 0 にするか
 * @param {function(CellEntry): object} pickEdges 引く辺を { top, bottom, left, right } のフラグで返す関数
 * @returns {void}
 */
function strokeCellEdges(entries, stroke, clearFirst, pickEdges) {
    var i, j, edgeFlags;
    if (clearFirst) zeroEdgeWeights(entries);
    for (i = 0; i < entries.length; i++) {
        edgeFlags = pickEdges(entries[i]);
        for (j = 0; j < CELL_EDGES.length; j++) {
            if (edgeFlags[CELL_EDGES[j]]) setEdgeStroke(entries[i].cell, CELL_EDGES[j], stroke);
        }
    }
}

/**
 * セルごとに選んだ辺の罫線を消去する
 * @param {CellEntry[]} entries 対象のセル
 * @param {function(CellEntry): object} pickEdges 消す辺を { top, bottom, left, right } のフラグで返す関数
 * @returns {void}
 */
function clearCellEdges(entries, pickEdges) {
    var i, j, edgeFlags;
    for (i = 0; i < entries.length; i++) {
        edgeFlags = pickEdges(entries[i]);
        for (j = 0; j < CELL_EDGES.length; j++) {
            if (edgeFlags[CELL_EDGES[j]]) clearEdgeStroke(entries[i].cell, CELL_EDGES[j]);
        }
    }
}

/**
 * セルが選択範囲のどの辺に接しているかを求める
 * @param {CellRange} range セルの占有範囲
 * @param {CellBounds} bounds 選択範囲の行・列の範囲
 * @returns {object} 各辺に接しているかを示すフラグ
 */
function getBoundaryEdgeFlags(range, bounds) {
    return {
        top: range.startRow === bounds.minRow,
        bottom: range.endRow === bounds.maxRow,
        left: range.startCol === bounds.minCol,
        right: range.endCol === bounds.maxCol
    };
}

/**
 * 指定した側の隣に、同じ集合のセルがあるかを判定する
 * @param {CellEntry} entry 対象のセル
 * @param {CellEntry[]} entries 隣を探すセルの集合
 * @param {string} side "left" / "right" / "bottom"
 * @returns {boolean} 隣にセルがあれば true
 */
function hasSelectedNeighbor(entry, entries, side) {
    var baseRange = entry.range;
    var i, otherRange;

    for (i = 0; i < entries.length; i++) {
        if (entries[i] === entry) continue;
        otherRange = entries[i].range;

        if (side === "bottom") {
            if (spansOverlap(baseRange.startCol, baseRange.endCol, otherRange.startCol, otherRange.endCol) &&
                baseRange.endRow + 1 === otherRange.startRow) return true;
        } else if (spansOverlap(baseRange.startRow, baseRange.endRow, otherRange.startRow, otherRange.endRow)) {
            if (side === "left" && otherRange.endCol + 1 === baseRange.startCol) return true;
            if (side === "right" && baseRange.endCol + 1 === otherRange.startCol) return true;
        }
    }
    return false;
}

/**
 * ［すべて］選択範囲のすべての罫線を引く
 * @param {BorderTarget} target 罫線の適用対象
 * @param {BorderStroke} stroke 設定する値
 * @returns {void}
 */
function applyAllBorders(target, stroke) {
    strokeCellEdges(target.blockEntries, stroke, false, function () {
        return ALL_EDGE_FLAGS;
    });
}

/**
 * ［外枠のみ］選択範囲の外周だけに罫線を引く
 * @param {BorderTarget} target 罫線の適用対象
 * @param {BorderStroke} stroke 設定する値
 * @param {boolean} clearFirst 描画前に既存の罫線を消すか
 * @returns {void}
 */
function applyOuterBorders(target, stroke, clearFirst) {
    strokeCellEdges(target.blockEntries, stroke, clearFirst, function (entry) {
        return getBoundaryEdgeFlags(entry.range, target.bounds);
    });
}

/**
 * ［内側のみ］選択範囲の内側だけに罫線を引く
 * @param {BorderTarget} target 罫線の適用対象
 * @param {BorderStroke} stroke 設定する値
 * @param {boolean} clearFirst 描画前に既存の罫線を消すか
 * @returns {void}
 */
function applyInnerBorders(target, stroke, clearFirst) {
    var entries = target.blockEntries;
    strokeCellEdges(entries, stroke, clearFirst, function (entry) {
        return {
            bottom: hasSelectedNeighbor(entry, entries, "bottom"),
            right: hasSelectedNeighbor(entry, entries, "right")
        };
    });
}

/**
 * ［水平線のみ］外周の上下を含む水平方向の罫線を引く
 * @param {BorderTarget} target 罫線の適用対象
 * @param {BorderStroke} stroke 設定する値
 * @param {boolean} clearFirst 描画前に既存の罫線を消すか
 * @returns {void}
 */
function applyHorizontalBorders(target, stroke, clearFirst) {
    var entries = target.blockEntries;
    strokeCellEdges(entries, stroke, clearFirst, function (entry) {
        var boundaryFlags = getBoundaryEdgeFlags(entry.range, target.bounds);
        return {
            top: boundaryFlags.top,
            bottom: boundaryFlags.bottom || hasSelectedNeighbor(entry, entries, "bottom")
        };
    });
}

/**
 * ［垂直線のみ］外周の左右を含む垂直方向の罫線を引く
 * @param {BorderTarget} target 罫線の適用対象
 * @param {BorderStroke} stroke 設定する値
 * @param {boolean} clearFirst 描画前に既存の罫線を消すか
 * @returns {void}
 */
function applyVerticalBorders(target, stroke, clearFirst) {
    var entries = target.blockEntries;
    strokeCellEdges(entries, stroke, clearFirst, function (entry) {
        var boundaryFlags = getBoundaryEdgeFlags(entry.range, target.bounds);
        return {
            left: boundaryFlags.left,
            right: boundaryFlags.right || hasSelectedNeighbor(entry, entries, "right")
        };
    });
}

/**
 * ［下端のみ］選択範囲の最下辺だけに罫線を引く
 * @param {BorderTarget} target 罫線の適用対象
 * @param {BorderStroke} stroke 設定する値
 * @param {boolean} clearFirst 描画前に既存の罫線を消すか
 * @returns {void}
 */
function applyBottomEdgeBorder(target, stroke, clearFirst) {
    strokeCellEdges(target.blockEntries, stroke, clearFirst, function (entry) {
        return { bottom: getBoundaryEdgeFlags(entry.range, target.bounds).bottom };
    });
}

/**
 * ［右端のみ］選択範囲の最右辺だけに罫線を引く
 * @param {BorderTarget} target 罫線の適用対象
 * @param {BorderStroke} stroke 設定する値
 * @param {boolean} clearFirst 描画前に既存の罫線を消すか
 * @returns {void}
 */
function applyRightEdgeBorder(target, stroke, clearFirst) {
    strokeCellEdges(target.blockEntries, stroke, clearFirst, function (entry) {
        return { right: getBoundaryEdgeFlags(entry.range, target.bounds).right };
    });
}

/**
 * ［見出し行］表の上端・先頭行の下・表の下端に罫線を引く
 * @param {BorderTarget} target 罫線の適用対象
 * @param {BorderStroke} stroke 設定する値
 * @param {boolean} clearFirst 描画前に既存の罫線を消すか
 * @returns {void}
 */
function applyHeaderRowBorders(target, stroke, clearFirst) {
    strokeCellEdges(target.selectedEntries, stroke, clearFirst, function (entry) {
        var boundaryFlags = getBoundaryEdgeFlags(entry.range, target.bounds);
        return {
            top: boundaryFlags.top,
            bottom: boundaryFlags.top || boundaryFlags.bottom
        };
    });
}

/**
 * ［見出し列］表の左端・先頭列の右・表の右端に罫線を引く
 * @param {BorderTarget} target 罫線の適用対象
 * @param {BorderStroke} stroke 設定する値
 * @param {boolean} clearFirst 描画前に既存の罫線を消すか
 * @returns {void}
 */
function applyHeaderColumnBorders(target, stroke, clearFirst) {
    strokeCellEdges(target.selectedEntries, stroke, clearFirst, function (entry) {
        var boundaryFlags = getBoundaryEdgeFlags(entry.range, target.bounds);
        return {
            left: boundaryFlags.left,
            right: boundaryFlags.left || boundaryFlags.right
        };
    });
}

/**
 * ［左右の外枠を消去］選択ブロックの左端と右端の罫線だけを消去する
 * @param {BorderTarget} target 罫線の適用対象
 * @returns {void}
 */
function clearOuterLeftRightBorders(target) {
    var entries = target.selectedEntries;
    clearCellEdges(entries, function (entry) {
        return {
            left: !hasSelectedNeighbor(entry, entries, "left"),
            right: !hasSelectedNeighbor(entry, entries, "right")
        };
    });
}

/**
 * ［すべて消去］選択範囲のすべての罫線を消去する
 * @param {BorderTarget} target 罫線の適用対象
 * @returns {void}
 */
function clearAllBorders(target) {
    clearCellEdges(target.blockEntries, function () {
        return ALL_EDGE_FLAGS;
    });
}

// =========================================
// メイン処理 / Main
// =========================================

/**
 * 選択セルを調べてダイアログを開き、確定した罫線を適用する
 * @returns {void}
 */
function main() {
    var originalSelection = app.selection;
    var selectedEntries = collectSelectedCellEntries(originalSelection);
    if (selectedEntries.length === 0) {
        alert(getLabel("alert.noCellSelection"));
        return;
    }

    var state = {
        target: buildBorderTarget(selectedEntries),
        strokeUnit: getStrokeUnitInfo(),
        isWholeTableSelected: isWholeTableSelected(selectedEntries),
        previewed: false
    };

    app.selection = NothingEnum.NOTHING;

    var ui = buildDialog(state);
    bindDialogEvents(ui, state);
    restoreLastSettings(ui, state);

    addVersionFooter(ui.dlg);
    if (ui.dlg.show() === 1) {
        applyDialogSettings(ui, state);
    } else {
        clearPreview(state);
    }
    restoreSelection(originalSelection);
}

main();

})();
