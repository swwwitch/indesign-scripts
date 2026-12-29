#target indesign
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("InDesign") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "InDesign向けのスクリプトです" : "This script is for InDesign");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.indesign.IdAutoParagraphStyleGenerator
Meta-Default-language=ja
Name=書式の組み合わせから段落スタイルを自動生成
Name[en]=Generate paragraph styles from formatting
Author=Masahiro Takano (@swwwitch)
Target-App=InDesign
Version=3.4.4
Release-Date=2026-02-13
Tags=style,スタイル
X-com.swwwitch-Script-Name=IdAutoParagraphStyleGenerator
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdAutoParagraphStyleGenerator.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdAutoParagraphStyleGenerator.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdAutoParagraphStyleGenerator.jsx
Description-BEGIN
[ja]
［基本段落］などスタイル未設定の段落をフォント・サイズ・行送りごとにまとめ、段落スタイルを自動生成して適用します。
[en]
Groups unstyled paragraphs such as \[Basic Paragraph\] by font, size and leading, then generates and applies paragraph styles for them.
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
    "Version": "3.4.4",
    "Author": "Masahiro Takano (@swwwitch)",
    "Release-Date": "2026-02-13",
    "Name": "書式の組み合わせから段落スタイルを自動生成",
    "X-com.swwwitch-Script-Name": "IdAutoParagraphStyleGenerator",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdAutoParagraphStyleGenerator.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdAutoParagraphStyleGenerator.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdAutoParagraphStyleGenerator.jsx"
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

/* 自動生成の対象とする段落スタイル名 / Paragraph style names treated as "unstyled" */
var TARGET_STYLE_NAMES = ["[基本段落]", "基本段落", "[Basic Paragraph]", "No Paragraph Style"];

/* 生成する段落スタイル名の接頭辞 / Prefix of the generated paragraph style names */
var GENERATED_STYLE_PREFIX = "AutoStyle_";

/* グループ判定に使う丸め幅（pt）と、スタイル名に出す表示の丸め幅 / Rounding step for grouping (pt) and for the displayed size label */
var GROUPING_ROUND_STEP = 0.01;
var SIZE_LABEL_ROUND_STEP = 0.1;

// =========================================
// 単位換算 / Unit conversion
// =========================================

var POINTS_PER_MM = 72 / 25.4;
var POINTS_PER_Q  = POINTS_PER_MM * 0.25;  /* 1Q = 0.25mm */
var POINTS_PER_H  = POINTS_PER_Q;          /* 1H = 0.25mm（和文組版の H）/ 1H = 0.25mm (Japanese typesetting) */

/**
 * 単位が Q かどうかを判定する
 * @param {MeasurementUnits} unitEnum 判定する単位
 * @returns {boolean} Q なら true
 */
function isUnitQ(unitEnum) {
    try {
        return unitEnum === MeasurementUnits.Q;
    } catch (e) {
        return false;
    }
}

/**
 * 単位が H かどうかを判定する
 * @param {MeasurementUnits} unitEnum 判定する単位
 * @returns {boolean} H なら true
 */
function isUnitH(unitEnum) {
    try {
        if (typeof MeasurementUnits.HA !== "undefined" && unitEnum === MeasurementUnits.HA) return true;
    } catch (e) {}
    return false;
}

/**
 * 現在の単位の数値をポイントへ正規化する
 * @param {number} value 現在の単位での数値
 * @param {MeasurementUnits} unitEnum 現在の単位
 * @returns {number} ポイント値
 */
function convertToPoints(value, unitEnum) {
    if (typeof value !== "number") return value;
    if (isUnitQ(unitEnum)) return value * POINTS_PER_Q;
    if (isUnitH(unitEnum)) return value * POINTS_PER_H;
    return value; /* pt 前提 / Assume points */
}

/**
 * ポイント値を現在の単位の数値へ戻す
 * @param {number} pointValue ポイント値
 * @param {MeasurementUnits} unitEnum 現在の単位
 * @returns {number} 現在の単位での数値
 */
function convertFromPoints(pointValue, unitEnum) {
    if (typeof pointValue !== "number") return pointValue;
    if (isUnitQ(unitEnum)) return pointValue / POINTS_PER_Q;
    if (isUnitH(unitEnum)) return pointValue / POINTS_PER_H;
    return pointValue; /* pt 前提 / Assume points */
}

/**
 * 指定した刻みで数値を丸める
 * @param {number} value 対象の数値
 * @param {number} step 丸めの刻み
 * @returns {number} 丸めた数値
 */
function roundToStep(value, step) {
    return Math.round(value / step) * step;
}

/**
 * 環境設定［単位と増減値］＞［テキストサイズ］の単位を取得する
 * @param {Document} targetDoc 対象ドキュメント
 * @returns {MeasurementUnits|null} テキストサイズの単位。取得できない場合は null
 */
function getTextSizeUnit(targetDoc) {
    try {
        return targetDoc.viewPreferences.textSizeMeasurementUnits;
    } catch (e) {
        return null;
    }
}

/**
 * 環境設定［単位と増減値］＞［組版］の単位を取得する
 * @param {Document} targetDoc 対象ドキュメント
 * @returns {MeasurementUnits|null} 組版の単位。取得できない場合は null
 */
function getTypographicUnit(targetDoc) {
    try {
        return targetDoc.viewPreferences.typographicMeasurementUnits;
    } catch (e) {
        return null;
    }
}

/**
 * ポイント値からスタイル名に使うサイズ表記を作る
 * @param {number} pointValue ポイント値
 * @param {MeasurementUnits} unitEnum テキストサイズの単位
 * @returns {{value: string, suffix: string}} 表示用の数値と単位サフィックス
 */
function formatSizeLabelFromPoints(pointValue, unitEnum) {
    if (isUnitQ(unitEnum)) {
        var quarterMillimeters = roundToStep(pointValue / POINTS_PER_Q, SIZE_LABEL_ROUND_STEP);
        return { value: (Math.round(quarterMillimeters * 10) / 10).toString(), suffix: "Q" };
    }
    var roundedPoints = roundToStep(pointValue, SIZE_LABEL_ROUND_STEP);
    return { value: (Math.round(roundedPoints * 10) / 10).toString(), suffix: "pt" };
}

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

var LABELS = {
    alert: {
        noDocument:   { ja: "ドキュメントを開いてください。", en: "Please open a document." },
        noTarget:     { ja: "対象となる段落が見つかりませんでした。", en: "No target paragraph was found." },
        skippedNote:  { ja: "\n（書式混在によりスキップした段落: ", en: "\n(Paragraphs skipped due to mixed formatting: " },
        doneTitle:    { ja: "完了しました。", en: "Done." },
        createdCount: { ja: "\n作成したスタイル数: ", en: "\nStyles created: " },
        appliedCount: { ja: "\n適用した段落数: ", en: "\nParagraphs styled: " },
        skippedCount: { ja: "\n\n※書式混在でスキップ: ", en: "\n\nSkipped (mixed formatting): " }
    },
    undo: {
        generateStyles: { ja: "段落スタイル自動整理", en: "Generate Paragraph Styles" }
    }
};

// =========================================
// ユーティリティ / Utilities
// =========================================

/**
 * オブジェクトが空かどうかを判定する
 * @param {object} targetObject 判定するオブジェクト
 * @returns {boolean} 自前のプロパティが 1 つもなければ true
 */
function isObjectEmpty(targetObject) {
    for (var propertyName in targetObject) {
        if (targetObject.hasOwnProperty(propertyName)) return false;
    }
    return true;
}

/**
 * 段落スタイル名が自動生成の対象かどうかを判定する
 * @param {string} styleName 段落スタイル名
 * @returns {boolean} 対象なら true
 */
function isTargetStyleName(styleName) {
    for (var i = 0; i < TARGET_STYLE_NAMES.length; i++) {
        if (styleName === TARGET_STYLE_NAMES[i]) return true;
    }
    return false;
}

/**
 * 既存スタイルと重複しないスタイル名を作る
 * @param {Document} targetDoc 対象ドキュメント
 * @param {string} baseStyleName 基準となるスタイル名
 * @returns {string} 重複しないスタイル名
 */
function makeUniqueStyleName(targetDoc, baseStyleName) {
    var uniqueStyleName = baseStyleName;
    var duplicateIndex = 2;
    while (targetDoc.paragraphStyles.itemByName(uniqueStyleName).isValid) {
        uniqueStyleName = baseStyleName + "_" + duplicateIndex;
        duplicateIndex++;
    }
    return uniqueStyleName;
}

// =========================================
// 段落の収集 / Paragraph collection
// =========================================

/**
 * 対象段落をフォント・サイズ・行送りごとにまとめる
 * @param {Document} targetDoc 対象ドキュメント
 * @param {MeasurementUnits} textSizeUnit テキストサイズの単位
 * @param {MeasurementUnits} typographicUnit 組版の単位
 * @returns {{groups: object, skippedCount: number}} グループと、書式混在でスキップした段落数
 */
function collectParagraphGroups(targetDoc, textSizeUnit, typographicUnit) {
    var styleGroups  = {};
    var skippedCount = 0;

    for (var i = 0; i < targetDoc.stories.length; i++) {
        var story = targetDoc.stories[i];

        for (var j = 0; j < story.paragraphs.length; j++) {
            var paragraph = story.paragraphs[j];
            if (!isTargetStyleName(paragraph.appliedParagraphStyle.name)) continue;

            var fontFamilyName = paragraph.appliedFont.name;
            var fontStyleName  = paragraph.fontStyle;

            /* pointSize / leading は現在の単位での数値になり得るため pt に正規化 / Normalize to points; these can be in the current unit */
            var pointSizeInPoints = convertToPoints(paragraph.pointSize, textSizeUnit);
            var leadingInPoints   = paragraph.leading;
            if (leadingInPoints !== Leading.AUTO) {
                leadingInPoints = convertToPoints(leadingInPoints, typographicUnit);
            }

            /* 段落内で書式が混在していると数値以外が返るためスキップ / Mixed formatting yields non-numeric values, so skip */
            if (typeof pointSizeInPoints !== "number" ||
                (leadingInPoints !== Leading.AUTO && typeof leadingInPoints !== "number")) {
                skippedCount++;
                continue;
            }

            /* 浮動小数の揺れで別グループにならないよう正規化 / Normalize so float noise does not split groups */
            var normalizedPointSize = roundToStep(pointSizeInPoints, GROUPING_ROUND_STEP);
            var normalizedLeading   = (leadingInPoints === Leading.AUTO)
                ? Leading.AUTO
                : roundToStep(leadingInPoints, GROUPING_ROUND_STEP);
            var leadingKeyPart = (leadingInPoints === Leading.AUTO) ? "Auto" : normalizedLeading;

            var groupKey = fontFamilyName + "_" + fontStyleName + "_" + normalizedPointSize + "_" + leadingKeyPart;

            if (!styleGroups[groupKey]) {
                styleGroups[groupKey] = {
                    appliedFont: paragraph.appliedFont,
                    fontStyle: fontStyleName,
                    pointSizeInPoints: normalizedPointSize,
                    leadingInPoints: normalizedLeading,
                    paragraphs: []
                };
            }
            styleGroups[groupKey].paragraphs.push(paragraph);
        }
    }

    return { groups: styleGroups, skippedCount: skippedCount };
}

// =========================================
// メイン処理 / Main
// =========================================

if (app.documents.length === 0) {
    alert(getLabel(LABELS.alert.noDocument));
    return;
}

var activeDoc       = app.activeDocument;
var textSizeUnit    = getTextSizeUnit(activeDoc);
var typographicUnit = getTypographicUnit(activeDoc);

var collectResult = collectParagraphGroups(activeDoc, textSizeUnit, typographicUnit);
var styleGroups   = collectResult.groups;
var skippedCount  = collectResult.skippedCount;

if (isObjectEmpty(styleGroups)) {
    var noTargetMessage = getLabel(LABELS.alert.noTarget);
    if (skippedCount > 0) {
        noTargetMessage += getLabel(LABELS.alert.skippedNote) + skippedCount + ")";
    }
    alert(noTargetMessage);
    return;
}

var createdStyleCount   = 0;
var appliedParagraphCount = 0;

app.doScript(function () {
    for (var groupKey in styleGroups) {
        if (!styleGroups.hasOwnProperty(groupKey)) continue;

        var styleGroup = styleGroups[groupKey];

        /* テキストサイズ単位に連動したスタイル名を作る / Build a style name that follows the text-size unit */
        var sizeLabel = formatSizeLabelFromPoints(styleGroup.pointSizeInPoints, textSizeUnit);
        var baseStyleName = GENERATED_STYLE_PREFIX + (createdStyleCount + 1) + "_" + sizeLabel.value + sizeLabel.suffix;

        var newParagraphStyle = activeDoc.paragraphStyles.add({
            name: makeUniqueStyleName(activeDoc, baseStyleName),
            appliedFont: styleGroup.appliedFont,
            fontStyle: styleGroup.fontStyle,
            pointSize: convertFromPoints(styleGroup.pointSizeInPoints, textSizeUnit),
            leading: (styleGroup.leadingInPoints === Leading.AUTO)
                ? Leading.AUTO
                : convertFromPoints(styleGroup.leadingInPoints, typographicUnit)
        });

        for (var i = 0; i < styleGroup.paragraphs.length; i++) {
            try {
                /* 第 2 引数 true でオーバーライドを消去 / Pass true to clear overrides */
                styleGroup.paragraphs[i].applyParagraphStyle(newParagraphStyle, true);
                appliedParagraphCount++;
            } catch (e) {}
        }
        createdStyleCount++;
    }
}, ScriptLanguage.JAVASCRIPT, undefined, UndoModes.ENTIRE_SCRIPT, getLabel(LABELS.undo.generateStyles));

var resultMessage = getLabel(LABELS.alert.doneTitle) +
    getLabel(LABELS.alert.createdCount) + createdStyleCount +
    getLabel(LABELS.alert.appliedCount) + appliedParagraphCount;

if (skippedCount > 0) {
    resultMessage += getLabel(LABELS.alert.skippedCount) + skippedCount;
}

alert(resultMessage);

})();
