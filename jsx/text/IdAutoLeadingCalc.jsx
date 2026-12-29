#target indesign
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("InDesign") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "InDesign向けのスクリプトです" : "This script is for InDesign");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.indesign.IdAutoLeadingCalc
Meta-Default-language=ja
Name=行送りを自動行送り（％指定）に切り替える
Name[en]=Convert fixed leading to auto leading
Author=Masahiro Takano (@swwwitch)
Target-App=InDesign
Version=1.0.4
Release-Date=2026-07-09
Tags=text,テキスト
X-com.swwwitch-Script-Name=IdAutoLeadingCalc
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdAutoLeadingCalc.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdAutoLeadingCalc.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/indesign-scripts/blob/main/jsx/text/IdAutoLeadingCalc.jsx
Description-BEGIN
[ja]
選択テキストの現在の行送り（絶対値）と文字サイズから行送り％を段落ごとに逆算し、自動行送りに切り替えます。
[en]
Derives the leading percentage of each paragraph from its current absolute leading and font size, then switches it to auto leading.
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
    "Version": "1.0.4",
    "Author": "Masahiro Takano (@swwwitch)",
    "Release-Date": "2026-07-09",
    "Name": "行送りを自動行送り（％指定）に切り替える",
    "X-com.swwwitch-Script-Name": "IdAutoLeadingCalc",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdAutoLeadingCalc.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdAutoLeadingCalc.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/indesign-scripts/blob/main/jsx/text/IdAutoLeadingCalc.jsx"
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

/* 逆算した行送り％の丸め桁数（小数第 1 位）/ Rounding of the back-calculated leading percentage (1 decimal) */
var LEADING_PERCENT_ROUND_FACTOR = 10;

/* テキストとして扱う選択の型 / Selection types treated as text */
var TEXT_SELECTION_TYPES = {
    InsertionPoint: true, Character: true, Word: true, Line: true,
    TextStyleRange: true, Paragraph: true, TextColumn: true, Text: true
};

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
        noDocument:  { ja: "ドキュメントを開いてください。", en: "Please open a document." },
        noSelection: { ja: "テキストが選択されていません。", en: "No text is selected." }
    },
    undo: {
        applyAutoLeading: { ja: "自動行送りに変換", en: "Convert to Auto Leading" }
    }
};

// =========================================
// 段落の収集 / Paragraph collection
// =========================================

/**
 * オブジェクトの型名を安全に取得する
 * @param {object} targetObject 対象オブジェクト
 * @returns {string} 型名。取得できない場合は空文字
 */
function getConstructorName(targetObject) {
    try {
        return (targetObject && targetObject.constructor) ? targetObject.constructor.name : "";
    } catch (e) {
        return "";
    }
}

/**
 * 選択がテキスト（キャレット・文字範囲）かどうかを判定する
 * @param {object} selectionItem 選択オブジェクト
 * @returns {boolean} テキスト上の選択なら true
 */
function isTextSelection(selectionItem) {
    if (selectionItem == null) return false;
    return TEXT_SELECTION_TYPES[selectionItem.constructor.name] === true;
}

/**
 * テキストオブジェクトの段落を対象配列へ追加する
 * @param {object} textObject paragraphs を持つテキストオブジェクト
 * @param {Array<Paragraph>} paragraphTargets 追加先の配列
 * @returns {void}
 */
function addParagraphs(textObject, paragraphTargets) {
    try {
        var paragraphs = textObject.paragraphs;
        for (var i = 0; i < paragraphs.length; i++) {
            paragraphTargets.push(paragraphs[i]);
        }
    } catch (e) {}
}

/**
 * 選択項目 1 つから対象の段落を収集する
 * @param {object} selectionItem 選択オブジェクト
 * @param {Array<Paragraph>} paragraphTargets 追加先の配列
 * @returns {void}
 */
function collectParagraphsFromItem(selectionItem, paragraphTargets) {
    if (!selectionItem) return;
    var typeName = getConstructorName(selectionItem);

    /* テキスト編集モード：選択が触れている段落全体が対象 / Text-edit mode: every touched paragraph */
    if (isTextSelection(selectionItem)) {
        addParagraphs(selectionItem, paragraphTargets);
        return;
    }

    /* 選択ツールでのフレーム選択：そのフレームの本文が対象 / A selected frame contributes its own text */
    if (typeName === "TextFrame") {
        try {
            if (selectionItem.texts.length > 0) addParagraphs(selectionItem.texts[0], paragraphTargets);
        } catch (e) {}
        return;
    }

    /* グループは内部（ネスト含む）の全テキストフレームが対象 / A group contributes every nested text frame */
    if (typeName === "Group") {
        try {
            var innerItems = selectionItem.allPageItems;
            for (var i = 0; i < innerItems.length; i++) {
                if (getConstructorName(innerItems[i]) === "TextFrame" && innerItems[i].texts.length > 0) {
                    addParagraphs(innerItems[i].texts[0], paragraphTargets);
                }
            }
        } catch (e) {}
        return;
    }

    /* 長方形などテキストを保持し得る図形フレーム / Rectangles and similar shapes that may hold text */
    try {
        if (selectionItem.texts && selectionItem.texts.length > 0 && selectionItem.texts[0].contents.length > 0) {
            addParagraphs(selectionItem.texts[0], paragraphTargets);
        }
    } catch (e) {}
}

// =========================================
// 自動行送りの適用 / Auto-leading
// =========================================

/**
 * 1 段落の行送り％を逆算し、自動行送りとして適用する
 * @param {Paragraph} paragraph 対象の段落
 * @returns {void}
 */
function applyAutoLeadingToParagraph(paragraph) {
    try {
        if (paragraph.characters.length === 0) return;

        var firstCharacter = paragraph.characters[0];
        var pointSize      = firstCharacter.pointSize;
        var leadingValue   = firstCharacter.leading;

        /* すでに自動行送りなら逆算できないためスキップ / Already Auto: nothing to back-calculate */
        if (leadingValue === Leading.AUTO) return;

        var leadingInPoints = Number(leadingValue);
        if (isNaN(pointSize) || pointSize <= 0 || isNaN(leadingInPoints) || leadingInPoints <= 0) return;

        var leadingPercent = Math.round((leadingInPoints / pointSize) * 100 * LEADING_PERCENT_ROUND_FACTOR) /
            LEADING_PERCENT_ROUND_FACTOR;

        paragraph.autoLeading = leadingPercent;
        paragraph.leading = Leading.AUTO;

        /* 行送りの基準は仮想ボディの上／右に固定 / Fix the leading basis to the top/right of the virtual body */
        paragraph.leadingModel = LeadingModel.LEADING_MODEL_AKI_BELOW;
    } catch (e) {}
}

// =========================================
// メイン処理 / Main
// =========================================

/**
 * 選択テキストの各段落を自動行送りへ変換する
 * @returns {void}
 */
function main() {
    if (app.documents.length === 0) {
        alert(getLabel(LABELS.alert.noDocument));
        return;
    }

    var selectionItems = app.selection;
    if (!selectionItems || selectionItems.length === 0) {
        alert(getLabel(LABELS.alert.noSelection));
        return;
    }

    var paragraphTargets = [];
    for (var i = 0; i < selectionItems.length; i++) {
        collectParagraphsFromItem(selectionItems[i], paragraphTargets);
    }

    if (paragraphTargets.length === 0) {
        alert(getLabel(LABELS.alert.noSelection));
        return;
    }

    for (var j = 0; j < paragraphTargets.length; j++) {
        applyAutoLeadingToParagraph(paragraphTargets[j]);
    }

    /* 文字パネルの表示を更新するため、いったん選択を解除して同じ選択を選び直す
       / Deselect and re-select so the Character panel refreshes its cached values */
    try {
        app.select(NothingEnum.NOTHING);
        app.select(selectionItems);
    } catch (e) {}
}

/* 一括で取り消せるように doScript でまとめて実行 / Run through doScript so the whole run is a single undo step */
app.doScript(main, ScriptLanguage.JAVASCRIPT, undefined, UndoModes.ENTIRE_SCRIPT, getLabel(LABELS.undo.applyAutoLeading));

})();
