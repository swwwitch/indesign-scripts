#target indesign

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.indesign.IdDeleteBlankPages
Meta-Default-language=ja
Name=白ページを削除
Name[en]=Delete blank pages
Author=Masahiro Takano (@swwwitch)
Target-App=InDesign
Version=1.0.0
Release-Date=2026-12-13
Tags=page,ページ
X-com.swwwitch-Script-Name=IdDeleteBlankPages
X-com.swwwitch-Updated=2026-12-13
X-com.swwwitch-README-JA=https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdDeleteBlankPages.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdDeleteBlankPages.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdDeleteBlankPages.jsx
Description-BEGIN
[ja]
現在のドキュメントで、親ページのオブジェクトのほかにオブジェクトがないページを削除します。
[en]
Deletes the pages of the active document that have no objects other than their parent page items.
Description-END
SCRIPTMETA-END
*/

/*
### 注意
- オーバーライドした親ページのオブジェクトは、ページのオブジェクトとして数えます（そのページは残します）
- 非表示・ロックしたレイヤーのオブジェクトも数えます
- ペーストボードにオブジェクトがある見開きは、すべてのページが対象でも残します
- すべてのページが対象のときは、先頭のページを残します

### Notes
- Overridden parent page items count as page objects (the page is kept)
- Objects on hidden or locked layers count too
- A spread with objects on its pasteboard is kept even when all of its pages qualify
- When every page qualifies, the first page is kept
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
    "Release-Date": "2026-12-13",
    "Name": "白ページを削除",
    "X-com.swwwitch-Script-Name": "IdDeleteBlankPages",
    "X-com.swwwitch-Updated": "2026-12-13",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdDeleteBlankPages.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdDeleteBlankPages.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdDeleteBlankPages.jsx"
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
            noDocument:   { ja: "ドキュメントを開いてから実行してください。", en: "Open a document first." },
            noBlankPages: { ja: "親ページのオブジェクトのほかにオブジェクトがないページはありません。", en: "There are no pages without objects other than parent page items." },
            errorOccurred: { ja: "エラーが発生しました: ", en: "An error occurred: " }
        },
        confirm: {
            deletePages:   { ja: "%1 ページを削除します。", en: "%1 page(s) will be deleted." },
            pageList:      { ja: "ページ", en: "Pages" },
            moreSuffix:    { ja: "ほか %1 ページ", en: "and %1 more" },
            keptPasteboard: { ja: "ペーストボードにオブジェクトがある見開きの %1 ページは残します。", en: "%1 page(s) are kept because their spread has objects on the pasteboard." },
            keptFirstPage: { ja: "すべてのページが対象のため、先頭のページは残します。", en: "Every page qualifies, so the first page is kept." },
            proceed:       { ja: "削除しますか？", en: "Delete them?" }
        },
        undo: {
            deletePages: { ja: "白ページを削除", en: "Delete Blank Pages" }
        }
    };

    /* 確認に並べるページ名の上限 / Maximum number of page names listed in the confirmation */
    var MAX_LISTED_PAGE_NAMES = 30;

    // =========================================
    // 対象の判定 / Finding the pages
    // =========================================

    /**
     * 親ページのオブジェクトのほかにオブジェクトがないページを集める。
     * page.pageItems にはオーバーライドしていない親ページのオブジェクトは入らないので、0 個なら対象
     * @param {Document} targetDoc - 対象のドキュメント
     * @returns {{pages: Page[], keptByPasteboard: number, keptFirstPage: boolean}} 削除するページ（ドキュメントの並び順）と、残した理由ごとの数
     */
    function collectBlankPages(targetDoc) {
        var result = { pages: [], keptByPasteboard: 0, keptFirstPage: false };
        var spreads = targetDoc.spreads.everyItem().getElements();
        for (var i = 0; i < spreads.length; i++) {
            var spreadPages = spreads[i].pages.everyItem().getElements();
            var blankPages = [];
            for (var j = 0; j < spreadPages.length; j++) {
                if (spreadPages[j].pageItems.length === 0) blankPages.push(spreadPages[j]);
            }
            if (blankPages.length === 0) continue;
            /* 見開きのページがすべて空なら、見開きのオブジェクトはペーストボードの上のもの。ページを消すと見開きごと消えるので残す
               If every page of the spread is empty, any spread items sit on the pasteboard; removing the pages would remove them with the spread */
            if (blankPages.length === spreadPages.length && spreads[i].pageItems.length > 0) {
                result.keptByPasteboard += blankPages.length;
                continue;
            }
            for (var k = 0; k < blankPages.length; k++) result.pages.push(blankPages[k]);
        }
        /* ドキュメントは1ページ以上必要 / A document needs at least one page */
        if (result.pages.length > 0 && result.pages.length === targetDoc.pages.length) {
            result.pages.shift();
            result.keptFirstPage = true;
        }
        return result;
    }

    // =========================================
    // 確認 / Confirmation
    // =========================================

    /**
     * 削除の確認の文面を作る
     * @param {{pages: Page[], keptByPasteboard: number, keptFirstPage: boolean}} found - collectBlankPages の結果
     * @returns {string} 確認の文面
     */
    function buildConfirmMessage(found) {
        var pageNames = [];
        var listedCount = Math.min(found.pages.length, MAX_LISTED_PAGE_NAMES);
        for (var i = 0; i < listedCount; i++) pageNames.push(found.pages[i].name);
        var pageListText = pageNames.join(", ");
        if (found.pages.length > listedCount) pageListText += " " + getLabel("confirm.moreSuffix", [found.pages.length - listedCount]);

        var lines = [getLabel("confirm.deletePages", [found.pages.length]), labelValueText("confirm.pageList", pageListText)];
        if (found.keptByPasteboard > 0) lines.push("", getLabel("confirm.keptPasteboard", [found.keptByPasteboard]));
        if (found.keptFirstPage) lines.push("", getLabel("confirm.keptFirstPage"));
        lines.push("", getLabel("confirm.proceed"));
        return lines.join("\n");
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * ページを後ろから削除する（前から消すと見開きの組み替えで並びが動くため）
     * @param {Page[]} pages - 削除するページ（ドキュメントの並び順）
     * @returns {void}
     */
    function removePages(pages) {
        for (var i = pages.length - 1; i >= 0; i--) pages[i].remove();
    }

    /**
     * 対象のページを探し、確認してから削除する
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }
        var targetDoc = app.activeDocument;
        var found = collectBlankPages(targetDoc);
        if (found.pages.length === 0) {
            var noneMessage = getLabel("alert.noBlankPages");
            if (found.keptByPasteboard > 0) noneMessage += "\n\n" + getLabel("confirm.keptPasteboard", [found.keptByPasteboard]);
            alert(noneMessage);
            return;
        }
        /* 削除の確認は［いいえ］を既定にする / Default to No for a destructive action */
        if (!confirm(buildConfirmMessage(found), true)) return;

        /* 1回の取り消しで戻せるように doScript でまとめる / One undo step for the whole deletion */
        app.doScript(function () {
            removePages(found.pages);
        }, ScriptLanguage.JAVASCRIPT, undefined, UndoModes.ENTIRE_SCRIPT, getLabel("undo.deletePages"));
    }

    try {
        main();
    } catch (e) {
        alert(getLabel("alert.errorOccurred") + e);
    }

})();
