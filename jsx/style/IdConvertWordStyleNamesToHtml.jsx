#target indesign
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("InDesign") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "InDesign向けのスクリプトです" : "This script is for InDesign");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.indesign.IdConvertWordStyleNamesToHtml
Meta-Default-language=ja
Name=Word の段落スタイル名を HTML 要素名に変換
Name[en]=Convert Word paragraph style names to HTML element names
Author=Masahiro Takano (@swwwitch)
Target-App=InDesign
Version=1.0.5
Release-Date=2026-09-20
Tags=style,スタイル
X-com.swwwitch-Script-Name=IdConvertWordStyleNamesToHtml
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdConvertWordStyleNamesToHtml.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdConvertWordStyleNamesToHtml.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdConvertWordStyleNamesToHtml.jsx
Description-BEGIN
[ja]
MS Word から取り込んだ段落スタイル名（Heading 1 / Normal / Quote など）を、対応する HTML 要素名（h1 / p / blockquote）へ一括でリネームします。
スタイルグループの中も再帰的にたどり、リネーム先の名前の段落スタイルがすでにある場合は、そのスタイルに置き換えて統合します。
[en]
Renames paragraph styles imported from MS Word (Heading 1 / Normal / Quote and the like) to the matching HTML element names (h1 / p / blockquote) in one pass.
Style groups are traversed recursively, and a style whose target name already exists in the document is merged into that existing style.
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
    "Version": "1.0.5",
    "Author": "Masahiro Takano (@swwwitch)",
    "Release-Date": "2026-09-20",
    "Name": "Word の段落スタイル名を HTML 要素名に変換",
    "X-com.swwwitch-Script-Name": "IdConvertWordStyleNamesToHtml",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdConvertWordStyleNamesToHtml.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdConvertWordStyleNamesToHtml.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdConvertWordStyleNamesToHtml.jsx"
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

    /*
     * Word のスタイル名 → HTML 要素名の対応表 / Word style name to HTML element name
     * キーは正規化後（小文字・半角スペース）の名前で比較する / Keys are compared after normalization
     * "Heading 1"〜"Heading 6" は下の正規表現で拾うため、ここには持たない / Heading 1-6 are matched by regex below
     */
    var STYLE_NAME_MAP = {
        /* 本文 / Body text */
        "normal": "p",
        "default paragraph style": "p",
        "body text": "p",
        "body text 2": "p",
        "no spacing": "p",

        /* 見出し / Headings */
        "title": "h1",
        "subtitle": "h2",
        "toc heading": "h1",

        /* 引用・リスト・キャプション / Quotes, lists and captions */
        "quote": "blockquote",
        "intense quote": "blockquote",
        "list paragraph": "li",
        "list bullet": "li",
        "list number": "li",
        "caption": "figcaption",

        /* ヘッダー・フッター / Header and footer */
        "header": "header",
        "footer": "footer",

        /* 文字装飾由来の名前 / Inline formatting names */
        "hyperlink": "a",
        "emphasis": "em",
        "strong": "strong"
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
            noDocument: { ja: "ドキュメントを開いてください。", en: "Please open a document." }
        },
        undo: {
            convertStyleNames: { ja: "Wordスタイル名をHTML要素名に変換", en: "Convert Word style names to HTML element names" }
        },
        report: {
            converted: { ja: "■変換: {n}件", en: "■Converted: {n}" },
            merged: { ja: "■統合: {n}件", en: "■Merged: {n}" },
            skipped: { ja: "■スキップ: {n}件", en: "■Skipped: {n}" },
            failed: { ja: "■エラー: {n}件", en: "■Errors: {n}" }
        },
        reason: {
            noMatch: { ja: "（対応なし）", en: " (no match)" },
            noChange: { ja: "（変更不要）", en: " (no change needed)" }
        }
    };

    // =========================================
    // 名前の変換 / Name conversion
    // =========================================

    /**
     * スタイル名を比較用に正規化する（小文字化・全角スペースを半角へ・連続空白の圧縮・前後の空白除去）
     * @param {string} styleName 元のスタイル名
     * @returns {string} 正規化した名前
     */
    function normalizeStyleName(styleName) {
        return styleName
            .toLowerCase()
            .replace(/　/g, " ")
            .replace(/\s+/g, " ")
            .replace(/^\s+|\s+$/g, "");
    }

    /**
     * Word のスタイル名に対応する HTML 要素名を返す
     * @param {string} originalName 元のスタイル名
     * @returns {string|null} HTML 要素名。対応がない場合は null
     */
    function toHtmlElementName(originalName) {
        var normalizedName = normalizeStyleName(originalName);

        if (STYLE_NAME_MAP.hasOwnProperty(normalizedName)) {
            return STYLE_NAME_MAP[normalizedName];
        }

        /* "heading 1"〜"heading 6"（スペースなしも許容） / Heading 1-6, with or without a space */
        var headingMatch = normalizedName.match(/^heading\s*([1-6])$/);
        return headingMatch ? "h" + headingMatch[1] : null;
    }

    /**
     * コンテナー直下から指定した名前の段落スタイルを取り出す
     * @param {Document|ParagraphStyleGroup} container ドキュメントまたは段落スタイルグループ
     * @param {string} styleName 探す名前
     * @param {ParagraphStyle} selfStyle 自分自身として除外するスタイル
     * @returns {ParagraphStyle|null} 見つかったスタイル。無ければ null
     */
    function pickStyleByName(container, styleName, selfStyle) {
        var candidateStyle = container.paragraphStyles.itemByName(styleName);

        if (!candidateStyle.isValid) return null;
        if (candidateStyle.id === selfStyle.id) return null;

        return candidateStyle;
    }

    /**
     * サブグループを再帰的にたどって指定した名前の段落スタイルを探す
     * @param {Document|ParagraphStyleGroup} container 探し始めるコンテナー
     * @param {string} styleName 探す名前
     * @param {ParagraphStyle} selfStyle 自分自身として除外するスタイル
     * @returns {ParagraphStyle|null} 最初に見つかったスタイル。無ければ null
     */
    function findStyleInGroups(container, styleName, selfStyle) {
        var styleGroups = container.paragraphStyleGroups.everyItem().getElements();

        for (var i = 0; i < styleGroups.length; i++) {
            var foundInGroup = pickStyleByName(styleGroups[i], styleName, selfStyle);
            if (foundInGroup) return foundInGroup;

            var foundInSubGroup = findStyleInGroups(styleGroups[i], styleName, selfStyle);
            if (foundInSubGroup) return foundInSubGroup;
        }

        return null;
    }

    /**
     * 統合先にできる既存の段落スタイルを探す（同じ階層 → ドキュメント直下 → サブグループの順）
     * @param {Document} activeDoc 対象ドキュメント
     * @param {Document|ParagraphStyleGroup} container 優先して探すコンテナー
     * @param {string} styleName 探す名前
     * @param {ParagraphStyle} selfStyle 自分自身として除外するスタイル
     * @returns {ParagraphStyle|null} 見つかったスタイル。無ければ null
     */
    function findExistingStyle(activeDoc, container, styleName, selfStyle) {
        return pickStyleByName(container, styleName, selfStyle)
            || pickStyleByName(activeDoc, styleName, selfStyle)
            || findStyleInGroups(activeDoc, styleName, selfStyle);
    }

    // =========================================
    // スタイルのリネーム / Renaming styles
    // =========================================

    /**
     * @typedef {object} RenameResult
     * @property {Array<string>} renamed リネームしたスタイルの記録
     * @property {Array<string>} merged 既存スタイルへ統合したスタイルの記録
     * @property {Array<string>} skipped 対象外としたスタイルの記録
     * @property {Array<string>} failed リネームに失敗したスタイルの記録
     */

    /**
     * 段落スタイル1つをリネーム、または同名の既存スタイルへ統合する
     * @param {Document} activeDoc 対象ドキュメント
     * @param {Document|ParagraphStyleGroup} container 親コンテナー
     * @param {ParagraphStyle} paragraphStyle 対象の段落スタイル
     * @param {RenameResult} renameResult 結果の記録先
     * @returns {void}
     */
    function renameOneStyle(activeDoc, container, paragraphStyle, renameResult) {
        var originalName = paragraphStyle.name;

        /* "[基本段落]" / "[No Paragraph Style]" など角かっこ始まりは対象外 / Skip bracketed built-in styles */
        if (originalName.indexOf("[") === 0) return;

        var htmlElementName = toHtmlElementName(originalName);

        if (htmlElementName === null) {
            renameResult.skipped.push(originalName + getLabel("reason.noMatch"));
            return;
        }

        if (htmlElementName === originalName) {
            renameResult.skipped.push(originalName + getLabel("reason.noChange"));
            return;
        }

        /* 同名のスタイルが既にあれば、それに置き換えて統合する / Merge into an existing style with the same name */
        var existingStyle = findExistingStyle(activeDoc, container, htmlElementName, paragraphStyle);

        try {
            if (existingStyle) {
                paragraphStyle.remove(existingStyle);
                renameResult.merged.push(originalName + " → " + htmlElementName);
            } else {
                paragraphStyle.name = htmlElementName;
                renameResult.renamed.push(originalName + " → " + htmlElementName);
            }
        } catch (e) {
            /* ロックされたスタイルなど、InDesign 側が変更を拒むことがある / InDesign may refuse the change */
            renameResult.failed.push(originalName + " : " + e.message);
        }
    }

    /**
     * コンテナー内の段落スタイルを再帰的に処理する
     * @param {Document} activeDoc 対象ドキュメント
     * @param {Document|ParagraphStyleGroup} container ドキュメントまたは段落スタイルグループ
     * @param {RenameResult} renameResult 結果の記録先
     * @returns {void}
     */
    function renameStylesInContainer(activeDoc, container, renameResult) {
        /* サブグループを先に処理 / Process subgroups first */
        var styleGroups = container.paragraphStyleGroups.everyItem().getElements();
        for (var i = 0; i < styleGroups.length; i++) {
            renameStylesInContainer(activeDoc, styleGroups[i], renameResult);
        }

        /* 処理中に並び順が変わっても影響しないよう、先に配列へ取り出す / Snapshot before processing */
        var stylesInContainer = container.paragraphStyles.everyItem().getElements();
        for (var j = 0; j < stylesInContainer.length; j++) {
            renameOneStyle(activeDoc, container, stylesInContainer[j], renameResult);
        }
    }

    // =========================================
    // 結果レポート / Result report
    // =========================================

    /**
     * 見出し1行と明細をまとめた1セクション分の文字列を作る
     * @param {string} labelKey 見出しラベルのドット区切りキー
     * @param {Array<string>} entryLines 明細行
     * @returns {string} 見出しと明細を連結した文字列
     */
    function buildReportSection(labelKey, entryLines) {
        var headingLine = getLabel(labelKey, { n: entryLines.length });
        return entryLines.length > 0 ? headingLine + "\n" + entryLines.join("\n") : headingLine;
    }

    /**
     * 実行結果をアラート用の文字列にまとめる
     * @param {RenameResult} renameResult 集計結果
     * @returns {string} レポート文字列
     */
    function buildReport(renameResult) {
        var reportSections = [buildReportSection("report.converted", renameResult.renamed)];

        if (renameResult.merged.length > 0) {
            reportSections.push(buildReportSection("report.merged", renameResult.merged));
        }
        if (renameResult.skipped.length > 0) {
            reportSections.push(buildReportSection("report.skipped", renameResult.skipped));
        }
        if (renameResult.failed.length > 0) {
            reportSections.push(buildReportSection("report.failed", renameResult.failed));
        }

        return reportSections.join("\n\n");
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * ドキュメント内の段落スタイル名を HTML 要素名へ変換する
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }

        var activeDoc = app.activeDocument;
        var renameResult = { renamed: [], merged: [], skipped: [], failed: [] };

        /* Undo 可能な1操作としてまとめる / Group into a single undo step */
        app.doScript(
            function () {
                renameStylesInContainer(activeDoc, activeDoc, renameResult);
            },
            ScriptLanguage.JAVASCRIPT,
            undefined,
            UndoModes.ENTIRE_SCRIPT,
            getLabel("undo.convertStyleNames")
        );

        alert(buildReport(renameResult));
    }

    main();

})();
