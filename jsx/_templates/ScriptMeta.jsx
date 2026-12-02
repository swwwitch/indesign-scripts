#target indesign

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.indesign.ScriptMeta
Meta-Default-language=ja
Name=SCRIPTMETA から基本情報を読む部品
Name[en]=Read the basic info from SCRIPTMETA
Author=Masahiro Takano (@swwwitch)
Target-App=InDesign
Version=1.1.0
Release-Date=2026-11-21
Tags=misc,その他
X-com.swwwitch-Script-Name=ScriptMeta
X-com.swwwitch-Updated=2026-12-02
Description-BEGIN
[ja]
スクリプト先頭の SCRIPTMETA を実行時に読み、SCRIPT_NAME・SCRIPT_VERSION などの基本情報の変数を用意する再利用テンプレートです。SCRIPTMETA が削られたときは、コードに持つ写しの値を使います。
[en]
A reusable template that reads the SCRIPTMETA block at the top of the script at run time and sets up the basic info variables such as SCRIPT_NAME and SCRIPT_VERSION. When SCRIPTMETA has been removed, it uses the values from a copy kept in the code.
Description-END
SCRIPTMETA-END
*/

// 【移植手順 / How to port】
// 1. スクリプトの先頭に SCRIPTMETA を書く（既存のスクリプトからコピーして Script-ID・Name・Version・
//    X-com.swwwitch-Script-Name などを書き換える）。Name・Name[en]・Tags・Source-URL は helpers/sync-scriptmeta.py が入れる
// 2. 「（再利用パーツ）」の行から「ここまで」の行までをまるごと、IIFE の外（スクリプトの最上位）の
//    「基本情報 / Basic info」の区切りの下に貼る。中身は helpers/sync-scriptmeta.py がこのファイルに合わせて書き直し、
//    SCRIPT_META_COPY にそのスクリプトの SCRIPTMETA の値を入れる（コードで新しい項目を読むなら、ツールの COPY_KEYS に足す）
// 3. SCRIPT_NAME（設定の保存名・ダイアログの位置のキー）や SCRIPT_VERSION（VersionFooter）はこれまでどおり使える
// 4. バージョン・更新日・説明を変えるときは SCRIPTMETA の Version・X-com.swwwitch-Updated・Description を書き換える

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
    "Version": "1.1.0",
    "Author": "Masahiro Takano (@swwwitch)",
    "Release-Date": "2026-11-21",
    "Name": "SCRIPTMETA から基本情報を読む部品",
    "X-com.swwwitch-Script-Name": "ScriptMeta",
    "X-com.swwwitch-Updated": "2026-12-02"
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
    alert(SCRIPT_NAME + " " + SCRIPT_VERSION + "\n" + SCRIPT_DESCRIPTION_JA + "\n" + SCRIPT_UPDATED);
})();
