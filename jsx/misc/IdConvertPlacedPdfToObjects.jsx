#target indesign
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("InDesign") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "InDesign向けのスクリプトです" : "This script is for InDesign");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.indesign.IdConvertPlacedPdfToObjects
Meta-Default-language=ja
Name=配置した PDF・AI ファイルをオブジェクトに変換
Name[en]=Convert a Placed PDF or AI File to Objects
Author=Masahiro Takano (@swwwitch)
Target-App=InDesign
Version=1.6.1
Release-Date=2026-12-12
Tags=misc,その他
X-com.swwwitch-Script-Name=IdConvertPlacedPdfToObjects
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdConvertPlacedPdfToObjects.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdConvertPlacedPdfToObjects.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/indesign-scripts/blob/main/jsx/misc/IdConvertPlacedPdfToObjects.jsx
Description-BEGIN
[ja]
リンク配置した PDF の1ページ、または AI ファイルの1つのアートボードを、Illustrator で読み込んで、InDesign のパス・画像・編集できるテキストに置き換えます。位置と見た目は配置したときと同じにします。
[en]
Reads one page of a linked PDF, or one artboard of a linked AI file, in Illustrator and rebuilds it in InDesign as paths, images and editable text, keeping the placed position and appearance.
Description-END
SCRIPTMETA-END
*/

/*
### 注意 / Notes
- Illustrator が必要です（InDesign と同じ世代を優先して使います）。文字化けの読み直しと、アウトラインになった文字をテキストに戻す処理は macOS だけです
- AI ファイルは［PDF 互換ファイルを作成］をオンにして保存したものだけが対象です。Illustrator のドキュメントとして開き、効果を読むための写しを作業用のフォルダーに保存して、閉じたあと削除します（元のファイルは変更しません）
- AI ファイルにリンク配置された画像は、元のファイルがあり回転・シアー・反転がなければ、PNG にせず元の画像ファイルで配置します
- 左揃えの本文は1行目の字下げで段落を分け、右端まで届いた行は改行せずにつないで InDesign で折り返します。空白だけのテキストは作りません
- カーニング（方式と手動の値）・プロポーショナルメトリクス・文字ツメ・文字前後のアキ・文字組みアキ量設定は再現します。約物半角・ツメ組みは同じ組み方の設定をドキュメントに作り、InDesign のドキュメントにないカスタムの設定は「行末約物半角」にします
- AI ファイルのドロップシャドウは InDesign のドロップシャドウにし、ほかの効果・複数の塗り・線・ブラシはアピアランスを分割してパスで作ります（ぼけた効果は画像）。テキストは分割しません。スレッドテキストはフレームをつないで作ります
- 角丸長方形は長方形にして角オプションで丸め、「角を丸くする」効果は角オプションにします（曲線を含むパスとグループは分割）
- RGB のカラーは CMYK のスウォッチにします（オフにもできます）。InDesign のカラー設定で変換し、5% 刻みにして総インク量を上限に収めます。もとからある RGB のスウォッチと画像は変えません
- 不透明度・不透明マスク、配置フレームの回転・シアーは再現しません
- Illustrator is required. Re-reading garbled text and turning outlined characters back into text work on macOS only
- AI files must be saved with Create PDF Compatible File on. They are opened as Illustrator documents; a copy for reading effects is saved in the working folder and deleted after closing (the original file is not changed)
- Images linked in an AI file are placed from the original image files when the file is found and the image is not rotated, sheared or flipped
- Left-aligned body text is split into paragraphs at first-line indents, and lines that reach the right edge run on so InDesign rewraps them. Text made only of spaces is not created
- Kerning (method and manual values), proportional metrics, tsume, aki before and after characters and mojikumi sets are reproduced. For YakumonoHankaku and TsumeGumi, matching sets are created in the document; custom sets not in the InDesign document become the line-end half-width set
- Drop shadows in AI files become InDesign drop shadows; other effects, multiple fills and strokes and brushes are expanded and rebuilt as paths (blurred effects become images). Text is not expanded. Threaded text is rebuilt with linked frames
- Rounded rectangles become rectangles with corner options, and the Round Corners effect becomes corner options (paths with curves and groups are expanded)
- RGB colors become CMYK swatches (can be turned off), converted with InDesign's color settings, rounded to 5% steps and kept within the total ink limit. Existing RGB swatches and images are not changed
- Opacity, opacity masks and the rotation or shear of the placed frame are not reproduced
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
    "Version": "1.6.1",
    "Author": "Masahiro Takano (@swwwitch)",
    "Release-Date": "2026-12-12",
    "Name": "配置した PDF・AI ファイルをオブジェクトに変換",
    "X-com.swwwitch-Script-Name": "IdConvertPlacedPdfToObjects",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdConvertPlacedPdfToObjects.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdConvertPlacedPdfToObjects.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/indesign-scripts/blob/main/jsx/misc/IdConvertPlacedPdfToObjects.jsx"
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
    // 基本設定 / Settings
    // =========================================

    /* ダイアログボックスの初期値 / Default options of the dialog box */
    var DEFAULT_OPTIONS = {
        textMerge: "paragraphs",   /* "paragraphs"（段落にまとめる）/ "lines"（行にまとめる）/ "none"（まとめない） */
        insertSpaces: true,        /* アキをスペースで再現 / keep gaps as spaces */
        rasterizeGradients: false, /* 線形・円形グラデーションも画像にする / also rasterize linear and radial gradients */
        resolution: 300,           /* ppi（RESOLUTION_CHOICES のどれか / one of RESOLUTION_CHOICES） */
        convertRgbToCmyk: true,    /* RGB のカラーを CMYK のスウォッチにする / turn RGB colors into CMYK swatches */
        inkLimit: 250,             /* 総インク量の上限（%。INK_LIMIT_CHOICES のどれか / one of INK_LIMIT_CHOICES） */
        originalFrame: "hide",     /* "hide" / "keep" / "remove" */
        groupResult: true          /* 変換したものをグループ化 / group the converted objects */
    };

    var RESOLUTION_CHOICES = [150, 300, 600]; /* 画像の解像度の選択肢（ppi）/ resolution choices */
    var INK_LIMIT_CHOICES = [250, 300, 350]; /* 総インク量の上限の選択肢（%）/ total ink limit choices */
    var CMYK_STEP = 5;                       /* RGB から変換した CMYK の値の刻み（%）/ step of the CMYK values converted from RGB */
    var K100_RGB_COLORS = [[0, 0, 0], [35, 24, 21]]; /* K100 にする RGB（黒と、K100 を RGB にしたときの #231815）/ RGB colors that become K100: black and #231815, the RGB look of K100 */
    var NEAR_BLACK_MIN = 70;                 /* CMYK の4つともこの値以上なら、ほぼ黒とみなす（%）/ all four inks at or above this are near black */
    var K100_MATCH_TOLERANCE = 0.2;          /* K100_RGB_COLORS を変換した値と同じとみなす差（%）/ tolerance when matching converted K100_RGB_COLORS */
    var NEAR_BLACK_MAX_SPREAD = 12;          /* ほぼ黒とみなす、CMY の差の上限（%）/ max CMY spread of a near black */
    var HORIZONTAL_GAP = 2;                  /* 同じ行でつなぐ間隔（文字サイズの倍数）/ joining gap on a line (× font size) */
    var VERTICAL_GAP = 1.5;                  /* 段落にまとめる行の間隔（行送りの倍数）/ joining gap between lines (× leading) */
    var MAX_FIRST_LINE_INDENT = 3;           /* 段落の1行目の字下げとみなす幅の上限（文字サイズの倍数）/ max first-line indent (× font size) */
    var RIGHT_EDGE_TOLERANCE = 0.5;          /* 行が段落の右端に届いたとみなす差（文字サイズの倍数）/ how close to the right edge a filled line ends (× font size) */
    var MIN_REFLOW_WIDTH = 8;                /* 改行せずにつなぐ段落の幅の下限（文字サイズの倍数）/ min paragraph width for running lines on (× font size) */
    var LIST_MARK_PATTERN = /^[\u25c6\u25c7\u25a0\u25a1\u25cf\u25cb\u25ce\u2022\u30fb\u203b\u2605\u2606\u25b6\u25b7\u25ba\u25b8\-\u2013\u2014*\uff0a\u2460-\u2473]/; /* 箇条書きの行頭記号（◆■●・※★▶ - ① など）/ list marks */
    var GLYPH_MAX_SIZE = 72;                 /* 文字の形とみなすパスの大きさの上限（pt）/ max size of a path treated as an outlined character (pt) */
    var GLYPH_BOX_TOLERANCE = 0.15;          /* 文字の範囲のゆとり（文字の高さの倍数）/ slack around a PDFKit character box (× box height) */
    var GLYPH_NEIGHBOR_DISTANCE = 10;        /* 戻した文字の書式を借りる、同じ行のテキストまでの距離の上限（文字サイズの倍数）/ max distance to the text on the same line (× font size) */
    var BLANK_TEXT_PATTERN = /^[\s\u0000-\u001f  -​　﻿]*$/; /* 空白・制御文字だけのテキスト / whitespace and control characters only */
    var ILLUSTRATOR_TIMEOUT_SECONDS = 600;   /* Illustrator を待つ上限 / how long to wait for Illustrator */
    var ILLUSTRATOR_LAUNCH_SECONDS = 180;    /* 起動を待つ上限 / how long to wait for Illustrator to launch */
    var POLL_INTERVAL_MS = 250;
    var ORIGINAL_LAYER_NAME = "元データ_PdfToIndd"; /* 元のフレームを移すレイヤー（名前は固定）/ fixed name of the hidden layer */
    var CONTENT_FIT_TOLERANCE = 2;           /* 配置ボックスと中身の範囲の差の許容（pt）/ pt */
    var LARGE_OFFSET_LIMIT = 120;            /* これ以上ずれていたら位置を補正しない（pt）/ pt */
    var SAME_SIZE_TOLERANCE = 0.5;           /* 配置ボックスとトリミングを同じとみなす差（pt）/ pt */
    var OVERFLOW_MAX_STEPS = 40;             /* あふれを解消するために広げる回数の上限 / max widening steps */
    var AI_HEADER_READ_BYTES = 262144;       /* .ai の PDF 互換ファイルの有無を調べる、先頭からの長さ（XMP が入る範囲）/ bytes read to check for PDF content */
    var MIN_MITER_LIMIT = 1;
    var MAX_MITER_LIMIT = 500;

    /* 康煕部首（U+2F00〜U+2FD5）に対応する通常の漢字 / Unified ideographs for the Kangxi radicals U+2F00-U+2FD5 */
    var KANGXI_RADICAL_FIRST = 0x2F00;
    var KANGXI_RADICAL_LAST = 0x2FD5;
    var KANGXI_UNIFIED_IDEOGRAPHS = "一丨丶丿乙亅二亠人儿入八冂冖冫几凵刀力勹匕匚匸十卜卩厂厶又口囗土士夂夊夕大女子宀寸小尢尸屮山巛工己巾干幺广廴廾弋弓彐彡彳心戈戶手支攴文斗斤方无日曰月木欠止歹殳毋比毛氏气水火爪父爻爿片牙牛犬玄玉瓜瓦甘生用田疋疒癶白皮皿目矛矢石示禸禾穴立竹米糸缶网羊羽老而耒耳聿肉臣自至臼舌舛舟艮色艸虍虫血行衣襾見角言谷豆豕豸貝赤走足身車辛辰辵邑酉釆里金長門阜隶隹雨靑非面革韋韭音頁風飛食首香馬骨高髟鬥鬯鬲鬼魚鳥鹵鹿麥麻黃黍黑黹黽鼎鼓鼠鼻齊齒龍龜龠";

    /* Illustrator の描画モード → InDesign の描画モード / Blend modes from Illustrator to InDesign */
    var BLEND_MODE_NAMES = {
        NORMAL: "NORMAL", MULTIPLY: "MULTIPLY", SCREEN: "SCREEN", OVERLAY: "OVERLAY",
        SOFTLIGHT: "SOFT_LIGHT", HARDLIGHT: "HARD_LIGHT", COLORDODGE: "COLOR_DODGE", COLORBURN: "COLOR_BURN",
        DARKEN: "DARKEN", LIGHTEN: "LIGHTEN", DIFFERENCE: "DIFFERENCE", EXCLUSION: "EXCLUSION",
        HUE: "HUE", SATURATIONBLEND: "SATURATION", COLORBLEND: "COLOR", LUMINOSITY: "LUMINOSITY"
    };

    /* InDesign のドロップシャドウの「サイズ」は、Illustrator の「ぼかし」の2倍で同じぼけ方になる（2026-12-13 実測）
       InDesign drop shadow size is twice the Illustrator blur for the same softness */
    var SHADOW_SIZE_PER_BLUR = 2;

    /* 角オプションを当てる角（InDesign の長方形の左上から時計回り）/ Corners for corner options, clockwise from the top left */
    var CORNER_NAMES = ["topLeft", "topRight", "bottomRight", "bottomLeft"];

    /* 角丸長方形と見なす誤差（pt）と、円弧の方向線の長さ（半径に対する比。円は約 0.552）
       Tolerance for rounded rectangles (pt) and the handle length of a circular arc as a ratio of the radius (about 0.552) */
    var ROUND_RECT_TOLERANCE = 0.05;
    var ARC_HANDLE_RATIO_MIN = 0.5;
    var ARC_HANDLE_RATIO_MAX = 0.6;

    /* Illustrator のカーニングの方式 → InDesign（AUTO は「メトリクス」、METRICSROMANONLY は「和文等幅」）/ Kerning methods from Illustrator to InDesign */
    var KERNING_METHOD_NAMES = {
        AUTO: "$ID/Metrics", OPTICAL: "$ID/Optical", METRICSROMANONLY: "$ID/Metrics - Roman Only", NOAUTOKERN: "$ID/None"
    };

    /* Illustrator の文字組みアキ量設定（読み取りで返る ID）→ InDesign の文字組みアキ量設定（MojikumiTableDefaults）。
       1行で組んで文字の位置を比べ、同じになるものを選んだ（2026-12-13 実測）。行末約物全角は InDesign の「行末受け約物全角 / 半角」、
       行末約物全角/半角・ベタ組みは「約物全角」と同じ位置になる
       Illustrator mojikumi IDs to InDesign mojikumi tables, chosen by comparing character positions */
    var MOJIKUMI_TABLES = {
        GyomatsuYakumonoHankaku: "LINE_END_ALL_ONE_HALF_EM_ENUM",
        GyomatsuYakumonoZenkaku: "LINE_END_UKE_NO_FLOAT_ENUM",
        GyomatsuYakumonoZenkakuOrHankaku: "LINE_END_ALL_ONE_EM_ENUM",
        YakumonoZenkaku: "LINE_END_ALL_ONE_EM_ENUM",
        BetaGumi: "LINE_END_ALL_ONE_EM_ENUM"
    };
    /* InDesign のドキュメントにないカスタムの設定は「行末約物半角」にする / Custom sets missing from the document become the line-end half-width set */
    var MOJIKUMI_FALLBACK_TABLE = "LINE_END_ALL_ONE_HALF_EM_ENUM";

    /* InDesign に組み込みのない約物半角・ツメ組みは、「行末約物半角」を元にアキを上書きした設定をドキュメントに作る（2026-12-13 実測）。
       overrideMojikumiAkiList の1件は [前の文字のクラス, 後ろの文字のクラス, true, 最小, 最適, 最大（em）, 優先順位, false]。
       あとの件が前の件より優先される。クラスの番号は InDesign の内部の値で、1 文字ずつ上書きして調べた
       YakumonoHankaku and TsumeGumi have no built-in InDesign set; a set based on the line-end half-width set with overridden aki is created */
    var MOJIKUMI_EMULATED_SETS = { YakumonoHankaku: true, TsumeGumi: true };
    var MOJIKUMI_CLASS_MAX = 60;                                     /* 上書きするクラスの番号の上限 / highest class code to override */
    var MOJIKUMI_PUNCTUATION_CLASSES = [1, 2, 6, 21, 26, 27, 28, 29, 30, 31]; /* 括弧・読点・句点（中点・区切り約物は含めない）/ brackets, commas and periods */
    var MOJIKUMI_PERIOD_CLASSES = [6, 31];                           /* 句点（。．）/ periods */
    var MOJIKUMI_LINE_END_CLASS = 22;                                /* 行末 / line end */
    var MOJIKUMI_TSUME_PERIOD_AKI = 0.125;                           /* ツメ組みの句点のあとのアキ（八分）/ space after periods in TsumeGumi */

    /* Illustrator の段落の揃え → InDesign / Paragraph alignment from Illustrator to InDesign */
    var JUSTIFICATION_NAMES = {
        LEFT: "LEFT_ALIGN", CENTER: "CENTER_ALIGN", RIGHT: "RIGHT_ALIGN",
        FULLJUSTIFYLASTLINELEFT: "LEFT_JUSTIFIED", FULLJUSTIFYLASTLINECENTER: "CENTER_JUSTIFIED",
        FULLJUSTIFYLASTLINERIGHT: "RIGHT_JUSTIFIED", FULLJUSTIFY: "FULLY_JUSTIFIED"
    };

    // =========================================
    // レイアウト / Layout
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

    var REPORT_SIZE = [540, 380];  /* 結果の欄の大きさ / size of the result field */

    // =========================================
    // ローカライズ / Localization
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
        dialog: {
            title: { ja: "配置した PDF・AI ファイルをオブジェクトに変換", en: "Convert a Placed PDF or AI File to Objects" },
            resultTitle: { ja: "変換の結果", en: "Conversion Result" },
            progressTitle: { ja: "変換しています", en: "Converting" }
        },
        fieldLabel: {
            target: { ja: "対象", en: "Target" },
            gradients: { ja: "グラデーション", en: "Gradients" },
            resolution: { ja: "画像の解像度", en: "Image resolution" },
            inkLimit: { ja: "総インク量の上限", en: "Total ink limit" }
        },
        text: {
            targetValue: { ja: "{name}（{page} ページ）", en: "{name} (page {page})" },
            targetValueAi: { ja: "{name}（アートボード {page}）", en: "{name} (artboard {page})" },
            ppi: { ja: "ppi", en: "ppi" },
            percent: { ja: "%", en: "%" }
        },
        panel: {
            text: { ja: "テキスト", en: "Text" },
            fills: { ja: "塗り", en: "Fills" },
            color: { ja: "カラー", en: "Color" },
            originalPlacement: { ja: "元の配置", en: "Original Placement" }
        },
        checkbox: {
            insertSpaces: { ja: "アキをスペースで再現", en: "Keep gaps as spaces" },
            convertRgbToCmyk: { ja: "RGB を CMYK に変換", en: "Convert RGB to CMYK" },
            groupResult: { ja: "変換したものをグループ化", en: "Group the converted objects" }
        },
        radio: {
            mergeParagraphs: { ja: "段落にまとめる", en: "Merge into paragraphs" },
            mergeLines: { ja: "行にまとめる", en: "Merge into lines" },
            mergeNone: { ja: "まとめない", en: "Do not merge" },
            keepGradients: { ja: "そのまま", en: "Keep" },
            rasterizeGradients: { ja: "画像にする", en: "Rasterize" },
            hideOriginal: { ja: "隠す", en: "Hide" },
            keepOriginal: { ja: "残す", en: "Keep" },
            removeOriginal: { ja: "削除", en: "Delete" }
        },
        tooltip: {
            mergeParagraphs: {
                ja: "同じ行で近くにあるテキストを1行につなぎ、縦に並んだ行を1つの段落にまとめます",
                en: "Joins nearby text on the same line, then gathers stacked lines into one paragraph"
            },
            mergeLines: { ja: "同じ行で近くにあるテキストを1行につなぎます。縦にはまとめません", en: "Joins nearby text on the same line only" },
            mergeNone: { ja: "配置したファイルの中の分かれ方のまま、テキストフレームにします", en: "Keeps the text split as it is in the placed file" },
            insertSpaces: { ja: "同じ行でつなぐとき、元のアキの大きさに応じて全角・半角スペースを入れます。オフなら詰めます", en: "When joining text on the same line, inserts full-width or regular spaces matching each original gap. When off, the text is closed up" },
            keepGradients: { ja: "線形・円形グラデーションは、グラデーションスウォッチで再現します", en: "Rebuilds linear and radial gradients with gradient swatches" },
            rasterizeGradients: {
                ja: "線形・円形グラデーションも画像にします。パターンやフリーグラデーションなどは、どちらでも画像にします",
                en: "Also rasterizes linear and radial gradients. Patterns, freeform gradients and the like are always rasterized"
            },
            resolution: { ja: "画像にするものと、配置したファイルの中の画像を書き出す解像度", en: "Resolution for rasterized objects and for the images exported from the placed file" },
            convertRgbToCmyk: {
                ja: "RGB のカラーを、InDesign のカラー設定で CMYK のスウォッチにします。値は {step}% 刻みにし、黒は K100 にします。ドキュメントにもとからあるスウォッチと画像は変えません",
                en: "Turns RGB colors into CMYK swatches with InDesign's color settings. Values are rounded to {step}% steps and black becomes K100. Existing swatches and images are not changed"
            },
            inkLimit: { ja: "CMYK の合計がこの値を超える色は、CMY のグレー成分を K に置き換えて、上限に収めます", en: "Colors whose CMYK total exceeds this value are brought within it by replacing the gray part of CMY with K" },
            hideOriginal: { ja: "「{name}」レイヤー（なければ作ります）に移して隠します", en: "Moves the frame to the hidden layer \"{name}\" (created when missing)" },
            keepOriginal: { ja: "元の配置をそのまま残します", en: "Leaves the original placement as it is" },
            removeOriginal: { ja: "元の配置を削除します", en: "Deletes the original placement" }
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            convert: { ja: "変換", en: "Convert" },
            ok: { ja: "OK", en: "OK" }
        },
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            selectOne: { ja: "PDF か AI ファイルを配置したフレームを1つ選択してください。", en: "Select one frame that holds a placed PDF or AI file." },
            noGraphic: { ja: "選択したフレームに画像がありません。", en: "The selected frame holds no graphic." },
            notLinked: { ja: "ファイルが埋め込まれています。リンクで配置した PDF か AI ファイルを選択してください。", en: "The file is embedded. Select a PDF or AI file placed as a link." },
            notSupported: { ja: "配置しているファイルが PDF でも AI ファイルでもありません（{name}）。", en: "The placed file is neither a PDF nor an AI file ({name})." },
            aiWithoutPdf: {
                ja: "PDF 互換ファイルを含めずに保存された AI ファイルです（{name}）。Illustrator で［PDF 互換ファイルを作成］をオンにして保存し直してください。",
                en: "The AI file was saved without PDF content ({name}). Save it again in Illustrator with Create PDF Compatible File turned on."
            },
            missingLink: { ja: "リンクが切れています（{name}）。リンクを更新してから実行してください。", en: "The link is missing ({name}). Relink it and try again." },
            notOnPage: { ja: "フレームがページの上にありません。", en: "The frame is not on a page." },
            illustratorNotFound: { ja: "Illustrator が見つかりません。", en: "Illustrator was not found." },
            illustratorLaunchFailed: { ja: "Illustrator を起動できませんでした。", en: "Illustrator could not be launched." },
            illustratorTimeout: { ja: "Illustrator の処理が {seconds} 秒以内に終わりませんでした。", en: "Illustrator did not finish within {seconds} seconds." },
            illustratorFailed: { ja: "Illustrator でファイルを読めませんでした。\n{message}", en: "Illustrator could not read the file.\n{message}" },
            alreadyOpen: { ja: "Illustrator で同じファイルのドキュメントが開かれています。閉じてから実行してください。", en: "The same file is open as a document in Illustrator. Close it and try again." },
            nothingFound: { ja: "変換できるオブジェクトがありませんでした。", en: "Nothing could be converted." }
        },
        /* Illustrator と同じ組み方にするため InDesign に作る文字組みアキ量設定の名前 / Names of the mojikumi sets created to match Illustrator */
        mojikumiTableName: {
            YakumonoHankaku: { ja: "約物半角（Illustrator）", en: "YakumonoHankaku (Illustrator)" },
            TsumeGumi: { ja: "ツメ組み（Illustrator）", en: "TsumeGumi (Illustrator)" }
        },
        progress: {
            waiting: { ja: "Illustrator でファイルを読んでいます... {seconds} 秒", en: "Reading the file in Illustrator... {seconds} s" },
            launching: { ja: "Illustrator を起動しています... {seconds} 秒", en: "Launching Illustrator... {seconds} s" },
            rereading: { ja: "文字を読み直しています...", en: "Re-reading the text..." },
            preparing: { ja: "テキストをまとめています...", en: "Arranging the text..." },
            rebuilding: { ja: "再構築しています... {current} / {total}", en: "Rebuilding... {current} / {total}" },
            finishing: { ja: "仕上げています...", en: "Finishing..." }
        },
        report: {
            heading: { ja: "{name}（{page} ページ）", en: "{name} (page {page})" },
            headingAi: { ja: "{name}（アートボード {page}）", en: "{name} (artboard {page})" },
            created: { ja: "作ったもの", en: "Created" },
            paths: { ja: "パス", en: "Paths" },
            images: { ja: "画像", en: "Images" },
            texts: { ja: "テキスト", en: "Text frames" },
            originalImages: { ja: "うち元の画像ファイルで配置したもの", en: "Placed from the original image files (included in images)" },
            pngImages: { ja: "うち PNG に書き出した画像", en: "Images exported as PNG (included in images)" },
            pngReasons: {
                embedded: { ja: "埋め込み", en: "embedded" },
                pdfImage: { ja: "PDF の中の画像", en: "images in the PDF" },
                missingLink: { ja: "リンク切れ", en: "missing links" },
                transformed: { ja: "回転・シアー・反転", en: "rotated, sheared or flipped" },
                placedDocument: { ja: "PDF・AI・EPS などのファイル", en: "PDF, AI, EPS and similar files" }
            },
            rasterized: { ja: "うち画像にしたもの", en: "Rasterized objects (included in images)" },
            rasterReasons: {
                pattern: { ja: "パターン", en: "patterns" },
                unsupportedColor: { ja: "再現できない塗り", en: "unsupported paints" },
                freeformGradient: { ja: "フリーグラデーション", en: "freeform gradients" },
                gradient: { ja: "グラデーション", en: "gradients" },
                pathText: { ja: "パス上文字", en: "type on a path" },
                symbol: { ja: "シンボル", en: "symbols" },
                graph: { ja: "グラフ", en: "graphs" },
                plugin: { ja: "ブレンド・エンベロープなど", en: "blends, envelopes and the like" },
                mesh: { ja: "グラデーションメッシュ", en: "gradient meshes" },
                otherObject: { ja: "その他のオブジェクト", en: "other objects" }
            },
            merged: { ja: "テキストの結合 : {from} 個のフレーム → {to} 個", en: "Text merged: {from} frames → {to}" },
            notCreated: { ja: "作らなかったもの", en: "Not created" },
            emptyPaths: { ja: "塗りも線もないパス", en: "Paths without fill or stroke" },
            fillNoneTexts: { ja: "塗りのないテキスト（重ね描き）", en: "Text without fill (overprinted copies)" },
            blankTexts: { ja: "空白だけのテキスト", en: "Text with only spaces or line breaks" },
            hiddenItems: { ja: "非表示のオブジェクト", en: "Hidden objects" },
            skippedLayers: { ja: "非表示・プリントしないレイヤー（テンプレートを含む）", en: "Hidden and non-printing layers (including templates)" },
            overflow: { ja: "あふれを解消できなかったテキスト", en: "Text frames still overflowing" },
            errors: { ja: "再構築できなかったもの", en: "Objects that failed" },
            firstError: { ja: "最初のエラー", en: "First error" },
            missingFonts: { ja: "見つからないフォント", en: "Missing fonts" },
            notices: { ja: "お知らせ", en: "Notes" },
            checklist: { ja: "確かめてほしい点", en: "Please check" },
            positionExact: { ja: "位置 : トリミング（CropBox）に合わせました。", en: "Position: matched to the crop box." },
            positionExactAi: { ja: "位置 : アートボードに合わせました。", en: "Position: matched to the artboard." },
            positionContent: { ja: "位置 : 配置ボックスが中身の範囲とほぼ同じなので、中身の範囲に合わせました。", en: "Position: the placed box matches the content bounds, so the content bounds were used." },
            positionCenter: { ja: "位置 : 配置ボックスの大きさがトリミング（AI ファイルはアートボード）と異なるので、中央に合わせました。", en: "Position: the placed box differs from the crop box (the artboard for an AI file), so the content was centered." },
            positionNone: { ja: "位置 : 配置ボックスとトリミング（AI ファイルはアートボード）の差が大きい（{size} pt）ので、補正していません。位置を確かめてください。", en: "Position: the placed box differs from the crop box (the artboard for an AI file) by {size} pt, so no correction was made. Check the position." },
            symbols: { ja: "シンボルを分解して作りました : {count} 個", en: "Symbols broken apart and rebuilt: {count}" },
            shadows: { ja: "ドロップシャドウを InDesign のドロップシャドウにしました : {count} 個", en: "Drop shadows turned into InDesign drop shadows: {count}" },
            cornerOptions: { ja: "角丸長方形と「角を丸くする」効果を、InDesign の角オプションにしました : {count} 個", en: "Rounded rectangles and Round Corners effects turned into InDesign corner options: {count}" },
            splitAppearance: { ja: "効果・ブラシなどのアピアランスを分割して作りました : {count} 個（ドロップシャドウ以外のぼけた効果は画像になります）", en: "Objects rebuilt by expanding effects, brushes and other appearance: {count} (blurred effects other than drop shadows become images)" },
            appearance: { ja: "効果・ブラシなどのアピアランスを再現できなかったオブジェクト : {count} 個（基本の塗りと線だけで作りました）", en: "Objects whose effects, brushes or other appearance could not be reproduced: {count} (rebuilt with the basic fill and stroke only)" },
            reread: { ja: "文字化けしたテキストを PDFKit で読み直しました : {count} 個", en: "Garbled text re-read with PDFKit: {count}" },
            restoredGlyphs: { ja: "アウトラインになっていた文字を PDFKit でテキストに戻しました : {count} 文字（パス {paths} 個を削除）", en: "Outlined characters turned back into text with PDFKit: {count} (removed {paths} paths)" },
            rereadFailed: { ja: "読み直せなかったテキスト : {count} 個（文字が化けたままの可能性があります）", en: "Text that could not be re-read: {count} (may still be garbled)" },
            garbledWindows: { ja: "文字が化けているテキストがあるようです（{count} 個）。Windows では読み直せません。", en: "Some text looks garbled ({count}). It cannot be re-read on Windows." },
            kangxi: { ja: "康煕部首を通常の漢字に置き換えました : {count} 文字", en: "Kangxi radicals replaced with regular kanji: {count}" },
            mojikumiFallback: {
                ja: "文字組みアキ量設定{names}は InDesign のドキュメントにないので、「行末約物半角」にしました。",
                en: "Mojikumi sets not in the InDesign document became the line-end half-width set: {names}"
            },
            mojikumiCreated: {
                ja: "Illustrator と同じ組み方の文字組みアキ量設定を作りました : {names}",
                en: "Mojikumi sets created to match Illustrator: {names}"
            },
            spotToProcess: { ja: "ドキュメントにないスポットカラーをプロセスカラーにしました : {names}", en: "Spot colors not in the document became process colors: {names}" },
            rgbToCmyk: { ja: "RGB のカラーを CMYK にしました : {count} 色（総インク量の上限 {limit}%）", en: "RGB colors converted to CMYK: {count} (total ink limit {limit}%)" },
            nearBlackToK100: { ja: "4色の黒（Illustrator が RGB の黒を変換したものなど）を K100 にしました : {count} 色", en: "Four-color blacks (such as RGB black converted by Illustrator) changed to K100: {count}" },
            imageFolder: { ja: "画像の保存先 : {path}", en: "Images saved in: {path}" },
            originalHidden: { ja: "元の配置を「{name}」レイヤーに移して隠しました。", en: "The original placement was moved to the hidden layer \"{name}\"." },
            originalRemoved: { ja: "元の配置を削除しました。", en: "The original placement was deleted." },
            checkPosition: { ja: "文字の位置・改行・行送りが元と同じか", en: "Text position, line breaks and leading match the original" },
            checkFonts: { ja: "見つからないフォントを置き換えたか", en: "Missing fonts have been replaced" },
            checkImages: { ja: "画像にしたもの（パターン・グラデーションなど）の解像度と見た目", en: "Resolution and look of the rasterized objects" },
            checkEffects: { ja: "不透明度・不透明マスクと、分割できなかった効果は再現していないので、元と見比べる", en: "Opacity, opacity masks and effects that could not be expanded are not reproduced; compare with the original" },
            checkAppearance: { ja: "アピアランスを再現できなかったオブジェクトは、基本の塗りと線だけになっているので、元と見比べる", en: "Objects whose appearance could not be reproduced have the basic fill and stroke only; compare with the original" },
            checkPsdLayers: { ja: "PSD のレイヤーの表示（InDesign の配置では初期値の表示になります）", en: "Layer visibility of PSD files (InDesign shows the default layers)" },
            checkColors: { ja: "カラーとスウォッチ", en: "Colors and swatches" },
            checkColorsPng: { ja: "カラーとスウォッチ（PNG に書き出した画像は RGB になっています）", en: "Colors and swatches (images exported as PNG are RGB)" }
        }
    };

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

    // =========================================
    // 実行 / Run
    // =========================================

    /**
     * メインの処理：対象を確かめ、オプションを聞き、Illustrator で読み、InDesign で組み立てて結果を出す
     * @returns {void}
     */
    function main() {
        var target = findTargetGraphic();
        if (!target) return;

        var options = showOptionsDialog(target);
        if (!options) return;

        var report = createReport(target);
        var progress = createProgressWindow();
        var isFinished = false;
        try {
            var extraction = runIllustratorExtraction(target, options, progress, report);
            if (!extraction) return;
            var buildPlan = prepareBuildPlan(extraction, target, options, progress, report);
            if (buildPlan.tasks.length === 0) {
                notifyUser(getLabel("alert.nothingFound"));
                return;
            }
            app.doScript(function () {
                rebuildObjects(buildPlan, target, options, progress, report);
            }, ScriptLanguage.JAVASCRIPT, undefined, UndoModes.ENTIRE_SCRIPT, getLabel("dialog.title"));
            isFinished = true;
        } finally {
            progress.close();
        }
        if (isFinished) showReport(report);
    }

    /**
     * オプションの写しを作る
     * @param {Object} baseOptions - 元のオプション
     * @returns {Object} 新しいオプション
     */
    function copyOptions(baseOptions) {
        var copied = {};
        for (var key in baseOptions) {
            if (baseOptions.hasOwnProperty(key)) copied[key] = baseOptions[key];
        }
        return copied;
    }

    /**
     * 利用者に知らせる
     * @param {string} message - 文言
     * @returns {void}
     */
    function notifyUser(message) {
        alert(message);
    }

    // =========================================
    // 対象の確認 / Target
    // =========================================

    /**
     * 選択から、リンク配置した PDF・.ai のフレームと画像を探す。対象にできなければ理由を知らせて null
     * @returns {Object|null} { doc, frame, graphic, file, fileName, sourceKind（"pdf" / "ai"）, pageNumber, spread, layer }
     */
    function findTargetGraphic() {
        if (app.documents.length === 0) {
            notifyUser(getLabel("alert.noDocument"));
            return null;
        }
        var doc = app.activeDocument;
        var selection = app.selection;
        if (!selection || selection.length !== 1) {
            notifyUser(getLabel("alert.selectOne"));
            return null;
        }
        var selectedItem = selection[0];
        var graphic = null;
        var frame = selectedItem;
        if (isGraphicObject(selectedItem)) {
            graphic = selectedItem;
            frame = selectedItem.parent;
        } else if (selectedItem.hasOwnProperty("graphics") && selectedItem.graphics.length > 0) {
            graphic = selectedItem.graphics[0];
        }
        if (!graphic) {
            notifyUser(getLabel("alert.noGraphic"));
            return null;
        }
        var link = graphic.itemLink;
        if (!link || !link.isValid || isSameEnum(link.status, LinkStatus.LINK_EMBEDDED)) {
            notifyUser(getLabel("alert.notLinked"));
            return null;
        }
        var sourceKind = /\.pdf$/i.test(link.name) ? "pdf" : (/\.ai$/i.test(link.name) ? "ai" : "");
        if (!sourceKind) {
            notifyUser(getLabel("alert.notSupported", { name: link.name }));
            return null;
        }
        var linkedFile = new File(link.filePath);
        if (isSameEnum(link.status, LinkStatus.LINK_MISSING) || isSameEnum(link.status, LinkStatus.LINK_INACCESSIBLE) || !linkedFile.exists) {
            notifyUser(getLabel("alert.missingLink", { name: link.name }));
            return null;
        }
        if (sourceKind === "ai" && !hasPdfContent(linkedFile)) {
            notifyUser(getLabel("alert.aiWithoutPdf", { name: link.name }));
            return null;
        }
        if (!frame.parentPage) {
            notifyUser(getLabel("alert.notOnPage"));
            return null;
        }
        return {
            doc: doc,
            frame: frame,
            graphic: graphic,
            file: linkedFile,
            fileName: link.name,
            sourceKind: sourceKind,
            pageNumber: graphic.pdfAttributes.pageNumber,
            spread: frame.parentPage.parent,
            layer: frame.itemLayer
        };
    }

    /**
     * .ai に PDF 互換ファイルが含まれているか。
     * 先頭が「%PDF」でないもの（古い形式）と、XMP の dc:format が Illustrator の形式のもの
     * （［PDF 互換ファイルを作成］オフで保存すると、PDF の部分は「PDF 互換ファイルなし」の案内のページだけになる）は含まれていない
     * @param {File} aiFile - .ai ファイル
     * @returns {boolean} 含まれていれば true
     */
    function hasPdfContent(aiFile) {
        aiFile.encoding = "BINARY";
        if (!aiFile.open("r")) return false;
        var head = aiFile.read(AI_HEADER_READ_BYTES);
        aiFile.close();
        if (head.substring(0, 4) !== "%PDF") return false;
        var formatMatch = head.match(/<dc:format>([^<]*)<\/dc:format>/);
        return !(formatMatch && formatMatch[1] === "application/vnd.adobe.illustrator");
    }

    /**
     * 列挙の値が同じか（列挙は数値として比べる）
     * @param {*} firstValue - 列挙の値
     * @param {*} secondValue - 列挙の値
     * @returns {boolean} 同じなら true
     */
    function isSameEnum(firstValue, secondValue) {
        return Number(firstValue) === Number(secondValue);
    }

    /**
     * 選択したものが画像（フレームの中身）かどうか
     * @param {Object} pageObject - 選択したもの
     * @returns {boolean} 画像なら true
     */
    function isGraphicObject(pageObject) {
        var typeName = pageObject.constructor.name;
        return typeName === "PDF" || typeName === "Image" || typeName === "EPS" || typeName === "ImportedPage" || typeName === "PICT" || typeName === "WMF";
    }

    // =========================================
    // ダイアログボックス / Dialog box
    // =========================================

    /**
     * オプションのダイアログボックスを出す
     * @param {Object} target - findTargetGraphic() の戻り値
     * @returns {Object|null} オプション。キャンセルなら null
     */
    function showOptionsDialog(target) {
        var options = copyOptions(DEFAULT_OPTIONS);
        var dialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(dialog);

        var targetRow = dialog.add("group");
        setupRow(targetRow, "fill", 6);
        targetRow.add("statictext", undefined, labelText("fieldLabel.target"));
        var targetValue = targetRow.add("statictext", undefined, getLabel(target.sourceKind === "ai" ? "text.targetValueAi" : "text.targetValue", { name: target.fileName, page: target.pageNumber }));
        targetValue.alignment = ["fill", "center"];

        /* テキスト / Text */
        var textPanel = dialog.add("panel", undefined, getLabel("panel.text"));
        setupPanel(textPanel, 6);
        var mergeParagraphsRadio = textPanel.add("radiobutton", undefined, getLabel("radio.mergeParagraphs"));
        var mergeLinesRadio = textPanel.add("radiobutton", undefined, getLabel("radio.mergeLines"));
        var mergeNoneRadio = textPanel.add("radiobutton", undefined, getLabel("radio.mergeNone"));
        mergeParagraphsRadio.helpTip = getLabel("tooltip.mergeParagraphs");
        mergeLinesRadio.helpTip = getLabel("tooltip.mergeLines");
        mergeNoneRadio.helpTip = getLabel("tooltip.mergeNone");
        mergeParagraphsRadio.value = options.textMerge === "paragraphs";
        mergeLinesRadio.value = options.textMerge === "lines";
        mergeNoneRadio.value = options.textMerge === "none";
        var insertSpacesCheckbox = textPanel.add("checkbox", undefined, getLabel("checkbox.insertSpaces"));
        insertSpacesCheckbox.helpTip = getLabel("tooltip.insertSpaces");
        insertSpacesCheckbox.value = options.insertSpaces;
        /* まとめないときは、スペースの項目をディム表示にする / Dim the spaces option when nothing is merged */
        var updateInsertSpaces = function () {
            insertSpacesCheckbox.enabled = !mergeNoneRadio.value;
        };
        mergeParagraphsRadio.onClick = updateInsertSpaces;
        mergeLinesRadio.onClick = updateInsertSpaces;
        mergeNoneRadio.onClick = updateInsertSpaces;
        updateInsertSpaces();

        /* 塗り / Fills */
        var fillsPanel = dialog.add("panel", undefined, getLabel("panel.fills"));
        setupPanel(fillsPanel, 8);
        var gradientRow = fillsPanel.add("group");
        setupRow(gradientRow, "left", 6);
        var gradientLabel = gradientRow.add("statictext", undefined, labelText("fieldLabel.gradients"));
        var keepGradientsRadio = gradientRow.add("radiobutton", undefined, getLabel("radio.keepGradients"));
        var rasterizeGradientsRadio = gradientRow.add("radiobutton", undefined, getLabel("radio.rasterizeGradients"));
        keepGradientsRadio.helpTip = getLabel("tooltip.keepGradients");
        rasterizeGradientsRadio.helpTip = getLabel("tooltip.rasterizeGradients");
        keepGradientsRadio.value = !options.rasterizeGradients;
        rasterizeGradientsRadio.value = options.rasterizeGradients;
        var resolutionRow = fillsPanel.add("group");
        setupRow(resolutionRow, "left", 6);
        var resolutionLabel = resolutionRow.add("statictext", undefined, labelText("fieldLabel.resolution"));
        resolutionLabel.helpTip = getLabel("tooltip.resolution");
        var resolutionRadios = [];
        for (var r = 0; r < RESOLUTION_CHOICES.length; r++) {
            var resolutionRadio = resolutionRow.add("radiobutton", undefined, String(RESOLUTION_CHOICES[r]));
            resolutionRadio.helpTip = getLabel("tooltip.resolution");
            resolutionRadio.value = RESOLUTION_CHOICES[r] === options.resolution;
            resolutionRadios.push(resolutionRadio);
        }
        resolutionRow.add("statictext", undefined, getLabel("text.ppi"));
        /* 項目名の幅をそろえ、右揃えにする / Give the row labels the same width, right-aligned */
        var fillLabelWidth = Math.max(gradientLabel.graphics.measureString(gradientLabel.text)[0], resolutionLabel.graphics.measureString(resolutionLabel.text)[0]);
        gradientLabel.preferredSize.width = fillLabelWidth;
        resolutionLabel.preferredSize.width = fillLabelWidth;
        gradientLabel.justify = "right";
        resolutionLabel.justify = "right";

        /* カラー / Color */
        var colorPanel = dialog.add("panel", undefined, getLabel("panel.color"));
        setupPanel(colorPanel, 8);
        var convertRgbCheckbox = colorPanel.add("checkbox", undefined, getLabel("checkbox.convertRgbToCmyk"));
        convertRgbCheckbox.helpTip = getLabel("tooltip.convertRgbToCmyk", { step: CMYK_STEP });
        convertRgbCheckbox.value = options.convertRgbToCmyk;
        var inkLimitRow = colorPanel.add("group");
        setupRow(inkLimitRow, "left", 6);
        var inkLimitLabel = inkLimitRow.add("statictext", undefined, labelText("fieldLabel.inkLimit"));
        inkLimitLabel.helpTip = getLabel("tooltip.inkLimit");
        var inkLimitRadios = [];
        for (var k = 0; k < INK_LIMIT_CHOICES.length; k++) {
            var inkLimitRadio = inkLimitRow.add("radiobutton", undefined, String(INK_LIMIT_CHOICES[k]));
            inkLimitRadio.helpTip = getLabel("tooltip.inkLimit");
            inkLimitRadio.value = INK_LIMIT_CHOICES[k] === options.inkLimit;
            inkLimitRadios.push(inkLimitRadio);
        }
        inkLimitRow.add("statictext", undefined, getLabel("text.percent"));
        /* 変換しないときは、上限の行をディム表示にする / Dim the limit row when RGB is kept */
        var updateInkLimitRow = function () {
            inkLimitRow.enabled = convertRgbCheckbox.value;
        };
        convertRgbCheckbox.onClick = updateInkLimitRow;
        updateInkLimitRow();

        /* 元の配置 / Original placement */
        var originalPanel = dialog.add("panel", undefined, getLabel("panel.originalPlacement"));
        setupPanel(originalPanel, 8);
        var originalRow = originalPanel.add("group");
        setupRow(originalRow, "left", 6);
        var hideRadio = originalRow.add("radiobutton", undefined, getLabel("radio.hideOriginal"));
        var keepRadio = originalRow.add("radiobutton", undefined, getLabel("radio.keepOriginal"));
        var removeRadio = originalRow.add("radiobutton", undefined, getLabel("radio.removeOriginal"));
        hideRadio.helpTip = getLabel("tooltip.hideOriginal", { name: ORIGINAL_LAYER_NAME });
        keepRadio.helpTip = getLabel("tooltip.keepOriginal");
        removeRadio.helpTip = getLabel("tooltip.removeOriginal");
        hideRadio.value = options.originalFrame === "hide";
        keepRadio.value = options.originalFrame === "keep";
        removeRadio.value = options.originalFrame === "remove";
        var groupCheckbox = originalPanel.add("checkbox", undefined, getLabel("checkbox.groupResult"));
        groupCheckbox.value = options.groupResult;

        var buttonRow = addButtonRow(dialog);
        buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnConvert = buttonRow.rightGroup.add("button", undefined, getLabel("button.convert"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        btnConvert.onClick = function () {
            if (mergeLinesRadio.value) options.textMerge = "lines";
            else if (mergeNoneRadio.value) options.textMerge = "none";
            else options.textMerge = "paragraphs";
            options.insertSpaces = insertSpacesCheckbox.value;
            options.rasterizeGradients = rasterizeGradientsRadio.value;
            for (var c = 0; c < resolutionRadios.length; c++) {
                if (resolutionRadios[c].value) options.resolution = RESOLUTION_CHOICES[c];
            }
            options.convertRgbToCmyk = convertRgbCheckbox.value;
            for (var n = 0; n < inkLimitRadios.length; n++) {
                if (inkLimitRadios[n].value) options.inkLimit = INK_LIMIT_CHOICES[n];
            }
            if (keepRadio.value) options.originalFrame = "keep";
            else if (removeRadio.value) options.originalFrame = "remove";
            else options.originalFrame = "hide";
            options.groupResult = groupCheckbox.value;
            dialog.close(1);
        };

        addVersionFooter(dialog);
        return dialog.show() === 1 ? options : null;
    }

    // =========================================
    // 進捗 / Progress
    // =========================================

    /**
     * 進捗のパレットを出す
     * @returns {{update: Function, close: Function}} 文言と割合を変える関数、閉じる関数
     */
    function createProgressWindow() {
        var progressWindow = new Window("palette", getLabel("dialog.progressTitle"));
        setupWindow(progressWindow, 8);
        var messageText = progressWindow.add("statictext", undefined, "");
        messageText.preferredSize.width = 380;
        var progressBar = progressWindow.add("progressbar", undefined, 0, 100);
        progressBar.preferredSize.width = 380;
        progressWindow.show();
        return {
            update: function (message, ratio) {
                messageText.text = message;
                if (typeof ratio === "number") progressBar.value = Math.max(0, Math.min(100, ratio * 100));
                progressWindow.update();
            },
            close: function () {
                progressWindow.close();
            }
        };
    }

    // =========================================
    // Illustrator で読む / Read in Illustrator
    // =========================================

    /**
     * Illustrator に PDF のページ（.ai はアートボード）を読ませ、結果を返す。失敗したら知らせて null
     * @param {Object} target - 対象
     * @param {Object} options - オプション
     * @param {Object} progress - 進捗
     * @param {Object} report - 結果
     * @returns {Object|null} Illustrator が書いた結果
     */
    function runIllustratorExtraction(target, options, progress, report) {
        var illustratorTarget = findIllustratorTarget();
        if (!illustratorTarget) {
            notifyUser(getLabel("alert.illustratorNotFound"));
            return null;
        }
        if (!launchIllustrator(illustratorTarget, progress)) {
            notifyUser(getLabel("alert.illustratorLaunchFailed"));
            return null;
        }

        var runFolder = createRunFolder(target.file);
        report.imageFolder = runFolder.fsName;
        var resultFile = new File(runFolder.fsName + "/illustrator-result.txt");
        var doneFile = new File(runFolder.fsName + "/illustrator-done.txt");
        var job = {
            pdfPath: target.file.fsName,
            sourceKind: target.sourceKind,
            pageNumber: target.pageNumber,
            resolution: options.resolution,
            rasterizeGradients: options.rasterizeGradients,
            outputFolder: runFolder.fsName,
            resultPath: resultFile.fsName,
            donePath: doneFile.fsName
        };

        var message = new BridgeTalk();
        message.target = illustratorTarget;
        message.body = buildIllustratorSource() + "\nextractPdfPageInIllustrator(decodeURIComponent(\"" + encodeURIComponent(serializeToSource(job)) + "\"));";
        var sendError = "";
        message.onError = function (errorMessage) {
            sendError = errorMessage.body;
        };
        /* Illustrator が背面にあると処理が進まない / Illustrator does not proceed while it is in the background */
        BridgeTalk.bringToFront(illustratorTarget);
        message.send();

        var startTime = new Date().getTime();
        var elapsedSeconds = 0;
        while (!doneFile.exists) {
            elapsedSeconds = Math.floor((new Date().getTime() - startTime) / 1000);
            if (elapsedSeconds >= ILLUSTRATOR_TIMEOUT_SECONDS || sendError) break;
            progress.update(getLabel("progress.waiting", { seconds: elapsedSeconds }), 0);
            BridgeTalk.pump();
            $.sleep(POLL_INTERVAL_MS);
        }
        BridgeTalk.bringToFront(BridgeTalk.appSpecifier);

        if (!doneFile.exists) {
            if (sendError) notifyUser(getLabel("alert.illustratorFailed", { message: sendError }));
            else notifyUser(getLabel("alert.illustratorTimeout", { seconds: ILLUSTRATOR_TIMEOUT_SECONDS }));
            return null;
        }
        var resultText = readTextFile(resultFile);
        var extraction = resultText ? eval("(" + resultText + ")") : null;
        if (!extraction) {
            notifyUser(getLabel("alert.illustratorFailed", { message: "" }));
            return null;
        }
        if (extraction.alreadyOpen) {
            notifyUser(getLabel("alert.alreadyOpen"));
            return null;
        }
        if (!extraction.ok) {
            notifyUser(getLabel("alert.illustratorFailed", { message: extraction.error }));
            return null;
        }
        return extraction;
    }

    /**
     * BridgeTalk の送り先を決める。InDesign と同じ世代の Illustrator を優先する（"illustrator" だけだと Beta に届くことがある）
     * @returns {string} 送り先。見つからなければ空文字
     */
    function findIllustratorTarget() {
        var preferredPrefix = "illustrator-" + (parseInt(app.version, 10) + 9);
        var installedTargets = BridgeTalk.getTargets(null);
        var fallbackTarget = "";
        for (var i = 0; i < installedTargets.length; i++) {
            var targetName = String(installedTargets[i]);
            if (targetName === preferredPrefix || targetName.indexOf(preferredPrefix + ".") === 0) return targetName;
            if (!fallbackTarget && targetName.indexOf("illustrator") === 0) fallbackTarget = targetName;
        }
        if (fallbackTarget) return BridgeTalk.getSpecifier("illustrator") || fallbackTarget;
        return "";
    }

    /**
     * Illustrator が起動していなければ起動し、応答するまで待つ
     * @param {string} illustratorTarget - 送り先
     * @param {Object} progress - 進捗
     * @returns {boolean} 起動していれば true
     */
    function launchIllustrator(illustratorTarget, progress) {
        if (BridgeTalk.isRunning(illustratorTarget)) return true;
        BridgeTalk.launch(illustratorTarget);
        var startTime = new Date().getTime();
        while (!BridgeTalk.isRunning(illustratorTarget)) {
            var elapsedSeconds = Math.floor((new Date().getTime() - startTime) / 1000);
            if (elapsedSeconds >= ILLUSTRATOR_LAUNCH_SECONDS) return false;
            progress.update(getLabel("progress.launching", { seconds: elapsedSeconds }), 0);
            $.sleep(500);
        }
        return true;
    }

    /**
     * 実行ごとの作業フォルダー（画像の書き出し先）を作る。前回のリンクを上書きしないように、日時の名前にする
     * @param {File} pdfFile - 配置しているファイル
     * @returns {Folder} 作ったフォルダー
     */
    function createRunFolder(pdfFile) {
        var baseFolder = new Folder(Folder.userData.fsName + "/" + SCRIPT_NAME);
        if (!baseFolder.exists) baseFolder.create();
        var now = new Date();
        var stamp = now.getFullYear() + padNumber(now.getMonth() + 1, 2) + padNumber(now.getDate(), 2) + "-" +
            padNumber(now.getHours(), 2) + padNumber(now.getMinutes(), 2) + padNumber(now.getSeconds(), 2);
        var baseName = decodeURI(pdfFile.name).replace(/\.[^.]+$/, "").replace(/[\/\\:*?"<>|]/g, "_");
        var runFolder = new Folder(baseFolder.fsName + "/" + baseName + "-" + stamp);
        var suffix = 2;
        while (runFolder.exists) {
            runFolder = new Folder(baseFolder.fsName + "/" + baseName + "-" + stamp + "-" + suffix);
            suffix++;
        }
        runFolder.create();
        return runFolder;
    }

    /**
     * 数値を桁数にそろえてゼロで埋める
     * @param {number} value - 数値
     * @param {number} digits - 桁数
     * @returns {string} ゼロ埋めした文字列
     */
    function padNumber(value, digits) {
        var text = String(value);
        while (text.length < digits) text = "0" + text;
        return text;
    }

    /**
     * Illustrator に送るソースを組み立てる（関数の toString() を、終わりの目印で切り出す）
     * @returns {string} ソース
     */
    function buildIllustratorSource() {
        return getBundledFunctionSource(serializeToSource, "serializeToSource") + "\n" +
            getBundledFunctionSource(extractPdfPageInIllustrator, "extractPdfPageInIllustrator");
    }

    /**
     * 関数のソースを、宣言の行から終わりの目印の手前まで取り出して閉じる
     * （toString() は前後のコメントを含めることがあるため）
     * @param {Function} bundledFunction - 送る関数
     * @param {string} functionName - 関数名
     * @returns {string} 関数のソース
     */
    function getBundledFunctionSource(bundledFunction, functionName) {
        var source = bundledFunction.toString().replace(/\r\n?/g, "\n");
        var startIndex = source.indexOf("function " + functionName);
        var endIndex = source.lastIndexOf("@@bundle-end@@");
        endIndex = source.lastIndexOf("/*", endIndex);
        return source.substring(startIndex, endIndex) + "\n}\n";
    }

    /* ここから下の2つの関数は Illustrator にも送る。ASCII だけで書き、関数の中にコメント・バックスラッシュを書かない
       The next two functions are also sent to Illustrator: ASCII only, no comments or backslashes inside */

    function serializeToSource(value) {
        var quoteMark = String.fromCharCode(34);
        var backslash = String.fromCharCode(92);
        function toHex4(code) {
            var hexText = code.toString(16);
            while (hexText.length < 4) hexText = "0" + hexText;
            return hexText;
        }
        function quoteText(text) {
            var parts = [quoteMark];
            for (var i = 0; i < text.length; i++) {
                var code = text.charCodeAt(i);
                if (code < 32 || code > 126 || code === 34 || code === 92) parts.push(backslash + "u" + toHex4(code));
                else parts.push(text.charAt(i));
            }
            parts.push(quoteMark);
            return parts.join("");
        }
        function encodeValue(item) {
            if (item === null || item === undefined) return "null";
            var kind = typeof item;
            if (kind === "number") return isFinite(item) ? String(Math.round(item * 10000) / 10000) : "0";
            if (kind === "boolean") return item ? "true" : "false";
            if (kind === "string") return quoteText(item);
            var parts = [];
            if (item instanceof Array) {
                for (var i = 0; i < item.length; i++) parts.push(encodeValue(item[i]));
                return "[" + parts.join(",") + "]";
            }
            for (var key in item) {
                if (item.hasOwnProperty(key)) parts.push(quoteText(key) + ":" + encodeValue(item[key]));
            }
            return "{" + parts.join(",") + "}";
        }
        return encodeValue(value);
        /* @@bundle-end@@ */
    }

    function extractPdfPageInIllustrator(jobSource) {
        var job = eval("(" + jobSource + ")");
        var result = {
            ok: false, error: "", alreadyOpen: false, artboard: [0, 0], contentBounds: null, items: [],
            counts: { emptyPaths: 0, hidden: 0, imageErrors: 0, skippedLayers: 0, symbols: 0, appearance: 0, shadows: 0, splitAppearance: 0 },
            rasterReasons: {}, imageError: "", shadowGroups: []
        };
        var isAi = job.sourceKind === "ai";
        var workLayerName = "IdConvertPlacedPdfToObjects work";
        var workLayer = null;
        var artboardMask = null;
        var rasterExtensions = { jpg: true, jpeg: true, jpe: true, tif: true, tiff: true, psd: true, psb: true, png: true, gif: true, bmp: true };
        var pdfOptions = app.preferences.PDFFileOptions;
        var savedPageToOpen = pdfOptions.pageToOpen;
        var savedCropBox = pdfOptions.pDFCropToBox;
        var savedInteraction = app.userInteractionLevel;
        var sourceDoc = null;
        var sourcePath = "";
        var captureDoc = null;
        var imageCount = 0;
        var orderCount = 0;
        var artboardLeft = 0;
        var artboardTop = 0;
        var contentBounds = null;
        var appearanceDoc = null;
        var appearanceDocPath = "";
        var splitDepth = 0;
        var effectGroups = [];
        var shadowGroupCount = 0;
        var scanStyles = null;
        var scanText = "";
        var scanPath = "";
        var styleAnalyses = {};
        var SCAN_PREFIX = "IdConvertScan";
        var SCAN_SIZE_LIMIT = 50000000;
        var CR = String.fromCharCode(13);
        var LF = String.fromCharCode(10);
        var SHADOW_BLENDS = ["NORMAL", "MULTIPLY", "SCREEN", "OVERLAY", "SOFTLIGHT", "HARDLIGHT", "COLORDODGE", "COLORBURN", "DARKEN", "LIGHTEN", "DIFFERENCE", "EXCLUSION", "HUE", "SATURATIONBLEND", "COLORBLEND", "LUMINOSITY"];

        function enumName(value) {
            var text = String(value);
            var dotIndex = text.lastIndexOf(".");
            return dotIndex >= 0 ? text.substring(dotIndex + 1) : text;
        }
        function toLocalPoint(point) {
            return [point[0] - artboardLeft, artboardTop - point[1]];
        }
        function toLocalBounds(bounds) {
            return [bounds[0] - artboardLeft, artboardTop - bounds[1], bounds[2] - artboardLeft, artboardTop - bounds[3]];
        }
        function unionBounds(first, second) {
            if (!first) return [second[0], second[1], second[2], second[3]];
            return [Math.min(first[0], second[0]), Math.min(first[1], second[1]), Math.max(first[2], second[2]), Math.max(first[3], second[3])];
        }
        function nextOrder() {
            orderCount++;
            return orderCount;
        }
        function intersectBounds(first, second) {
            var area = [Math.max(first[0], second[0]), Math.max(first[1], second[1]), Math.min(first[2], second[2]), Math.min(first[3], second[3])];
            return (area[0] < area[2] && area[1] < area[3]) ? area : null;
        }
        function isInsideRectangleMask(item, mask) {
            if (!isRectangleMask(mask)) return false;
            var itemBounds = toLocalBounds(item.visibleBounds);
            var area = mask.bounds;
            var tolerance = 0.5;
            return itemBounds[0] >= area[0] - tolerance && itemBounds[1] >= area[1] - tolerance && itemBounds[2] <= area[2] + tolerance && itemBounds[3] <= area[3] + tolerance;
        }
        function findArtboardPlacement(item) {
            var itemBounds = toLocalBounds(item.visibleBounds);
            var area = artboardMask.bounds;
            var tolerance = 0.01;
            if (!intersectBounds(itemBounds, area)) return "outside";
            if (itemBounds[0] >= area[0] - tolerance && itemBounds[1] >= area[1] - tolerance && itemBounds[2] <= area[2] + tolerance && itemBounds[3] <= area[3] + tolerance) return "inside";
            return "crossing";
        }
        function createArtboardMask(width, height) {
            var corners = [[0, 0], [width, 0], [width, height], [0, height]];
            var points = [];
            for (var i = 0; i < corners.length; i++) points.push([corners[i], corners[i], corners[i]]);
            return { subpaths: [{ points: points, closed: true }], bounds: [0, 0, width, height] };
        }
        function hasExtraAppearance(item, paint) {
            var geometric = item.geometricBounds;
            var visible = item.visibleBounds;
            var allowance = 1;
            if (paint.stroke) allowance += paint.strokeWidth / 2 * (paint.join === "MITERENDJOIN" ? Math.min(Math.max(paint.miter, 1), 4) : 1);
            return visible[0] < geometric[0] - allowance || visible[1] > geometric[1] + allowance ||
                visible[2] > geometric[2] + allowance || visible[3] < geometric[3] - allowance;
        }
        function pushItem(record) {
            if (effectGroups.length > 0) record.effectGroups = effectGroups.slice();
            result.items.push(record);
        }
        function trimText(text) {
            var start = 0;
            var end = text.length;
            while (start < end && text.charCodeAt(start) <= 32) start++;
            while (end > start && text.charCodeAt(end - 1) <= 32) end--;
            return text.substring(start, end);
        }
        function endsWith(text, tail) {
            return text.length >= tail.length && text.substring(text.length - tail.length) === tail;
        }
        function getAppearanceDoc() {
            if (!appearanceDoc) {
                appearanceDoc = app.documents.add(sourceDoc.documentColorSpace, 100, 100);
                var styles = appearanceDoc.graphicStyles;
                for (var i = styles.length - 1; i >= 1; i--) {
                    try {
                        styles[i].remove();
                    } catch (styleError) {}
                }
                app.activeDocument = sourceDoc;
            }
            return appearanceDoc;
        }
        function createProbeSaveOptions() {
            var saveOptions = new IllustratorSaveOptions();
            saveOptions.compressed = false;
            saveOptions.pdfCompatible = false;
            saveOptions.embedICCProfile = false;
            saveOptions.embedLinkedFiles = false;
            return saveOptions;
        }
        function readBinaryText(file) {
            file.encoding = "BINARY";
            file.open("r");
            var text = file.read();
            file.close();
            return text;
        }
        function splitLines(text) {
            return text.split(CR + LF).join(CR).split(LF).join(CR).split(CR);
        }
        function readAppearanceText(item) {
            var probeDoc = getAppearanceDoc();
            var copy = item.duplicate(probeDoc.layers[0], ElementPlacement.PLACEATEND);
            var text = "";
            try {
                if (copy.hidden) copy.hidden = false;
                var probeFile = new File(job.outputFolder + "/appearance-probe.ai");
                probeDoc.saveAs(probeFile, createProbeSaveOptions());
                appearanceDocPath = probeFile.fsName;
                text = readBinaryText(probeFile);
            } finally {
                copy.remove();
                app.activeDocument = sourceDoc;
            }
            return text;
        }
        function nameScanItems(container, state) {
            var items = container.pageItems;
            for (var i = 0; i < items.length; i++) {
                var item = items[i];
                state.count++;
                try {
                    item.name = SCAN_PREFIX + state.count;
                } catch (nameError) {}
                if (item.typename === "GroupItem") nameScanItems(item, state);
            }
        }
        function nameScanLayer(layer, state) {
            nameScanItems(layer, state);
            for (var i = 0; i < layer.layers.length; i++) nameScanLayer(layer.layers[i], state);
        }
        function readScanStyle(text, position) {
            var lines = splitLines(text.substring(position, position + 4000));
            for (var i = 1; i < lines.length - 2; i++) {
                if (lines[i] !== "%_;") continue;
                if (lines[i + 1] !== "%_") return "";
                var line = lines[i + 2];
                if (line.indexOf("%_") === 0) line = line.substring(2);
                return (line.indexOf("1 (") === 0 && endsWith(line, ") XW")) ? line.substring(3, line.length - 4) : "";
            }
            return null;
        }
        function scanAppearances() {
            var state = { count: 0 };
            for (var i = 0; i < sourceDoc.layers.length; i++) nameScanLayer(sourceDoc.layers[i], state);
            if (state.count === 0) return;
            var scanFile = new File(job.outputFolder + "/appearance-scan.ai");
            sourceDoc.saveAs(scanFile, createProbeSaveOptions());
            scanPath = scanFile.fsName;
            sourcePath = sourceDoc.fullName.fsName;
            if (scanFile.length > SCAN_SIZE_LIMIT) return;
            var text = readBinaryText(scanFile);
            var styles = {};
            var marker = "%_/XMLUID : (" + SCAN_PREFIX;
            var position = text.indexOf(marker);
            while (position >= 0) {
                var nameStart = position + 13;
                var nameEnd = text.indexOf(")", nameStart);
                if (nameEnd < 0) break;
                var styleName = readScanStyle(text, nameEnd);
                if (styleName !== null) styles[text.substring(nameStart, nameEnd)] = styleName;
                position = text.indexOf(marker, nameEnd);
            }
            scanText = text;
            scanStyles = styles;
        }
        function findScanStyle(item) {
            if (!scanStyles) return null;
            var name = "";
            try {
                name = item.name;
            } catch (nameError) {
                return null;
            }
            return scanStyles.hasOwnProperty(name) ? scanStyles[name] : null;
        }
        function needsAppearanceCheck(item, boundsCheck) {
            var styleName = findScanStyle(item);
            if (styleName !== null) return styleName !== "";
            try {
                return boundsCheck();
            } catch (boundsError) {
                return false;
            }
        }
        function findStyleName(text) {
            var layerStart = text.indexOf("%AI5_BeginLayer");
            if (layerStart < 0) return "";
            var position = text.lastIndexOf("%AI5_EndLayer");
            if (position < layerStart) position = text.length;
            while (position > layerStart) {
                var markIndex = text.lastIndexOf(") XW", position);
                if (markIndex < layerStart) return "";
                var lineStart = Math.max(text.lastIndexOf(CR, markIndex), text.lastIndexOf(LF, markIndex)) + 1;
                var line = text.substring(lineStart, markIndex + 4);
                if (line.indexOf("1 (") === 0) return line.substring(3, line.length - 4);
                position = lineStart - 1;
            }
            return "";
        }
        function readStyleLines(text, styleName) {
            var stylesStart = text.indexOf("%AI9_BeginArtStyles");
            if (stylesStart < 0) return null;
            var start = text.indexOf("(" + styleName + ") /Name ,", stylesStart);
            if (start < 0) return null;
            var end = text.indexOf("/KnownStyle :", start);
            var stylesEnd = text.indexOf("%AI9_EndArtStyles", start);
            if (end < 0 || (stylesEnd >= 0 && stylesEnd < end)) end = stylesEnd;
            if (end < 0) return null;
            return splitLines(text.substring(start, end));
        }
        function isStyleColorLine(line) {
            return endsWith(line, " k") || endsWith(line, " g") || endsWith(line, " Xa");
        }
        function readStyleValue(node, line) {
            var keyStart = line.indexOf(" (");
            var keyEnd = line.lastIndexOf(")");
            var typeStart = line.indexOf(" /");
            if (keyStart < 0 || keyEnd < keyStart || typeStart < 0 || typeStart > keyStart) return;
            var typeName = line.substring(typeStart + 2, keyStart);
            if (typeName !== "Real" && typeName !== "Int" && typeName !== "Bool") return;
            var value = Number(line.substring(0, typeStart));
            if (!isNaN(value)) node.values[line.substring(keyStart + 2, keyEnd)] = value;
        }
        function parseStyleTree(lines) {
            var root = { name: "", compound: true, visible: true, children: [], values: {}, color: "" };
            var stack = [root];
            var lastColor = "";
            for (var i = 0; i < lines.length; i++) {
                var line = trimText(lines[i]);
                if (line === "/CompoundFilter :" || line === "/BasicFilter :") {
                    var nameLine = i + 1 < lines.length ? lines[i + 1] : "";
                    var node = {
                        name: nameLine.substring(nameLine.indexOf("(") + 1, nameLine.indexOf(")")),
                        compound: line === "/CompoundFilter :", visible: true, children: [], values: {}, color: ""
                    };
                    stack[stack.length - 1].children.push(node);
                    stack.push(node);
                    lastColor = "";
                } else if (line === ";" || line === "; /Dict ;") {
                    if (stack.length > 1) stack.pop();
                } else if (stack.length > 1) {
                    var current = stack[stack.length - 1];
                    if (line === "0 /Visible ,") current.visible = false;
                    else if (line === "(sclr) ,") current.color = lastColor;
                    else if (isStyleColorLine(line)) lastColor = line;
                    else readStyleValue(current, line);
                }
            }
            return root;
        }
        function isBasicStack(stackNode) {
            var fills = 0;
            var strokes = 0;
            for (var i = 0; i < stackNode.children.length; i++) {
                var node = stackNode.children[i];
                if (!node.visible || node.name === "Conduit Filter") continue;
                if (node.compound) return false;
                if (node.name === "Fill Style Filter") fills++;
                else if (node.name === "Stroke Style Filter") strokes++;
                else return false;
            }
            return fills <= 1 && strokes <= 1;
        }
        function analyzeAppearance(item) {
            var styleName = findScanStyle(item);
            if (styleName === "") return { kind: "none" };
            if (styleName !== null) {
                if (!styleAnalyses.hasOwnProperty(styleName)) styleAnalyses[styleName] = analyzeStyle(scanText, styleName);
                return styleAnalyses[styleName];
            }
            var text = readAppearanceText(item);
            return analyzeStyle(text, findStyleName(text));
        }
        function analyzeStyle(text, styleName) {
            if (!styleName) return { kind: "unknown" };
            var lines = readStyleLines(text, styleName);
            if (!lines) return { kind: "unknown" };
            var root = parseStyleTree(lines);
            var chain = root.children.length === 1 ? root.children[0] : null;
            if (!chain || chain.name !== "Chain Style Filter") return { kind: "other" };
            var shadowNode = null;
            var cornerRadius = 0;
            var hasOther = false;
            var lastEffect = null;
            for (var i = 0; i < chain.children.length; i++) {
                var node = chain.children[i];
                if (!node.visible || node.name === "Blend Style Filter") continue;
                if (node.name === "Stack Style Filter" && isBasicStack(node)) continue;
                lastEffect = node;
                if (node.name === "Adobe Drop Shadow" && !node.compound && !shadowNode) shadowNode = node;
                else if (node.name === "Adobe Round Corners" && !node.compound && cornerRadius === 0 && readNumber(node.values, "radius", 0) > 0) cornerRadius = readNumber(node.values, "radius", 0);
                else hasOther = true;
            }
            if (!hasOther) return { kind: (shadowNode || cornerRadius > 0) ? "simple" : "none", node: shadowNode, corners: cornerRadius };
            return { kind: "other", node: (shadowNode && shadowNode === lastEffect) ? shadowNode : null, corners: 0 };
        }
        function parseStyleColor(line) {
            var parts = line.split(" ");
            var values = [];
            for (var i = 0; i < parts.length - 1; i++) {
                if (parts[i] !== "") values.push(Number(parts[i]));
            }
            var operator = parts[parts.length - 1];
            if (operator === "k" && values.length === 4) return { space: "CMYK", values: [values[0] * 100, values[1] * 100, values[2] * 100, values[3] * 100] };
            if (operator === "g" && values.length === 1) return { space: "GRAY", values: [(1 - values[0]) * 100] };
            if (operator === "Xa" && values.length >= 3) {
                var rgbStart = values.length - 3;
                return { space: "RGB", values: [values[rgbStart] * 255, values[rgbStart + 1] * 255, values[rgbStart + 2] * 255] };
            }
            return null;
        }
        function darkenColor(color, darkness) {
            if (!color) return null;
            if (color.space === "CMYK") return { space: "CMYK", values: [color.values[0], color.values[1], color.values[2], Math.min(100, color.values[3] + darkness)] };
            if (color.space === "GRAY") return { space: "GRAY", values: [Math.min(100, color.values[0] + darkness)] };
            return null;
        }
        function readNumber(values, key, fallback) {
            return (typeof values[key] === "number" && isFinite(values[key])) ? values[key] : fallback;
        }
        function describeShadow(node, baseColor) {
            var values = node.values;
            var color = readNumber(values, "csrc", 0) === 1 ? darkenColor(baseColor, readNumber(values, "dark", 100)) : parseStyleColor(node.color);
            if (!color) return null;
            return {
                x: readNumber(values, "horz", 7), y: readNumber(values, "vert", 7), blur: readNumber(values, "blur", 5),
                opacity: readNumber(values, "opac", 0.75) * 100, blend: SHADOW_BLENDS[readNumber(values, "blnd", 1)] || "MULTIPLY", color: color
            };
        }
        function checkAppearance(item, baseColor) {
            var analysis = null;
            try {
                analysis = analyzeAppearance(item);
            } catch (analysisError) {
                analysis = { kind: "unknown" };
            }
            if (analysis.kind === "none") return { shadow: null, needsSplit: false, splitShadow: null, corners: 0 };
            var shadow = analysis.node ? describeShadow(analysis.node, baseColor) : null;
            if (analysis.kind === "simple" && (shadow || !analysis.node)) return { shadow: shadow, needsSplit: false, splitShadow: null, corners: analysis.corners };
            return { shadow: null, needsSplit: true, splitShadow: analysis.kind === "other" ? shadow : null, corners: 0 };
        }
        function collectLeafKinds(item, kinds) {
            if (item.typename === "GroupItem") {
                for (var i = 0; i < item.pageItems.length; i++) collectLeafKinds(item.pageItems[i], kinds);
            } else if (item.typename === "CompoundPathItem") {
                kinds.push("path");
            } else {
                kinds.push(item.typename === "RasterItem" || item.typename === "PlacedItem" ? "raster" : (item.typename === "PathItem" ? "path" : "other"));
            }
        }
        function findRasterLeaves(item, rasters) {
            if (item.typename === "GroupItem") {
                for (var i = 0; i < item.pageItems.length; i++) findRasterLeaves(item.pageItems[i], rasters);
            } else if (item.typename === "RasterItem" || item.typename === "PlacedItem") {
                rasters.push(item);
            }
        }
        function isVectorFrontRasterBack(item) {
            var kinds = [];
            collectLeafKinds(item, kinds);
            var seenRaster = false;
            var vectorCount = 0;
            for (var i = 0; i < kinds.length; i++) {
                if (kinds[i] === "other") return false;
                if (kinds[i] === "raster") seenRaster = true;
                else if (seenRaster) return false;
                else vectorCount++;
            }
            return vectorCount > 0;
        }
        function hasTextInside(item) {
            if (item.typename === "TextFrame") return true;
            if (item.typename !== "GroupItem") return false;
            for (var i = 0; i < item.pageItems.length; i++) {
                if (hasTextInside(item.pageItems[i])) return true;
            }
            return false;
        }
        function splitAppearance(item, clipMask, inheritedBlend, shadow) {
            if (!workLayer || splitDepth > 0 || hasTextInside(item)) return false;
            app.activeDocument = sourceDoc;
            var copy = item.duplicate(workLayer, ElementPlacement.PLACEATEND);
            copy.hidden = false;
            copy.locked = false;
            sourceDoc.selection = null;
            copy.selected = true;
            app.redraw();
            app.executeMenuCommand("expandStyle");
            var selected = sourceDoc.selection;
            var expanded = [];
            for (var i = 0; i < selected.length; i++) expanded.push(selected[i]);
            sourceDoc.selection = null;
            if (expanded.length !== 1 || !isVectorFrontRasterBack(expanded[0])) {
                for (var r = 0; r < expanded.length; r++) {
                    try {
                        expanded[r].remove();
                    } catch (removeError) {}
                }
                try {
                    copy.remove();
                } catch (copyError) {}
                return false;
            }
            var rasters = [];
            findRasterLeaves(expanded[0], rasters);
            var nativeShadow = shadow && rasters.length === 1;
            if (nativeShadow) {
                rasters[0].remove();
                shadowGroupCount++;
                result.shadowGroups.push({ id: shadowGroupCount, shadow: shadow });
                result.counts.shadows++;
                effectGroups.push(shadowGroupCount);
            }
            splitDepth++;
            try {
                processItem(expanded[0], clipMask, inheritedBlend);
            } finally {
                splitDepth--;
                if (nativeShadow) effectGroups.pop();
                expanded[0].remove();
            }
            return true;
        }
        function hasGroupEffect(group) {
            var children = group.pageItems;
            var childArea = null;
            for (var i = 0; i < children.length; i++) {
                if (children[i].hidden) continue;
                var childBounds = children[i].visibleBounds;
                childArea = childArea ? [Math.min(childArea[0], childBounds[0]), Math.max(childArea[1], childBounds[1]), Math.max(childArea[2], childBounds[2]), Math.min(childArea[3], childBounds[3])] : childBounds;
            }
            if (!childArea) return false;
            var visible = group.visibleBounds;
            var allowance = 1;
            return visible[0] < childArea[0] - allowance || visible[1] > childArea[1] + allowance ||
                visible[2] > childArea[2] + allowance || visible[3] < childArea[3] - allowance;
        }
        function processSymbol(item, clipMask, inheritedBlend) {
            if (!workLayer) {
                addImage(item, clipMask, "symbol", inheritedBlend);
                return;
            }
            var holder = workLayer.groupItems.add();
            try {
                item.duplicate(holder, ElementPlacement.PLACEATEND);
                holder.symbolItems[0].breakLink();
            } catch (breakError) {
                holder.remove();
                addImage(item, clipMask, "symbol", inheritedBlend);
                return;
            }
            result.counts.symbols++;
            processGroup(holder, clipMask, inheritedBlend);
            holder.remove();
        }
        function describeColor(color) {
            var kind = color.typename;
            if (kind === "NoColor") return null;
            if (kind === "RGBColor") return { space: "RGB", values: [color.red, color.green, color.blue] };
            if (kind === "CMYKColor") return { space: "CMYK", values: [color.cyan, color.magenta, color.yellow, color.black] };
            if (kind === "GrayColor") return { space: "GRAY", values: [color.gray] };
            if (kind === "LabColor") return { space: "LAB", values: [color.l, color.a, color.b] };
            if (kind === "SpotColor") return { space: "SPOT", name: color.spot.name, tint: color.tint, base: describeColor(color.spot.color) };
            if (kind === "GradientColor") return describeGradient(color);
            return { space: "UNSUPPORTED", kind: kind };
        }
        function describeGradient(color) {
            var description = null;
            try {
                var gradient = color.gradient;
                var matrix = color.matrix;
                var radians = color.angle * Math.PI / 180;
                var originX = color.origin[0];
                var originY = color.origin[1];
                var endX = originX + Math.cos(radians) * color.length;
                var endY = originY + Math.sin(radians) * color.length;
                var sideX = originX - Math.sin(radians) * color.length;
                var sideY = originY + Math.cos(radians) * color.length;
                description = {
                    space: "GRADIENT", gradientType: enumName(gradient.type), stops: [],
                    start: toLocalPoint(transformPoint(matrix, originX, originY)),
                    end: toLocalPoint(transformPoint(matrix, endX, endY)),
                    side: toLocalPoint(transformPoint(matrix, sideX, sideY))
                };
                var stops = gradient.gradientStops;
                for (var i = 0; i < stops.length; i++) {
                    description.stops.push({ color: describeColor(stops[i].color), ramp: stops[i].rampPoint, mid: stops[i].midPoint, opacity: stops[i].opacity });
                }
            } catch (gradientError) {
                description = { space: "UNSUPPORTED", kind: "Gradient" };
            }
            return description;
        }
        function transformPoint(matrix, x, y) {
            return [matrix.mValueA * x + matrix.mValueC * y + matrix.mValueTX, matrix.mValueB * x + matrix.mValueD * y + matrix.mValueTY];
        }
        function findRasterReason(colorDescription) {
            if (!colorDescription) return "";
            if (colorDescription.space === "UNSUPPORTED") return colorDescription.kind === "PatternColor" ? "pattern" : "unsupportedColor";
            if (colorDescription.space !== "GRADIENT") return "";
            if (colorDescription.gradientType !== "LINEAR" && colorDescription.gradientType !== "RADIAL") return "freeformGradient";
            if (job.rasterizeGradients) return "gradient";
            for (var i = 0; i < colorDescription.stops.length; i++) {
                var stopColor = colorDescription.stops[i].color;
                if (!stopColor || stopColor.space === "UNSUPPORTED" || stopColor.space === "GRADIENT") return "unsupportedColor";
            }
            return "";
        }
        function readSubpath(pathItem) {
            var points = [];
            var pathPoints = pathItem.pathPoints;
            for (var i = 0; i < pathPoints.length; i++) {
                var pathPoint = pathPoints[i];
                points.push([toLocalPoint(pathPoint.leftDirection), toLocalPoint(pathPoint.anchor), toLocalPoint(pathPoint.rightDirection)]);
            }
            return { points: points, closed: pathItem.closed };
        }
        function readPaint(pathItem, inheritedBlend) {
            var paint = { fill: null, stroke: null, strokeWidth: 0, cap: "", join: "", miter: 10, dashes: [], blend: "NORMAL" };
            if (pathItem.filled) paint.fill = describeColor(pathItem.fillColor);
            if (pathItem.stroked && pathItem.strokeWidth > 0) {
                paint.stroke = describeColor(pathItem.strokeColor);
                if (paint.stroke) {
                    paint.strokeWidth = pathItem.strokeWidth;
                    paint.cap = enumName(pathItem.strokeCap);
                    paint.join = enumName(pathItem.strokeJoin);
                    paint.miter = pathItem.strokeMiterLimit;
                    var dashes = pathItem.strokeDashes;
                    for (var i = 0; i < dashes.length; i++) paint.dashes.push(dashes[i]);
                }
            }
            paint.blend = enumName(pathItem.blendingMode);
            if (paint.blend === "NORMAL" && inheritedBlend) paint.blend = inheritedBlend;
            return paint;
        }
        function readMask(maskItem) {
            var subpaths = [];
            if (maskItem.typename === "CompoundPathItem") {
                for (var i = 0; i < maskItem.pathItems.length; i++) subpaths.push(readSubpath(maskItem.pathItems[i]));
            } else {
                subpaths.push(readSubpath(maskItem));
            }
            return { subpaths: subpaths, bounds: toLocalBounds(maskItem.geometricBounds) };
        }
        function isRectangleMask(mask) {
            if (mask.subpaths.length !== 1) return false;
            var points = mask.subpaths[0].points;
            if (points.length !== 4) return false;
            for (var i = 0; i < 4; i++) {
                var current = points[i];
                var following = points[(i + 1) % 4];
                for (var k = 0; k < 2; k++) {
                    if (Math.abs(current[k * 2][0] - current[1][0]) > 0.01 || Math.abs(current[k * 2][1] - current[1][1]) > 0.01) return false;
                }
                var isVertical = Math.abs(current[1][0] - following[1][0]) < 0.01;
                var isHorizontal = Math.abs(current[1][1] - following[1][1]) < 0.01;
                if (!isVertical && !isHorizontal) return false;
            }
            return true;
        }
        function findMaskItem(group) {
            var children = group.pageItems;
            for (var i = 0; i < children.length; i++) {
                var child = children[i];
                if (child.typename === "PathItem" && child.clipping) return child;
                if (child.typename === "CompoundPathItem" && child.pathItems.length > 0 && child.pathItems[0].clipping) return child;
            }
            return null;
        }
        function isMaskWithoutEffect(mask, maskItem, group) {
            if (!isRectangleMask(mask)) return false;
            var children = group.pageItems;
            var contentArea = null;
            for (var i = 0; i < children.length; i++) {
                if (children[i] === maskItem || children[i].hidden) continue;
                contentArea = unionBounds(contentArea, toLocalBounds(children[i].visibleBounds));
            }
            if (!contentArea) return true;
            var maskArea = mask.bounds;
            var tolerance = 0.5;
            return contentArea[0] >= maskArea[0] - tolerance && contentArea[1] >= maskArea[1] - tolerance &&
                contentArea[2] <= maskArea[2] + tolerance && contentArea[3] <= maskArea[3] + tolerance;
        }
        function padNumber(value) {
            var text = String(value);
            while (text.length < 3) text = "0" + text;
            return text;
        }
        function captureItem(item) {
            if (!captureDoc) {
                captureDoc = app.documents.add(DocumentColorSpace.RGB, Math.max(result.artboard[0], 100), Math.max(result.artboard[1], 100));
                app.activeDocument = sourceDoc;
            }
            var copy = item.duplicate(captureDoc.layers[0], ElementPlacement.PLACEATEND);
            if (copy.hidden) copy.hidden = false;
            imageCount++;
            var imageFile = new File(job.outputFolder + "/image-" + padNumber(imageCount) + ".png");
            var captureOptions = new ImageCaptureOptions();
            captureOptions.resolution = job.resolution;
            captureOptions.antiAliasing = true;
            captureOptions.transparency = true;
            try {
                captureDoc.imageCapture(imageFile, copy.visibleBounds, captureOptions);
            } finally {
                copy.remove();
            }
            return imageFile.fsName;
        }
        function readBlend(item, inheritedBlend) {
            var blend = "NORMAL";
            try {
                blend = enumName(item.blendingMode);
            } catch (blendError) {
                blend = "NORMAL";
            }
            return (blend === "NORMAL" && inheritedBlend) ? inheritedBlend : blend;
        }
        function addImage(item, clipMask, reason, inheritedBlend, pngReason) {
            var record = {
                type: "image", order: nextOrder(), file: "", original: false, bounds: toLocalBounds(item.visibleBounds), clip: clipMask,
                reason: reason, pngReason: reason ? "" : (pngReason || ""), blend: readBlend(item, inheritedBlend)
            };
            try {
                record.file = captureItem(item);
            } catch (captureError) {
                result.counts.imageErrors++;
                if (!result.imageError) result.imageError = String(captureError);
                return;
            }
            if (reason) result.rasterReasons[reason] = (result.rasterReasons[reason] || 0) + 1;
            pushItem(record);
        }
        function findLinkedFile(item) {
            var linkedFile = null;
            try {
                linkedFile = item.file;
            } catch (fileError) {
                linkedFile = null;
            }
            return (linkedFile && linkedFile.exists) ? linkedFile : null;
        }
        function isUprightPlacement(matrix) {
            var tolerance = (Math.abs(matrix.mValueA) + Math.abs(matrix.mValueD)) * 0.0001;
            return Math.abs(matrix.mValueB) <= tolerance && Math.abs(matrix.mValueC) <= tolerance && matrix.mValueA > 0 && matrix.mValueD < 0;
        }
        function addPlacedImage(item, clipMask, inheritedBlend) {
            var linkedFile = findLinkedFile(item);
            if (!linkedFile) {
                addImage(item, clipMask, "", inheritedBlend, "missingLink");
                return;
            }
            var extensionMatch = linkedFile.name.match(/[.]([A-Za-z0-9]+)$/);
            var extension = extensionMatch ? extensionMatch[1].toLowerCase() : "";
            if (!rasterExtensions[extension]) {
                addImage(item, clipMask, "", inheritedBlend, "placedDocument");
                return;
            }
            var isUpright = false;
            try {
                isUpright = isUprightPlacement(item.matrix);
            } catch (matrixError) {
                isUpright = false;
            }
            if (!isUpright) {
                addImage(item, clipMask, "", inheritedBlend, "transformed");
                return;
            }
            pushItem({
                type: "image", order: nextOrder(), file: linkedFile.fsName, original: true, extension: extension,
                bounds: toLocalBounds(item.geometricBounds), clip: clipMask, reason: "", pngReason: "", blend: readBlend(item, inheritedBlend)
            });
        }
        function hasCurve(subpaths) {
            for (var s = 0; s < subpaths.length; s++) {
                var points = subpaths[s].points;
                for (var i = 0; i < points.length; i++) {
                    var anchor = points[i][1];
                    for (var h = 0; h < 3; h += 2) {
                        if (Math.abs(points[i][h][0] - anchor[0]) > 0.001 || Math.abs(points[i][h][1] - anchor[1]) > 0.001) return true;
                    }
                }
            }
            return false;
        }
        function addPath(item, subpaths, paintSource, clipMask, inheritedBlend) {
            var paint = readPaint(paintSource, inheritedBlend);
            if (!paint.fill && !paint.stroke) {
                result.counts.emptyPaths++;
                return;
            }
            var reason = findRasterReason(paint.fill) || findRasterReason(paint.stroke);
            if (reason) {
                addImage(item, clipMask, reason, inheritedBlend);
                return;
            }
            var evenOdd = false;
            try { evenOdd = subpaths.length > 1 && paintSource.evenodd === true; } catch (evenOddError) { evenOdd = false; }
            var shadow = null;
            var corners = 0;
            var hasExtra = isAi && splitDepth === 0 && needsAppearanceCheck(item, function () {
                return hasExtraAppearance(item, paint);
            });
            if (hasExtra) {
                var appearance = checkAppearance(item, paint.fill || paint.stroke);
                if (appearance.needsSplit || (appearance.corners > 0 && hasCurve(subpaths))) {
                    if (splitAppearance(item, clipMask, inheritedBlend, appearance.splitShadow || appearance.shadow)) {
                        result.counts.splitAppearance++;
                        return;
                    }
                    result.counts.appearance++;
                } else {
                    shadow = appearance.shadow;
                    corners = appearance.corners;
                    if (shadow) result.counts.shadows++;
                }
            }
            var record = { type: "path", order: nextOrder(), subpaths: subpaths, evenOdd: evenOdd, paint: paint, clip: clipMask };
            if (shadow) record.shadow = shadow;
            if (corners > 0) record.corners = corners;
            pushItem(record);
        }
        function readOptionalAttribute(attributes, propertyName) {
            var value = null;
            try {
                value = attributes[propertyName];
            } catch (attributeError) {
                value = null;
            }
            return value === undefined ? null : value;
        }
        function readMojikumi(paragraphAttributes) {
            var mojikumiName = "";
            try {
                mojikumiName = String(paragraphAttributes.mojikumi);
            } catch (mojikumiError) {
                mojikumiName = "";
            }
            return mojikumiName;
        }
        function readManualKerning(character) {
            var kerning = 0;
            try {
                kerning = character.kerning;
            } catch (kerningError) {
                kerning = 0;
            }
            return typeof kerning === "number" && isFinite(kerning) ? kerning : 0;
        }
        function readCharacterFormat(textRange) {
            var attributes = textRange.characterAttributes;
            var font = attributes.textFont;
            var kerningMethod = readOptionalAttribute(attributes, "kerningMethod");
            return {
                font: { name: font.name, family: font.family, style: font.style },
                size: attributes.size, tracking: attributes.tracking, leading: attributes.leading, autoLeading: attributes.autoLeading,
                hScale: attributes.horizontalScale, vScale: attributes.verticalScale, baselineShift: attributes.baselineShift,
                kerningMethod: kerningMethod === null ? null : enumName(kerningMethod),
                proportionalMetrics: readOptionalAttribute(attributes, "proportionalMetrics"),
                tsume: readOptionalAttribute(attributes, "Tsume"),
                akiLeft: readOptionalAttribute(attributes, "akiLeft"), akiRight: readOptionalAttribute(attributes, "akiRight"),
                fill: describeColor(attributes.fillColor), stroke: describeColor(attributes.strokeColor), strokeWeight: attributes.strokeWeight
            };
        }
        function hasTextEffect(frame) {
            var geometric = frame.geometricBounds;
            var visible = frame.visibleBounds;
            var allowance = 1;
            return visible[0] < geometric[0] - allowance || visible[1] > geometric[1] + allowance ||
                visible[2] > geometric[2] + allowance || visible[3] < geometric[3] - allowance;
        }
        function readAreaBounds(frame) {
            var areaShapeBounds = null;
            try {
                areaShapeBounds = frame.textPath.geometricBounds;
            } catch (areaBoundsError) {
                areaShapeBounds = null;
            }
            return toLocalBounds(areaShapeBounds || frame.geometricBounds);
        }
        function readThreadFrames(frame) {
            var frameCount = 1;
            try {
                frameCount = frame.story.textFrames.length;
            } catch (storyError) {
                frameCount = 1;
            }
            if (frameCount < 2) return null;
            var previous = null;
            try {
                previous = frame.previousFrame;
            } catch (previousError) {
                previous = null;
            }
            if (previous) return [];
            var frames = [frame];
            var current = frame;
            while (frames.length < frameCount) {
                var following = null;
                try {
                    following = current.nextFrame;
                } catch (nextError) {
                    following = null;
                }
                if (!following) break;
                frames.push(following);
                current = following;
            }
            return frames;
        }
        function addText(frame, inheritedBlend) {
            var kindName = enumName(frame.kind);
            if (kindName === "PATHTEXT") {
                addImage(frame, null, "pathText", inheritedBlend);
                return;
            }
            var threadFrames = readThreadFrames(frame);
            if (threadFrames && threadFrames.length === 0) return;
            var textSource = threadFrames ? frame.story : frame;
            var matrix = frame.matrix;
            var record = {
                type: "text", order: nextOrder(), kind: kindName, vertical: enumName(frame.orientation) === "VERTICAL",
                angle: Math.atan2(matrix.mValueB, matrix.mValueA) * 180 / Math.PI,
                scale: [Math.sqrt(matrix.mValueA * matrix.mValueA + matrix.mValueB * matrix.mValueB), Math.sqrt(matrix.mValueC * matrix.mValueC + matrix.mValueD * matrix.mValueD)],
                anchor: null, bounds: toLocalBounds(frame.geometricBounds), areaBounds: null, runs: [], paragraphs: [], blend: "NORMAL"
            };
            record.blend = enumName(frame.blendingMode);
            if (record.blend === "NORMAL" && inheritedBlend) record.blend = inheritedBlend;
            if (kindName === "POINTTEXT") record.anchor = toLocalPoint(frame.anchor);
            else record.areaBounds = readAreaBounds(frame);
            if (threadFrames) {
                record.chainBounds = [];
                for (var t = 0; t < threadFrames.length; t++) record.chainBounds.push(readAreaBounds(threadFrames[t]));
            }
            var wholeFormat = readCharacterFormat(textSource.textRange);
            var characters = textSource.textRange.characters;
            var lastRun = null;
            for (var i = 0; i < characters.length; i++) {
                var character = characters[i];
                var characterText = character.contents;
                var format = wholeFormat;
                try {
                    format = readCharacterFormat(character);
                } catch (formatError) {
                    format = wholeFormat;
                }
                var formatKey = serializeToSource(format);
                if (!lastRun || lastRun.key !== formatKey) {
                    lastRun = { key: formatKey, text: "", format: format, count: 0, kerns: [] };
                    record.runs.push(lastRun);
                }
                var manualKerning = i > 0 ? readManualKerning(character) : 0;
                if (manualKerning !== 0) lastRun.kerns.push([lastRun.count, manualKerning]);
                lastRun.text += characterText;
                lastRun.count++;
            }
            for (var r = 0; r < record.runs.length; r++) {
                var run = record.runs[r];
                var flatRun = {};
                for (var formatName in run.format) {
                    if (run.format.hasOwnProperty(formatName)) flatRun[formatName] = run.format[formatName];
                }
                flatRun.text = run.text;
                if (run.kerns.length > 0) flatRun.kerns = run.kerns;
                record.runs[r] = flatRun;
            }
            var paragraphs = textSource.paragraphs;
            for (var p = 0; p < paragraphs.length; p++) {
                var paragraphAttributes = paragraphs[p].paragraphAttributes;
                record.paragraphs.push({
                    justification: enumName(paragraphAttributes.justification),
                    leftIndent: paragraphAttributes.leftIndent, rightIndent: paragraphAttributes.rightIndent,
                    firstLineIndent: paragraphAttributes.firstLineIndent,
                    spaceBefore: paragraphAttributes.spaceBefore, spaceAfter: paragraphAttributes.spaceAfter,
                    mojikumi: readMojikumi(paragraphAttributes)
                });
            }
            if (record.runs.length === 0) return;
            if (isAi && splitDepth === 0 && needsAppearanceCheck(frame, function () { return hasTextEffect(frame); })) {
                var firstFill = null;
                for (var f = 0; f < record.runs.length && !firstFill; f++) firstFill = record.runs[f].fill;
                var appearance = checkAppearance(frame, firstFill);
                var textShadow = appearance.shadow || appearance.splitShadow;
                if (textShadow) {
                    record.shadow = textShadow;
                    result.counts.shadows++;
                }
                if (appearance.needsSplit || appearance.corners > 0) result.counts.appearance++;
            }
            pushItem(record);
        }
        function processGroup(group, clipMask, inheritedBlend) {
            var groupBlend = enumName(group.blendingMode);
            var childBlend = groupBlend !== "NORMAL" ? groupBlend : inheritedBlend;
            var activeMask = clipMask;
            var maskItem = group.clipped ? findMaskItem(group) : null;
            if (maskItem) {
                var mask = readMask(maskItem);
                if (!isMaskWithoutEffect(mask, maskItem, group)) activeMask = mask;
            }
            var children = group.pageItems;
            for (var i = children.length - 1; i >= 0; i--) processItem(children[i], activeMask, childBlend);
        }
        function processItem(item, clipMask, inheritedBlend) {
            if (artboardMask && clipMask === artboardMask) {
                var placement = findArtboardPlacement(item);
                if (placement === "outside") return;
                if (placement === "inside") clipMask = null;
            } else if (clipMask && isInsideRectangleMask(item, clipMask)) {
                clipMask = null;
            }
            if (item.hidden) {
                result.counts.hidden++;
                return;
            }
            var kind = item.typename;
            if (kind === "GroupItem") {
                var groupShadow = null;
                var hasEffect = isAi && splitDepth === 0 && needsAppearanceCheck(item, function () {
                    return hasGroupEffect(item);
                });
                if (hasEffect) {
                    var appearance = checkAppearance(item, null);
                    if (appearance.needsSplit || appearance.corners > 0) {
                        if (splitAppearance(item, clipMask, inheritedBlend, appearance.splitShadow || appearance.shadow)) {
                            result.counts.splitAppearance++;
                            return;
                        }
                        result.counts.appearance++;
                    } else {
                        groupShadow = appearance.shadow;
                    }
                }
                if (!groupShadow) {
                    processGroup(item, clipMask, inheritedBlend);
                    return;
                }
                shadowGroupCount++;
                result.shadowGroups.push({ id: shadowGroupCount, shadow: groupShadow });
                result.counts.shadows++;
                effectGroups.push(shadowGroupCount);
                try {
                    processGroup(item, clipMask, inheritedBlend);
                } finally {
                    effectGroups.pop();
                }
            } else if (kind === "PathItem") {
                if (item.clipping || item.guides) return;
                addPath(item, [readSubpath(item)], item, clipMask, inheritedBlend);
            } else if (kind === "CompoundPathItem") {
                if (item.pathItems.length === 0 || item.pathItems[0].clipping) return;
                var subpaths = [];
                for (var i = 0; i < item.pathItems.length; i++) subpaths.push(readSubpath(item.pathItems[i]));
                addPath(item, subpaths, item.pathItems[0], clipMask, inheritedBlend);
            } else if (kind === "TextFrame") {
                addText(item, inheritedBlend);
            } else if (kind === "PlacedItem") {
                if (isAi) addPlacedImage(item, clipMask, inheritedBlend);
                else addImage(item, clipMask, "", inheritedBlend, "pdfImage");
            } else if (kind === "RasterItem") {
                addImage(item, clipMask, "", inheritedBlend, isAi ? "embedded" : "pdfImage");
            } else if (kind === "SymbolItem") {
                processSymbol(item, clipMask, inheritedBlend);
            } else if (kind === "GraphItem") {
                addImage(item, clipMask, "graph", inheritedBlend);
            } else if (kind === "PluginItem") {
                addImage(item, clipMask, "plugin", inheritedBlend);
            } else if (kind === "MeshItem") {
                addImage(item, clipMask, "mesh", inheritedBlend);
            } else {
                addImage(item, clipMask, "otherObject", inheritedBlend);
            }
        }
        function processLayer(layer) {
            if (layer.name === workLayerName) return;
            if (!layer.visible || (isAi && !layer.printable)) {
                result.counts.skippedLayers++;
                return;
            }
            for (var s = layer.layers.length - 1; s >= 0; s--) processLayer(layer.layers[s]);
            var items = layer.pageItems;
            for (var i = items.length - 1; i >= 0; i--) {
                if (!items[i].hidden) {
                    var itemBounds = toLocalBounds(items[i].visibleBounds);
                    if (artboardMask) itemBounds = intersectBounds(itemBounds, artboardMask.bounds);
                    if (itemBounds) contentBounds = unionBounds(contentBounds, itemBounds);
                }
                processItem(items[i], artboardMask, "");
            }
        }
        function writeText(path, text) {
            var outputFile = new File(path);
            outputFile.encoding = "UTF-8";
            outputFile.lineFeed = "Unix";
            outputFile.open("w");
            outputFile.write(text);
            outputFile.close();
        }

        try {
            var openPaths = {};
            for (var d = 0; d < app.documents.length; d++) {
                try {
                    openPaths[app.documents[d].fullName.fsName] = true;
                } catch (pathError) {
                    openPaths[app.documents[d].name] = true;
                }
            }
            if (!isAi) {
                pdfOptions.pageToOpen = job.pageNumber;
                pdfOptions.pDFCropToBox = PDFBoxType.PDFCROPBOX;
            }
            app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
            sourceDoc = app.open(new File(job.pdfPath));
            sourcePath = sourceDoc.fullName.fsName;
            pdfOptions.pageToOpen = savedPageToOpen;
            pdfOptions.pDFCropToBox = savedCropBox;
            if (openPaths[sourcePath]) {
                result.alreadyOpen = true;
                sourcePath = "";
            } else {
                var artboardIndex = isAi ? job.pageNumber - 1 : 0;
                if (artboardIndex < 0 || artboardIndex >= sourceDoc.artboards.length) throw new Error("Artboard " + job.pageNumber + " was not found.");
                var artboardRect = sourceDoc.artboards[artboardIndex].artboardRect;
                artboardLeft = artboardRect[0];
                artboardTop = artboardRect[1];
                result.artboard = [artboardRect[2] - artboardRect[0], artboardRect[1] - artboardRect[3]];
                if (isAi) {
                    artboardMask = createArtboardMask(result.artboard[0], result.artboard[1]);
                    workLayer = sourceDoc.layers.add();
                    workLayer.name = workLayerName;
                    workLayer.zOrder(ZOrderMethod.SENDTOBACK);
                    try {
                        scanAppearances();
                    } catch (scanError) {
                        scanStyles = null;
                        scanText = "";
                    }
                }
                for (var layerIndex = sourceDoc.layers.length - 1; layerIndex >= 0; layerIndex--) processLayer(sourceDoc.layers[layerIndex]);
                result.contentBounds = contentBounds;
                result.ok = true;
            }
        } catch (extractError) {
            result.error = String(extractError) + (extractError.line ? " (line " + extractError.line + ")" : "");
        }
        try {
            if (captureDoc) captureDoc.close(SaveOptions.DONOTSAVECHANGES);
        } catch (closeCaptureError) {
            result.error = result.error || String(closeCaptureError);
        }
        if (appearanceDoc) {
            try {
                var appearanceClosed = false;
                for (var a = app.documents.length - 1; a >= 0 && appearanceDocPath; a--) {
                    var probePath = "";
                    try {
                        probePath = app.documents[a].fullName.fsName;
                    } catch (probePathError) {
                        probePath = "";
                    }
                    if (probePath === appearanceDocPath) {
                        app.documents[a].close(SaveOptions.DONOTSAVECHANGES);
                        appearanceClosed = true;
                        break;
                    }
                }
                if (!appearanceClosed) appearanceDoc.close(SaveOptions.DONOTSAVECHANGES);
                if (appearanceDocPath) new File(appearanceDocPath).remove();
            } catch (closeAppearanceError) {
                result.error = result.error || String(closeAppearanceError);
            }
        }
        if (sourcePath) {
            for (var c = app.documents.length - 1; c >= 0; c--) {
                var openDoc = app.documents[c];
                var openPath = "";
                try {
                    openPath = openDoc.fullName.fsName;
                } catch (readPathError) {
                    openPath = "";
                }
                if (openPath === sourcePath) {
                    openDoc.close(SaveOptions.DONOTSAVECHANGES);
                    break;
                }
            }
        }
        if (scanPath) {
            try {
                new File(scanPath).remove();
            } catch (removeScanError) {}
        }
        pdfOptions.pageToOpen = savedPageToOpen;
        pdfOptions.pDFCropToBox = savedCropBox;
        app.userInteractionLevel = savedInteraction;
        writeText(job.resultPath, serializeToSource(result));
        writeText(job.donePath, "done");
        return "done";
        /* @@bundle-end@@ */
    }

    var BUNDLED_FUNCTIONS_END = true; /* toString() が直後のコメントを取り込まないように、文を置く / a statement so toString() does not pick up the comment below */

    // =========================================
    // テキストの準備 / Preparing the text
    // =========================================

    /**
     * Illustrator の結果を、InDesign で作るものの一覧にする（塗りのないテキストを除き、文字化けを読み直し、結合する）
     * @param {Object} extraction - Illustrator の結果
     * @param {Object} target - 対象
     * @param {Object} options - オプション
     * @param {Object} progress - 進捗
     * @param {Object} report - 結果
     * @returns {{tasks: Array, extraction: Object}} 作るものの一覧（重なり順）
     */
    function prepareBuildPlan(extraction, target, options, progress, report) {
        report.counts.emptyPaths += extraction.counts.emptyPaths;
        report.counts.hidden += extraction.counts.hidden;
        report.counts.skippedLayers += extraction.counts.skippedLayers || 0;
        report.counts.symbols += extraction.counts.symbols || 0;
        report.counts.appearance += extraction.counts.appearance || 0;
        report.counts.shadows += extraction.counts.shadows || 0;
        report.counts.splitAppearance += extraction.counts.splitAppearance || 0;
        report.rasterReasons = extraction.rasterReasons;
        if (extraction.counts.imageErrors > 0) {
            report.counts.errors += extraction.counts.imageErrors;
            if (!report.firstError) report.firstError = extraction.imageError;
        }

        var tasks = [];
        var textRecords = [];
        for (var i = 0; i < extraction.items.length; i++) {
            var item = extraction.items[i];
            if (item.type === "text") {
                removeUnfilledRuns(item, report);
                if (item.runs.length > 0) textRecords.push(item);
            } else {
                tasks.push(item);
            }
        }

        progress.update(getLabel("progress.rereading"), 0);
        var fragments = createTextFragments(textRecords);
        var garbledFonts = findGarbledFonts(textRecords);
        var garbledFragments = [];
        for (var f = 0; f < fragments.length; f++) {
            if (hasGarbledRun(fragments[f].record, garbledFonts)) garbledFragments.push(fragments[f]);
        }
        if (garbledFragments.length > 0) {
            if (File.fs === "Macintosh") rereadGarbledText(garbledFragments, fragments, target, extraction, options, report);
            else report.counts.garbledOnWindows = garbledFragments.length;
        }
        for (var t = 0; t < textRecords.length; t++) report.counts.kangxi += replaceKangxiRadicals(textRecords[t].runs);
        if (target.sourceKind === "pdf" && File.fs === "Macintosh") {
            var restoredRecords = restoreOutlinedGlyphs(tasks, textRecords, target, report);
            if (restoredRecords.length > 0) {
                tasks = removeGlyphPaths(tasks);
                for (var n = 0; n < restoredRecords.length; n++) textRecords.push(restoredRecords[n]);
                fragments = fragments.concat(createTextFragments(restoredRecords));
            }
        }

        progress.update(getLabel("progress.preparing"), 0);
        var textTasks = buildTextTasks(textRecords, fragments, options, report);
        for (var k = 0; k < textTasks.length; k++) tasks.push(textTasks[k]);
        tasks = sortByOrder(tasks);
        return { tasks: tasks, extraction: extraction };
    }

    /**
     * 塗りのない文字（PowerPoint が太字に見せるための重ね描き）を除く
     * @param {Object} textRecord - テキストの記録
     * @param {Object} report - 結果
     * @returns {void}
     */
    function removeUnfilledRuns(textRecord, report) {
        var keptRuns = [];
        var removedCount = 0;
        for (var i = 0; i < textRecord.runs.length; i++) {
            var run = textRecord.runs[i];
            if (run.fill) keptRuns.push(run);
            else removedCount += run.text.length;
        }
        if (removedCount > 0 && keptRuns.length === 0) report.counts.fillNoneTexts++;
        textRecord.runs = keptRuns;
    }

    /**
     * 結合・読み直しの対象にできるテキスト（横組み・回転なし・ポイント文字・1行）を、位置の情報つきで取り出す
     * @param {Array} textRecords - テキストの記録
     * @returns {Array} 断片の一覧 { record, x0, x1, baseline, size }
     */
    function createTextFragments(textRecords) {
        var fragments = [];
        for (var i = 0; i < textRecords.length; i++) {
            var record = textRecords[i];
            record.fragment = null;
            if (record.kind !== "POINTTEXT" || record.vertical || Math.abs(record.angle) > 0.05) continue;
            /* ドロップシャドウのあるもの・シャドウのあるグループの中のものは、ほかとつながない / Keep text with a shadow, or inside a shadowed group, on its own */
            if (record.shadow || record.effectGroups) continue;
            if (joinRunTexts(record.runs).search(/[\r\n\u0003]/) >= 0) continue;
            var fragment = {
                record: record,
                x0: record.bounds[0],
                x1: record.bounds[2],
                baseline: record.anchor[1],
                size: getLargestSize(record.runs) * record.scale[1]
            };
            record.fragment = fragment;
            fragments.push(fragment);
        }
        return fragments;
    }

    /**
     * 文字の並びの文字列をつなぐ
     * @param {Array} runs - 文字の並び
     * @returns {string} 文字列
     */
    function joinRunTexts(runs) {
        var parts = [];
        for (var i = 0; i < runs.length; i++) parts.push(runs[i].text);
        return parts.join("");
    }

    /**
     * 文字の並びの中で最も大きい文字サイズ
     * @param {Array} runs - 文字の並び
     * @returns {number} 文字サイズ
     */
    function getLargestSize(runs) {
        var largest = 0;
        for (var i = 0; i < runs.length; i++) largest = Math.max(largest, runs[i].size);
        return largest || 12;
    }

    /**
     * 文字化けしているフォントを探す。サブセットの TrueType フォントは、文字コードが「!」から順に振られるので、
     * そのフォントの文字が「!」から始まる狭い範囲にまとまっていれば化けているとみなす
     * @param {Array} textRecords - テキストの記録
     * @returns {Object} フォント名 → true
     */
    function findGarbledFonts(textRecords) {
        var codesByFont = {};
        var invalidByFont = {};
        for (var i = 0; i < textRecords.length; i++) {
            var runs = textRecords[i].runs;
            for (var r = 0; r < runs.length; r++) {
                var fontName = runs[r].font.name;
                if (!codesByFont[fontName]) codesByFont[fontName] = {};
                var text = runs[r].text;
                for (var c = 0; c < text.length; c++) {
                    var code = text.charCodeAt(c);
                    if (code <= 0x20) continue;
                    codesByFont[fontName][code] = true;
                    if (code === 0xFFFD || (code >= 0xE000 && code <= 0xF8FF)) invalidByFont[fontName] = true;
                }
            }
        }
        var garbledFonts = {};
        for (var name in codesByFont) {
            if (!codesByFont.hasOwnProperty(name)) continue;
            if (invalidByFont[name] || isSequentialSubsetCodes(codesByFont[name])) garbledFonts[name] = true;
        }
        return garbledFonts;
    }

    /**
     * 文字コードの集まりが「!」から始まる狭い範囲に詰まっているか
     * @param {Object} codeSet - 文字コード → true
     * @returns {boolean} 詰まっていれば true
     */
    function isSequentialSubsetCodes(codeSet) {
        var distinctCount = 0;
        var maxCode = 0;
        for (var key in codeSet) {
            if (!codeSet.hasOwnProperty(key)) continue;
            var code = Number(key);
            if (code < 0x21 || code > 0xFF) return false;
            distinctCount++;
            maxCode = Math.max(maxCode, code);
        }
        if (!codeSet[0x21]) return false;
        return (maxCode - 0x21 + 1) <= distinctCount * 1.6 + 4;
    }

    /**
     * テキストに文字化けしたフォントの文字が含まれるか
     * @param {Object} textRecord - テキストの記録
     * @param {Object} garbledFonts - findGarbledFonts() の戻り値
     * @returns {boolean} 含まれれば true
     */
    function hasGarbledRun(textRecord, garbledFonts) {
        for (var i = 0; i < textRecord.runs.length; i++) {
            if (garbledFonts[textRecord.runs[i].font.name]) return true;
        }
        return false;
    }

    /**
     * 断片を、同じベースラインごとの行にまとめ、行の中を左から並べる
     * @param {Array} fragments - 断片
     * @returns {Array} 行の一覧（断片の配列の配列）
     */
    function groupFragmentsByBaseline(fragments) {
        var keys = [];
        for (var i = 0; i < fragments.length; i++) {
            keys.push(sortKeyNumber(fragments[i].baseline) + "\u0001" + sortKeyNumber(fragments[i].x0) + "\u0001" + padNumber(i, 6));
        }
        keys.sort();
        var rows = [];
        var currentRow = null;
        for (var k = 0; k < keys.length; k++) {
            var fragment = fragments[Number(keys[k].split("\u0001")[2])];
            var tolerance = fragment.size * 0.3;
            if (currentRow && Math.abs(fragment.baseline - currentRow.baseline) <= tolerance) {
                currentRow.fragments.push(fragment);
            } else {
                currentRow = { baseline: fragment.baseline, fragments: [fragment] };
                rows.push(currentRow);
            }
        }
        for (var r = 0; r < rows.length; r++) rows[r].fragments = sortFragmentsByX(rows[r].fragments);
        return rows;
    }

    /**
     * 断片を左端の順に並べる
     * @param {Array} fragments - 断片
     * @returns {Array} 並べた断片
     */
    function sortFragmentsByX(fragments) {
        var keys = [];
        for (var i = 0; i < fragments.length; i++) keys.push(sortKeyNumber(fragments[i].x0) + "\u0001" + padNumber(i, 6));
        keys.sort();
        var sorted = [];
        for (var k = 0; k < keys.length; k++) sorted.push(fragments[Number(keys[k].split("\u0001")[1])]);
        return sorted;
    }

    /**
     * 数値を、引数なしの sort() で並べられる文字列にする（負の値にも対応）
     * @param {number} value - 数値
     * @returns {string} 並べ替えのキー
     */
    function sortKeyNumber(value) {
        return padNumber(Math.round((value + 100000) * 1000), 12);
    }

    /**
     * 文字化けしたテキストを、macOS の PDFKit で同じ位置から読み直して置き換える
     * @param {Array} garbledFragments - 化けている断片
     * @param {Array} allFragments - すべての断片（読み取る範囲を隣に広げすぎないため）
     * @param {Object} target - 対象
     * @param {Object} extraction - Illustrator の結果
     * @param {Object} options - オプション
     * @param {Object} report - 結果
     * @returns {void}
     */
    function rereadGarbledText(garbledFragments, allFragments, target, extraction, options, report) {
        var chains = buildRereadChains(garbledFragments, allFragments, options);
        var rects = [];
        for (var i = 0; i < chains.length; i++) rects.push(chains[i].rect);

        var rereadResult = runPdfKitReader(target, report, "reread", { rects: rects, chars: false });
        if (!rereadResult || !rereadResult.ok || rereadResult.rotation) {
            report.counts.rereadFailed += garbledFragments.length;
            return;
        }
        for (var c = 0; c < chains.length; c++) {
            var row = rereadResult.rows[c];
            if (row && applyRereadRow(chains[c].fragments, row)) report.counts.reread += chains[c].fragments.length;
            else report.counts.rereadFailed += chains[c].fragments.length;
        }
    }

    /**
     * PDFKit の読み取り（JXA）を osascript で動かし、結果を返す
     * @param {Object} target - 対象
     * @param {Object} report - 結果（作業フォルダーの場所）
     * @param {string} jobName - ファイル名の頭（"reread" など）
     * @param {Object} jobFields - 読み取りの指示 { rects, chars }
     * @returns {Object|null} 結果 { ok, crop, rotation, rows, chars }。動かせなければ null
     */
    function runPdfKitReader(target, report, jobName, jobFields) {
        var runFolder = new Folder(report.imageFolder);
        var scriptFile = new File(runFolder.fsName + "/" + jobName + "-text.js");
        var jobFile = new File(runFolder.fsName + "/" + jobName + "-job.json");
        var outputFile = new File(runFolder.fsName + "/" + jobName + "-result.json");
        writeTextFile(scriptFile, PDFKIT_READER_SOURCE.join("\n"));
        writeTextFile(jobFile, serializeToSource({ pdf: target.file.fsName, page: target.pageNumber, rects: jobFields.rects, chars: jobFields.chars, out: outputFile.fsName }));
        var shellCommand = "/usr/bin/osascript -l JavaScript " + quoteForShell(scriptFile.fsName) + " " + quoteForShell(jobFile.fsName);
        try {
            app.doScript("do shell script \"" + escapeForAppleScript(shellCommand) + "\"", ScriptLanguage.APPLESCRIPT_LANGUAGE);
        } catch (shellError) {
            return null;
        }
        var outputText = outputFile.exists ? readTextFile(outputFile) : "";
        return outputText ? eval("(" + outputText + ")") : null;
    }

    /**
     * 化けている断片を、同じ行で続いているものごとにまとめ、PDFKit で読む範囲（ページの座標、y は下向き）を決める
     * @param {Array} garbledFragments - 化けている断片
     * @param {Array} allFragments - すべての断片
     * @param {Object} options - オプション
     * @returns {Array} { fragments, rect: [左, 上, 右, 下] }
     */
    function buildRereadChains(garbledFragments, allFragments, options) {
        for (var g = 0; g < garbledFragments.length; g++) garbledFragments[g].isGarbled = true;
        var rows = groupFragmentsByBaseline(allFragments);
        var chains = [];
        for (var r = 0; r < rows.length; r++) {
            var rowFragments = rows[r].fragments;
            var currentChain = null;
            for (var i = 0; i < rowFragments.length; i++) {
                var fragment = rowFragments[i];
                if (!fragment.isGarbled) {
                    currentChain = null;
                    continue;
                }
                var characterCount = countCharacters(joinRunTexts(fragment.record.runs));
                if (currentChain) {
                    var last = currentChain.fragments[currentChain.fragments.length - 1];
                    var estimatedEnd = last.x0 + last.characterCount * last.size;
                    if (fragment.x0 - estimatedEnd > HORIZONTAL_GAP * fragment.size) currentChain = null;
                }
                fragment.characterCount = characterCount;
                if (!currentChain) {
                    currentChain = { fragments: [] };
                    chains.push(currentChain);
                }
                currentChain.fragments.push(fragment);
            }
            /* 範囲の右端は、次の（化けていない・別の）断片の手前まで / The right edge stops before the next fragment outside the chain */
            for (var k = 0; k < rowFragments.length; k++) rowFragments[k].rowIndex = k;
            for (var c = 0; c < chains.length; c++) {
                var chain = chains[c];
                if (chain.rect) continue;
                var first = chain.fragments[0];
                var lastFragment = chain.fragments[chain.fragments.length - 1];
                var nextFragment = rowFragments[lastFragment.rowIndex + 1];
                var maxRight = lastFragment.x0 + lastFragment.characterCount * lastFragment.size * 1.05 + 1;
                if (nextFragment) maxRight = Math.min(maxRight, nextFragment.x0 - 0.5);
                var size = getLargestFragmentSize(chain.fragments);
                var baseline = first.baseline;
                chain.rect = [first.x0 - size * 0.1, baseline - size * 0.6, Math.max(maxRight, lastFragment.x0 + size * 0.2), baseline - size * 0.1];
            }
        }
        return chains;
    }

    /**
     * 断片の中で最も大きい文字サイズ
     * @param {Array} fragments - 断片
     * @returns {number} 文字サイズ
     */
    function getLargestFragmentSize(fragments) {
        var largest = 0;
        for (var i = 0; i < fragments.length; i++) largest = Math.max(largest, fragments[i].size);
        return largest;
    }

    /**
     * PDFKit で読んだ1行を、断片の文字と左端・右端に当てる。文字の数が合わなければ何もしない
     * @param {Array} fragments - 断片（左から）
     * @param {Object} row - PDFKit の読み取り { text, chars: [[文字, x, 幅], …] }
     * @returns {boolean} 置き換えたら true
     */
    function applyRereadRow(fragments, row) {
        var pdfCharacters = [];
        var pdfNonSpace = [];
        for (var i = 0; i < row.chars.length; i++) {
            var entry = row.chars[i];
            if (entry[0] === "\n" || entry[0] === "\r") continue;
            pdfCharacters.push(entry);
            if (!/^\s+$/.test(entry[0])) pdfNonSpace.push(entry);
        }
        var sourceCount = 0;
        var sourceNonSpace = 0;
        for (var f = 0; f < fragments.length; f++) {
            var characters = splitCharacters(joinRunTexts(fragments[f].record.runs));
            sourceCount += characters.length;
            for (var c = 0; c < characters.length; c++) {
                if (!/^\s+$/.test(characters[c])) sourceNonSpace++;
            }
        }
        var useAll = pdfCharacters.length === sourceCount;
        if (!useAll && pdfNonSpace.length !== sourceNonSpace) return false;
        var replacements = useAll ? pdfCharacters : pdfNonSpace;
        var replacementIndex = 0;
        for (var k = 0; k < fragments.length; k++) {
            var fragment = fragments[k];
            var firstEntry = null;
            var lastEntry = null;
            var runs = fragment.record.runs;
            for (var r = 0; r < runs.length; r++) {
                var runCharacters = splitCharacters(runs[r].text);
                for (var n = 0; n < runCharacters.length; n++) {
                    if (!useAll && /^\s+$/.test(runCharacters[n])) continue;
                    var replacement = replacements[replacementIndex++];
                    runCharacters[n] = replacement[0];
                    if (!firstEntry) firstEntry = replacement;
                    lastEntry = replacement;
                }
                runs[r].text = runCharacters.join("");
            }
            if (firstEntry) {
                fragment.x0 = firstEntry[1];
                fragment.x1 = lastEntry[1] + lastEntry[2];
                fragment.isReread = true;
            }
        }
        return true;
    }

    /**
     * 文字列を1文字ずつに分ける（サロゲートペアは1文字）
     * @param {string} text - 文字列
     * @returns {Array} 文字の配列
     */
    function splitCharacters(text) {
        var characters = [];
        for (var i = 0; i < text.length; i++) {
            var code = text.charCodeAt(i);
            if (code >= 0xD800 && code <= 0xDBFF && i + 1 < text.length) {
                characters.push(text.substring(i, i + 2));
                i++;
            } else {
                characters.push(text.charAt(i));
            }
        }
        return characters;
    }

    /**
     * 文字数を数える（サロゲートペアは1文字。InDesign の characters と同じ数え方）
     * @param {string} text - 文字列
     * @returns {number} 文字数
     */
    function countCharacters(text) {
        return splitCharacters(text).length;
    }

    /**
     * シェルの引数として単一引用符で囲む
     * @param {string} text - 文字列
     * @returns {string} 囲んだ文字列
     */
    function quoteForShell(text) {
        return "'" + text.replace(/'/g, "'\\''") + "'";
    }

    /**
     * AppleScript の文字列リテラルの中に入れられるようにする
     * @param {string} text - 文字列
     * @returns {string} エスケープした文字列
     */
    function escapeForAppleScript(text) {
        return text.replace(/\\/g, "\\\\").replace(/"/g, "\\\"");
    }

    /* PDFKit で読み直す JXA（osascript -l JavaScript）。引数は読み取りの指示の JSON ファイル
       JXA run by osascript -l JavaScript; the argument is a JSON file with the job */
    var PDFKIT_READER_SOURCE = [
        "ObjC.import('Foundation');",
        "ObjC.import('Quartz');",
        "function readText(path) { return $.NSString.stringWithContentsOfFileEncodingError(path, $.NSUTF8StringEncoding, null).js; }",
        "function writeText(path, text) { $(text).writeToFileAtomicallyEncodingError(path, true, $.NSUTF8StringEncoding, null); }",
        "function run(argv) {",
        "  var job = JSON.parse(readText(argv[0]));",
        "  var out = { ok: false, crop: null, rotation: 0, rows: [] };",
        "  var doc = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(job.pdf));",
        "  if (!doc || doc.isNil() || doc.isLocked) { writeText(job.out, JSON.stringify(out)); return 'locked'; }",
        "  var page = doc.pageAtIndex(job.page - 1);",
        "  var crop = page.boundsForBox($.kPDFDisplayBoxCropBox);",
        "  var cropX = crop.origin.x, cropY = crop.origin.y, cropHeight = crop.size.height;",
        "  out.crop = [cropX, cropY, crop.size.width, cropHeight];",
        "  out.rotation = Number(page.rotation) % 360;",
        "  for (var i = 0; i < job.rects.length; i++) {",
        "    var r = job.rects[i];",
        "    var rect = $.NSMakeRect(cropX + r[0], cropY + cropHeight - r[3], r[2] - r[0], r[3] - r[1]);",
        "    var selection = page.selectionForRect(rect);",
        "    var row = { text: '', chars: [] };",
        "    if (selection && !selection.isNil()) {",
        "      row.text = selection.string.js || '';",
        "      var rangeCount = Number(selection.numberOfTextRangesOnPage(page));",
        "      for (var k = 0; k < rangeCount; k++) {",
        "        var range = selection.rangeAtIndexOnPage(k, page);",
        "        var start = Number(range.location), length = Number(range.length);",
        "        for (var c = start; c < start + length; c++) {",
        "          var one = page.selectionForRange($.NSMakeRange(c, 1));",
        "          if (!one || one.isNil()) continue;",
        "          var text = one.string.js;",
        "          if (!text) continue;",
        "          var bounds = one.boundsForPage(page);",
        "          var x = Number(bounds.origin.x), width = Number(bounds.size.width);",
        "          if (!isFinite(x)) continue;",
        "          var previous = row.chars[row.chars.length - 1];",
        "          if (previous && previous[0] === text && Math.abs(previous[1] - (x - cropX)) < 0.01) continue;",
        "          row.chars.push([text, x - cropX, width]);",
        "        }",
        "      }",
        "    }",
        "    out.rows.push(row);",
        "  }",
        "  if (job.chars) {",
        "    out.chars = [];",
        "    var count = Number(page.numberOfCharacters);",
        "    for (var n = 0; n < count; n++) {",
        "      var single = page.selectionForRange($.NSMakeRange(n, 1));",
        "      if (!single || single.isNil()) continue;",
        "      var letter = single.string.js;",
        "      if (!letter) continue;",
        "      var box = single.boundsForPage(page);",
        "      var left = Number(box.origin.x), bottom = Number(box.origin.y), boxWidth = Number(box.size.width), boxHeight = Number(box.size.height);",
        "      if (!isFinite(left) || !isFinite(bottom)) continue;",
        "      var last = out.chars[out.chars.length - 1];",
        "      if (last && last[1] === letter && Math.abs(last[2] - (left - cropX)) < 0.01) continue;",
        "      out.chars.push([n, letter, left - cropX, cropY + cropHeight - bottom - boxHeight, boxWidth, boxHeight]);",
        "    }",
        "  }",
        "  out.ok = true;",
        "  writeText(job.out, JSON.stringify(out));",
        "  return 'ok';",
        "}"
    ];

    /**
     * Illustrator がアウトラインにした文字（ToUnicode のない欧文フォントの数字など）を、PDFKit の文字に戻す。
     * 次のすべてに当てはまるパスだけを文字の形とみなす（アイコン・罫線・図形を消さないため）
     * - クリッピングパスではなく、塗りが単色（グラデーション・パターンではない）で、線がない
     * - パスの範囲が、PDFKit の1文字、または続いた数文字の範囲（文字の高さの 15% のゆとり）に収まる
     * - パスが重なる PDFKit の文字のどれにも、Illustrator のテキストがない（文字の中心が、どのテキストの範囲にも入らない）
     * - 同じ行に Illustrator のテキストがあり、パスがそのベースラインの近くに収まる（フォント・サイズ・ベースラインはそのテキストに合わせる）
     * 文字の形と同じ範囲で、線だけのパス（太字に見せるための重ね描き）も消す
     * @param {Array} tasks - テキスト以外の作業（消すパスに印をつける）
     * @param {Array} textRecords - テキストの記録
     * @param {Object} target - 対象
     * @param {Object} report - 結果
     * @returns {Array} 戻した文字のテキストの記録
     */
    function restoreOutlinedGlyphs(tasks, textRecords, target, report) {
        var candidates = [];
        for (var i = 0; i < tasks.length; i++) {
            var task = tasks[i];
            if (task.type !== "path" || task.clip || !task.paint || task.paint.stroke || !isPlainColor(task.paint.fill)) continue;
            task.glyphBounds = getAnchorBounds(task.subpaths);
            if (task.glyphBounds[2] - task.glyphBounds[0] <= GLYPH_MAX_SIZE && task.glyphBounds[3] - task.glyphBounds[1] <= GLYPH_MAX_SIZE) candidates.push(task);
        }
        if (candidates.length === 0) return [];
        var readResult = runPdfKitReader(target, report, "glyphs", { rects: [], chars: true });
        if (!readResult || !readResult.ok || readResult.rotation || !readResult.chars) return [];

        var allCharacters = [];
        for (var c = 0; c < readResult.chars.length; c++) {
            var entry = readResult.chars[c];
            var character = { index: entry[0], text: entry[1], x0: entry[2], y0: entry[3], x1: entry[2] + entry[4], y1: entry[3] + entry[5], paths: [] };
            if (isBlankText(character.text)) continue;
            character.isText = isInsideTextRecord(character, textRecords);
            allCharacters.push(character);
        }
        for (var k = 0; k < candidates.length; k++) {
            var matchedCharacters = findGlyphCharacters(candidates[k].glyphBounds, allCharacters);
            for (var h = 0; h < matchedCharacters.length; h++) matchedCharacters[h].paths.push(candidates[k]);
        }
        var pdfCharacters = [];
        for (var u = 0; u < allCharacters.length; u++) {
            if (!allCharacters[u].isText) pdfCharacters.push(allCharacters[u]);
        }

        /* 書式を借りるテキストがない文字は戻さない。その文字のパスがほかの文字にもかかるときは、その文字も戻さない
           Characters without text on the same line stay outlined, and so do characters sharing a path with them */
        for (var e = 0; e < pdfCharacters.length; e++) {
            if (pdfCharacters[e].paths.length > 0) pdfCharacters[e].neighbor = findLineNeighbor(pdfCharacters[e], textRecords);
        }
        var isChanged = true;
        while (isChanged) {
            isChanged = false;
            for (var b = 0; b < pdfCharacters.length; b++) {
                var blockedCharacter = pdfCharacters[b];
                if (blockedCharacter.paths.length === 0 || blockedCharacter.neighbor) continue;
                for (var bp = 0; bp < blockedCharacter.paths.length; bp++) blockedCharacter.paths[bp].isBlocked = true;
            }
            for (var w = 0; w < pdfCharacters.length; w++) {
                var checkedCharacter = pdfCharacters[w];
                if (!checkedCharacter.neighbor) continue;
                for (var wp = 0; wp < checkedCharacter.paths.length; wp++) {
                    if (!checkedCharacter.paths[wp].isBlocked) continue;
                    checkedCharacter.neighbor = null;
                    isChanged = true;
                    break;
                }
            }
        }

        var groups = [];
        var currentGroup = null;
        for (var g = 0; g < pdfCharacters.length; g++) {
            var pdfCharacter = pdfCharacters[g];
            if (pdfCharacter.paths.length === 0) continue;
            var neighbor = pdfCharacter.neighbor;
            if (!neighbor) continue;
            var isContinued = currentGroup && currentGroup.neighbor === neighbor.record && pdfCharacter.index === currentGroup.lastIndex + 1;
            if (!isContinued) {
                currentGroup = { neighbor: neighbor.record, run: neighbor.run, characters: [], lastIndex: -1 };
                groups.push(currentGroup);
            }
            currentGroup.characters.push(pdfCharacter);
            currentGroup.lastIndex = pdfCharacter.index;
        }

        var restoredRecords = [];
        var removedBounds = [];
        for (var r = 0; r < groups.length; r++) {
            restoredRecords.push(createRestoredRecord(groups[r]));
            for (var m = 0; m < groups[r].characters.length; m++) {
                var paths = groups[r].characters[m].paths;
                for (var q = 0; q < paths.length; q++) {
                    if (paths[q].isGlyph) continue;
                    paths[q].isGlyph = true;
                    removedBounds.push({ bounds: paths[q].glyphBounds, fill: paths[q].paint.fill, size: groups[r].run.size });
                    report.counts.glyphPaths++;
                }
                report.counts.restoredGlyphs++;
            }
        }
        report.counts.glyphPaths += markGlyphOutlineCopies(tasks, removedBounds);
        return restoredRecords;
    }

    /**
     * 単色の塗り・線か（グラデーション・パターン・なしは false）
     * @param {Object|null} colorDescription - 色の記述
     * @returns {boolean} 単色なら true
     */
    function isPlainColor(colorDescription) {
        return !!colorDescription && /^(GRAY|RGB|CMYK|SPOT|LAB)$/.test(colorDescription.space);
    }

    /**
     * パスのアンカーポイントの範囲
     * @param {Array} subpaths - サブパス
     * @returns {Array} [左, 上, 右, 下]
     */
    function getAnchorBounds(subpaths) {
        var bounds = [Infinity, Infinity, -Infinity, -Infinity];
        for (var i = 0; i < subpaths.length; i++) {
            var points = subpaths[i].points;
            for (var k = 0; k < points.length; k++) {
                var anchor = points[k][0];
                bounds = [Math.min(bounds[0], anchor[0]), Math.min(bounds[1], anchor[1]), Math.max(bounds[2], anchor[0]), Math.max(bounds[3], anchor[1])];
            }
        }
        return bounds;
    }

    /**
     * PDFKit の文字の位置に、Illustrator のテキストがあるか（文字の中心がテキストの範囲に入るか）
     * @param {Object} character - PDFKit の文字
     * @param {Array} textRecords - テキストの記録
     * @returns {boolean} あれば true
     */
    function isInsideTextRecord(character, textRecords) {
        var centerX = (character.x0 + character.x1) / 2;
        var centerY = (character.y0 + character.y1) / 2;
        for (var i = 0; i < textRecords.length; i++) {
            var bounds = textRecords[i].bounds;
            if (centerX >= bounds[0] - 0.5 && centerX <= bounds[2] + 0.5 && centerY >= bounds[1] && centerY <= bounds[3]) return true;
        }
        return false;
    }

    /**
     * パスが表す PDFKit の文字を探す。パスと同じ行（文字の範囲の上下にパスが収まる）で、中心がパスの左右の範囲に入る文字を集め、
     * パスがそれらの範囲に収まれば、その文字（1文字または続いた数文字）を返す。中心が入る文字がなければ、パスの中心を含む1文字を使う。
     * 集めた文字に Illustrator のテキストがあるものが混じるとき、文字の番号が続いていないときは使わない
     * @param {Array} pathBounds - パスの範囲
     * @param {Array} allCharacters - PDFKit の文字（空白を除く。isText つき）
     * @returns {Array} 文字（見つからなければ空）
     */
    function findGlyphCharacters(pathBounds, allCharacters) {
        var pathCenter = (pathBounds[0] + pathBounds[2]) / 2;
        var covered = [];
        var containing = null;
        for (var i = 0; i < allCharacters.length; i++) {
            var character = allCharacters[i];
            var tolerance = (character.y1 - character.y0) * GLYPH_BOX_TOLERANCE;
            if (pathBounds[1] < character.y0 - tolerance || pathBounds[3] > character.y1 + tolerance) continue;
            var center = (character.x0 + character.x1) / 2;
            if (center >= pathBounds[0] - tolerance && center <= pathBounds[2] + tolerance) covered.push(character);
            else if (pathCenter >= character.x0 && pathCenter <= character.x1) containing = character;
        }
        if (covered.length === 0 && containing) covered.push(containing);
        if (covered.length === 0) return [];
        var left = Infinity;
        var right = -Infinity;
        for (var k = 0; k < covered.length; k++) {
            if (covered[k].isText) return [];
            if (k > 0 && covered[k].index !== covered[k - 1].index + 1 && !isBlankRange(allCharacters, covered[k - 1], covered[k])) return [];
            left = Math.min(left, covered[k].x0);
            right = Math.max(right, covered[k].x1);
        }
        var slack = (covered[0].y1 - covered[0].y0) * GLYPH_BOX_TOLERANCE;
        if (pathBounds[0] < left - slack || pathBounds[2] > right + slack) return [];
        return covered;
    }

    /**
     * 2つの PDFKit の文字の間に、空白でない文字がないか（番号が飛んでいても、間が空白だけなら続いているとみなす）
     * @param {Array} allCharacters - PDFKit の文字（空白を除く）
     * @param {Object} first - 前の文字
     * @param {Object} second - 後ろの文字
     * @returns {boolean} 間が空白だけなら true
     */
    function isBlankRange(allCharacters, first, second) {
        for (var i = 0; i < allCharacters.length; i++) {
            if (allCharacters[i].index > first.index && allCharacters[i].index < second.index) return false;
        }
        return true;
    }

    /**
     * 戻す文字と同じ行の、いちばん近い Illustrator のテキスト（横組みのポイント文字）を探す。
     * 文字の形がそのテキストのベースラインの近く（上は文字サイズ、下は文字サイズの 35% まで）に収まるものだけ
     * @param {Object} character - PDFKit の文字（paths つき）
     * @param {Array} textRecords - テキストの記録
     * @returns {Object|null} { record, run }
     */
    function findLineNeighbor(character, textRecords) {
        var glyphTop = Infinity;
        var glyphBottom = -Infinity;
        for (var i = 0; i < character.paths.length; i++) {
            glyphTop = Math.min(glyphTop, character.paths[i].glyphBounds[1]);
            glyphBottom = Math.max(glyphBottom, character.paths[i].glyphBounds[3]);
        }
        var best = null;
        var bestDistance = Infinity;
        for (var k = 0; k < textRecords.length; k++) {
            var fragment = textRecords[k].fragment;
            if (!fragment || textRecords[k].isRestored) continue;
            if (glyphTop < fragment.baseline - fragment.size * 1.05 || glyphBottom > fragment.baseline + fragment.size * 0.35) continue;
            var distance = character.x0 >= fragment.x1 ? character.x0 - fragment.x1 : (character.x1 <= fragment.x0 ? fragment.x0 - character.x1 : 0);
            if (distance > fragment.size * GLYPH_NEIGHBOR_DISTANCE || distance >= bestDistance) continue;
            bestDistance = distance;
            var runs = textRecords[k].runs;
            best = { record: textRecords[k], run: character.x0 >= fragment.x1 ? runs[runs.length - 1] : runs[0] };
        }
        return best;
    }

    /**
     * 戻した文字のまとまりから、テキストの記録を作る。書式は同じ行のテキスト、色は文字の形の塗り
     * @param {Object} group - { neighbor, run, characters }
     * @returns {Object} テキストの記録
     */
    function createRestoredRecord(group) {
        var neighbor = group.neighbor;
        var characters = group.characters;
        var texts = [];
        var order = Infinity;
        for (var i = 0; i < characters.length; i++) {
            texts.push(characters[i].text);
            for (var k = 0; k < characters[i].paths.length; k++) order = Math.min(order, characters[i].paths[k].order);
        }
        var run = copyRunWithText(group.run, texts.join(""));
        run.fill = characters[0].paths[0].paint.fill;
        run.stroke = null;
        run.tracking = 0;
        run.baselineShift = 0;
        var baseline = neighbor.fragment.baseline;
        var x0 = characters[0].x0;
        var x1 = characters[characters.length - 1].x1;
        return {
            type: "text",
            order: order,
            kind: "POINTTEXT",
            vertical: false,
            angle: 0,
            scale: neighbor.scale,
            anchor: [x0, baseline],
            bounds: [x0, neighbor.bounds[1], x1, neighbor.bounds[3]],
            areaBounds: null,
            runs: [run],
            paragraphs: neighbor.paragraphs,
            blend: "NORMAL",
            isRestored: true
        };
    }

    /**
     * 文字の形と同じ範囲・同じ色の、線だけのパス（太字に見せるための重ね描き）に印をつける
     * @param {Array} tasks - テキスト以外の作業
     * @param {Array} removedBounds - 消す文字の形 { bounds, fill, size }
     * @returns {number} 印をつけた数
     */
    function markGlyphOutlineCopies(tasks, removedBounds) {
        var markedCount = 0;
        for (var i = 0; i < tasks.length; i++) {
            var task = tasks[i];
            if (task.type !== "path" || task.isGlyph || task.clip || !task.paint || task.paint.fill || !isPlainColor(task.paint.stroke)) continue;
            var bounds = getAnchorBounds(task.subpaths);
            for (var k = 0; k < removedBounds.length; k++) {
                var glyph = removedBounds[k];
                if (task.paint.strokeWidth > glyph.size * 0.1 || serializeToSource(task.paint.stroke) !== serializeToSource(glyph.fill)) continue;
                if (Math.abs(bounds[0] - glyph.bounds[0]) < 0.05 && Math.abs(bounds[1] - glyph.bounds[1]) < 0.05 && Math.abs(bounds[2] - glyph.bounds[2]) < 0.05 && Math.abs(bounds[3] - glyph.bounds[3]) < 0.05) {
                    task.isGlyph = true;
                    markedCount++;
                    break;
                }
            }
        }
        return markedCount;
    }

    /**
     * 文字に戻したパスを作業から除く
     * @param {Array} tasks - 作業
     * @returns {Array} 残す作業
     */
    function removeGlyphPaths(tasks) {
        var keptTasks = [];
        for (var i = 0; i < tasks.length; i++) {
            if (!tasks[i].isGlyph) keptTasks.push(tasks[i]);
        }
        return keptTasks;
    }

    /**
     * 康煕部首（⼿・⽤ など）を通常の漢字に置き換える
     * @param {Array} runs - 文字の並び
     * @returns {number} 置き換えた文字数
     */
    function replaceKangxiRadicals(runs) {
        var replacedCount = 0;
        for (var i = 0; i < runs.length; i++) {
            var text = runs[i].text;
            var parts = [];
            for (var c = 0; c < text.length; c++) {
                var code = text.charCodeAt(c);
                if (code >= KANGXI_RADICAL_FIRST && code <= KANGXI_RADICAL_LAST) {
                    parts.push(KANGXI_UNIFIED_IDEOGRAPHS.charAt(code - KANGXI_RADICAL_FIRST));
                    replacedCount++;
                } else {
                    parts.push(text.charAt(c));
                }
            }
            runs[i].text = parts.join("");
        }
        return replacedCount;
    }

    // =========================================
    // テキストの結合 / Merging text
    // =========================================

    /**
     * テキストの記録から、InDesign で作るテキストの一覧を作る。オプションがオンなら、分かれたテキストを行・段落に結合する
     * @param {Array} textRecords - テキストの記録
     * @param {Array} fragments - 結合できる断片
     * @param {Object} options - オプション
     * @param {Object} report - 結果
     * @returns {Array} テキストの作業 { type: "text", order, paragraphs, geometry }
     */
    function buildTextTasks(textRecords, fragments, options, report) {
        var tasks = [];
        var blankCounter = { count: 0 };
        var restoredCount = 0;
        for (var i = 0; i < textRecords.length; i++) {
            if (textRecords[i].isRestored) restoredCount++;
            if (textRecords[i].fragment) continue;
            if (isBlankText(joinRunTexts(textRecords[i].runs))) blankCounter.count++;
            else tasks.push(createStandaloneTextTask(textRecords[i]));
        }
        var lines = buildLines(fragments, options, blankCounter);
        var paragraphs = options.textMerge === "paragraphs" ? buildParagraphs(lines, options) : wrapLinesAsParagraphs(lines);
        for (var p = 0; p < paragraphs.length; p++) tasks.push(createMergedTextTask(paragraphs[p]));
        report.counts.blankTexts += blankCounter.count;
        if (options.textMerge !== "none") {
            report.counts.textSources = textRecords.length - blankCounter.count - restoredCount;
            report.counts.textResults = tasks.length;
        }
        return tasks;
    }

    /**
     * 結合しないテキスト（縦組み・回転・エリア内文字・複数行）の作業を作る
     * @param {Object} record - テキストの記録
     * @returns {Object} テキストの作業
     */
    function createStandaloneTextTask(record) {
        var paragraphs = [];
        var currentRuns = [];
        var paragraphIndex = 0;
        for (var i = 0; i < record.runs.length; i++) {
            var run = record.runs[i];
            var pieces = run.text.replace(/\u0003/g, "\n").split("\r");
            var pieceStart = 0;
            for (var k = 0; k < pieces.length; k++) {
                if (k > 0) {
                    paragraphs.push(createParagraphSpec(currentRuns, record.paragraphs[paragraphIndex] || record.paragraphs[0], null, [], record.scale));
                    currentRuns = [];
                    paragraphIndex++;
                }
                var pieceLength = countCharacters(pieces[k]);
                if (pieceLength > 0) {
                    var pieceRun = copyRunWithText(run, pieces[k]);
                    pieceRun.kerns = sliceKerns(run.kerns, pieceStart, pieceLength);
                    currentRuns.push(pieceRun);
                }
                /* 段落の区切り（\r）の1文字を足す / plus one for the paragraph break */
                pieceStart += pieceLength + 1;
            }
        }
        if (currentRuns.length > 0 || paragraphs.length === 0) {
            paragraphs.push(createParagraphSpec(currentRuns, record.paragraphs[paragraphIndex] || record.paragraphs[0], null, [], record.scale));
        }
        return {
            type: "text",
            order: record.order,
            paragraphs: paragraphs,
            vertical: record.vertical,
            angle: record.angle,
            kind: record.kind,
            anchor: record.anchor,
            bounds: record.bounds,
            areaBounds: record.areaBounds,
            chainBounds: record.chainBounds || null,
            shadow: record.shadow || null,
            effectGroups: record.effectGroups || null,
            blend: record.blend,
            align: null,
            lineBaselines: null
        };
    }

    /**
     * 段落の指定を作る
     * @param {Array} runs - 文字の並び
     * @param {Object} paragraphAttributes - Illustrator の段落の属性
     * @param {string|null} detectedAlign - 結合で決めた揃え（"left" など）。null なら Illustrator の値
     * @param {Array} lineLeadings - 行ごとの行送り（pt、元の単位）。空なら文字の行送り
     * @param {Array} scale - テキストの変形の倍率 [横, 縦]
     * @returns {Object} 段落の指定
     */
    function createParagraphSpec(runs, paragraphAttributes, detectedAlign, lineLeadings, scale) {
        var attributes = paragraphAttributes || { justification: "LEFT", leftIndent: 0, rightIndent: 0, firstLineIndent: 0, spaceBefore: 0, spaceAfter: 0 };
        var justification = JUSTIFICATION_NAMES[attributes.justification] || "LEFT_ALIGN";
        if (detectedAlign === "center") justification = "CENTER_ALIGN";
        else if (detectedAlign === "right") justification = "RIGHT_ALIGN";
        else if (detectedAlign === "justify") justification = "LEFT_JUSTIFIED";
        else if (detectedAlign === "left") justification = "LEFT_ALIGN";
        return {
            runs: runs,
            justification: justification,
            leftIndent: attributes.leftIndent,
            rightIndent: attributes.rightIndent,
            firstLineIndent: attributes.firstLineIndent,
            spaceBefore: attributes.spaceBefore,
            spaceAfter: attributes.spaceAfter,
            mojikumi: typeof attributes.mojikumi === "string" ? attributes.mojikumi : null,
            lineLeadings: lineLeadings,
            scale: scale || [1, 1]
        };
    }

    /**
     * 文字の並びを、文字列だけ変えて複製する。手動カーニングは文字の位置に結びつくので引き継がない
     * @param {Object} run - 文字の並び
     * @param {string} text - 新しい文字列
     * @returns {Object} 複製
     */
    function copyRunWithText(run, text) {
        var copiedRun = {};
        for (var key in run) {
            if (run.hasOwnProperty(key)) copiedRun[key] = run[key];
        }
        copiedRun.text = text;
        copiedRun.kerns = null;
        return copiedRun;
    }

    /**
     * 手動カーニングのうち、範囲の中のものを、範囲の先頭からの位置にして返す
     * @param {Array|null} kerns - 手動カーニング [文字の位置, 値（1/1000 em）] の一覧。位置はその文字の前
     * @param {number} start - 範囲の先頭の文字の位置
     * @param {number} length - 範囲の文字数
     * @returns {Array|null} 範囲の中の手動カーニング。なければ null
     */
    function sliceKerns(kerns, start, length) {
        if (!kerns) return null;
        var sliced = [];
        for (var i = 0; i < kerns.length; i++) {
            var offset = kerns[i][0];
            if (offset >= start && offset < start + length) sliced.push([offset - start, kerns[i][1]]);
        }
        return sliced.length > 0 ? sliced : null;
    }

    /**
     * 断片を行にする。同じベースラインで、横の間隔が設定以下のものをつなぐ（結合しないときは断片ごとに1行）。
     * つなぐかどうかは空白だけの断片も含めた位置で決め、そのあとで行頭・行末の空白だけの断片を外す
     * @param {Array} fragments - 断片
     * @param {Object} options - オプション
     * @param {Object} blankCounter - 外した空白だけの断片の数 { count }
     * @returns {Array} 行 { fragments, runs, x0, x1, baseline, size, leading, order, scale }
     */
    function buildLines(fragments, options, blankCounter) {
        var lines = [];
        var rows = groupFragmentsByBaseline(fragments);
        for (var r = 0; r < rows.length; r++) {
            var rowLines = [];
            var currentLine = null;
            var rowFragments = rows[r].fragments;
            for (var i = 0; i < rowFragments.length; i++) {
                var fragment = rowFragments[i];
                if (currentLine && options.textMerge !== "none" && canJoinOnLine(currentLine, fragment, options)) {
                    appendFragmentToLine(currentLine, fragment, options);
                } else {
                    currentLine = createLine(fragment);
                    rowLines.push(currentLine);
                }
            }
            for (var k = 0; k < rowLines.length; k++) {
                var trimmedLine = trimBlankFragments(rowLines[k], options, blankCounter);
                if (trimmedLine) lines.push(trimmedLine);
            }
        }
        return lines;
    }

    /**
     * 行頭・行末の空白だけの断片（Word の行末のスペースなど）を外した行を返す。行の途中の空白は残す
     * @param {Object} line - 行
     * @param {Object} options - オプション
     * @param {Object} blankCounter - 外した断片の数 { count }
     * @returns {Object|null} 行。空白だけの行なら null
     */
    function trimBlankFragments(line, options, blankCounter) {
        var fragments = line.fragments;
        var first = 0;
        var last = fragments.length - 1;
        while (first <= last && isBlankText(joinRunTexts(fragments[first].record.runs))) first++;
        while (last >= first && isBlankText(joinRunTexts(fragments[last].record.runs))) last--;
        blankCounter.count += fragments.length - (last - first + 1);
        if (first > last) return null;
        if (first === 0 && last === fragments.length - 1) return line;
        var trimmedLine = createLine(fragments[first]);
        for (var i = first + 1; i <= last; i++) appendFragmentToLine(trimmedLine, fragments[i], options);
        return trimmedLine;
    }

    /**
     * 空白・制御文字だけのテキストか
     * @param {string} text - 文字列
     * @returns {boolean} 空白だけなら true
     */
    function isBlankText(text) {
        return BLANK_TEXT_PATTERN.test(text);
    }

    /**
     * 断片1つから行を作る
     * @param {Object} fragment - 断片
     * @returns {Object} 行
     */
    function createLine(fragment) {
        var runs = [];
        for (var i = 0; i < fragment.record.runs.length; i++) runs.push(fragment.record.runs[i]);
        return {
            fragments: [fragment],
            runs: runs,
            x0: fragment.x0,
            x1: fragment.x1,
            baseline: fragment.baseline,
            size: fragment.size,
            leading: getLineLeading(fragment),
            order: fragment.record.order,
            scale: fragment.record.scale,
            paragraphAttributes: fragment.record.paragraphs[0]
        };
    }

    /**
     * 断片の行送り（Illustrator の値。無ければ文字サイズの 1.2 倍）
     * @param {Object} fragment - 断片
     * @returns {number} 行送り
     */
    function getLineLeading(fragment) {
        var runs = fragment.record.runs;
        var leading = 0;
        for (var i = 0; i < runs.length; i++) leading = Math.max(leading, runs[i].leading || 0);
        return leading > 0 ? leading * fragment.record.scale[1] : fragment.size * 1.2;
    }

    /**
     * 断片を行の続きにつなげるか（横の間隔が設定以下で、大きく重なっていない）
     * @param {Object} line - 行
     * @param {Object} fragment - 断片
     * @param {Object} options - オプション
     * @returns {boolean} つなぐなら true
     */
    function canJoinOnLine(line, fragment, options) {
        var size = Math.max(line.size, fragment.size);
        var gap = fragment.x0 - line.x1;
        return gap <= HORIZONTAL_GAP * size && gap >= -0.5 * size;
    }

    /**
     * 断片を行の末尾につなぐ。「アキをスペースで再現」なら間隔に応じたスペースを入れる
     * @param {Object} line - 行
     * @param {Object} fragment - 断片
     * @param {Object} options - オプション
     * @returns {void}
     */
    function appendFragmentToLine(line, fragment, options) {
        var gap = fragment.x0 - line.x1;
        if (options.insertSpaces) {
            var lastRun = line.runs[line.runs.length - 1];
            var spaceText = createGapSpaces(gap, Math.max(line.size, fragment.size), lastRun.text, joinRunTexts(fragment.record.runs));
            if (spaceText) line.runs.push(copyRunWithText(lastRun, spaceText));
        }
        for (var i = 0; i < fragment.record.runs.length; i++) line.runs.push(fragment.record.runs[i]);
        line.fragments.push(fragment);
        line.x1 = Math.max(line.x1, fragment.x1);
        line.size = Math.max(line.size, fragment.size);
        line.leading = Math.max(line.leading, getLineLeading(fragment));
        line.order = Math.max(line.order, fragment.record.order);
    }

    /**
     * 間隔の大きさに応じたスペースを返す。和文どうしは全角スペース、それ以外は半角スペース
     * @param {number} gap - 間隔（pt）
     * @param {number} size - 文字サイズ
     * @param {string} beforeText - 前の文字列
     * @param {string} afterText - 後ろの文字列
     * @returns {string} スペース（入れないときは空文字）
     */
    function createGapSpaces(gap, size, beforeText, afterText) {
        if (/\s$/.test(beforeText) || /^\s/.test(afterText)) return "";
        var beforeCode = beforeText.charCodeAt(beforeText.length - 1);
        var afterCode = afterText.charCodeAt(0);
        var isWideBoth = beforeCode >= 0x3000 && afterCode >= 0x3000;
        var count;
        if (isWideBoth) {
            if (gap < size * 0.5) return "";
            count = Math.max(1, Math.round(gap / size));
            return repeatText("　", count);
        }
        if (gap < size * 0.15) return "";
        count = Math.max(1, Math.round(gap / (size * 0.27)));
        return repeatText(" ", count);
    }

    /**
     * 文字列を繰り返す
     * @param {string} text - 文字列
     * @param {number} count - 回数
     * @returns {string} 繰り返した文字列
     */
    function repeatText(text, count) {
        var parts = [];
        for (var i = 0; i < count; i++) parts.push(text);
        return parts.join("");
    }

    /**
     * 行を縦に見て、揃えがそろい、縦の間隔が設定以下のものを1つの段落にまとめる
     * @param {Array} lines - 行
     * @param {Object} options - オプション
     * @returns {Array} 段落 { lines, align }
     */
    function buildParagraphs(lines, options) {
        var keys = [];
        for (var i = 0; i < lines.length; i++) keys.push(sortKeyNumber(lines[i].baseline) + "\u0001" + sortKeyNumber(lines[i].x0) + "\u0001" + padNumber(i, 6));
        keys.sort();
        var paragraphs = [];
        for (var k = 0; k < keys.length; k++) {
            var line = lines[Number(keys[k].split("\u0001")[2])];
            var bestParagraph = null;
            var bestGap = Infinity;
            var bestAlign = "";
            for (var p = 0; p < paragraphs.length; p++) {
                var paragraph = paragraphs[p];
                var lastLine = paragraph.lines[paragraph.lines.length - 1];
                var gap = line.baseline - lastLine.baseline;
                if (gap <= lastLine.size * 0.5 || gap > VERTICAL_GAP * lastLine.leading) continue;
                if (!isSimilarSize(line.size, lastLine.size)) continue;
                if (paragraph.lines.length >= 2 && Math.abs(gap - paragraph.lineGap) > paragraph.lineGap * 0.2) continue;
                var align = findSharedAlignment(paragraph, line);
                if (!align) continue;
                if (gap < bestGap) {
                    bestGap = gap;
                    bestParagraph = paragraph;
                    bestAlign = align;
                }
            }
            if (bestParagraph) {
                if (bestParagraph.lines.length === 1) bestParagraph.lineGap = bestGap;
                if (bestAlign === "left") bestParagraph.left = matchLeftEdge(bestParagraph, line).left;
                bestParagraph.lines.push(line);
                bestParagraph.align = bestAlign;
            } else {
                paragraphs.push({ lines: [line], align: null, lineGap: 0 });
            }
        }
        for (var q = 0; q < paragraphs.length; q++) {
            if (paragraphs[q].lines.length > 1 && paragraphs[q].align === "left" && isJustifiedParagraph(paragraphs[q])) paragraphs[q].align = "justify";
        }
        return paragraphs;
    }

    /**
     * 結合しないとき、行を1行ずつの段落にする
     * @param {Array} lines - 行
     * @returns {Array} 段落
     */
    function wrapLinesAsParagraphs(lines) {
        var paragraphs = [];
        for (var i = 0; i < lines.length; i++) paragraphs.push({ lines: [lines[i]], align: null, lineGap: 0 });
        return paragraphs;
    }

    /**
     * 文字サイズが近いか（大きいほうが小さいほうの 1.2 倍以内）
     * @param {number} firstSize - 文字サイズ
     * @param {number} secondSize - 文字サイズ
     * @returns {boolean} 近ければ true
     */
    function isSimilarSize(firstSize, secondSize) {
        return Math.max(firstSize, secondSize) <= Math.min(firstSize, secondSize) * 1.2;
    }

    /**
     * 段落の最後の行と新しい行で、揃えがそろっているかを調べる。
     * 左揃えは、段落の1行目の字下げ（0〜3文字）があっても、そろっているとみなす
     * @param {Object} paragraph - 段落
     * @param {Object} line - 新しい行
     * @returns {string} "left" / "center" / "right"。そろわなければ空文字
     */
    function findSharedAlignment(paragraph, line) {
        var lastLine = paragraph.lines[paragraph.lines.length - 1];
        var tolerance = getEdgeTolerance(line, lastLine);
        var isLeft = Math.abs(line.x0 - lastLine.x0) <= tolerance;
        var isIndentedLeft = matchLeftEdge(paragraph, line) !== null;
        var isRight = Math.abs(line.x1 - lastLine.x1) <= tolerance;
        var isCenter = Math.abs((line.x0 + line.x1) / 2 - (lastLine.x0 + lastLine.x1) / 2) <= tolerance;
        if (paragraph.align === "left" || paragraph.align === "justify") return isIndentedLeft ? "left" : "";
        if (paragraph.align === "center") return isCenter ? "center" : "";
        if (paragraph.align === "right") return isRight ? "right" : "";
        if (isLeft) return "left";
        if (isCenter) return "center";
        if (isIndentedLeft) return "left";
        if (isRight) return "right";
        return "";
    }

    /**
     * 揃えの比較で、端がそろっているとみなす差
     * @param {Object} firstLine - 行
     * @param {Object} secondLine - 行
     * @returns {number} 差（pt）
     */
    function getEdgeTolerance(firstLine, secondLine) {
        return Math.max(1, Math.min(firstLine.size, secondLine.size) * 0.3);
    }

    /**
     * 新しい行の左端が、段落の左端（字下げしていない行の左端）にそろうか、字下げした1行目の位置にあるかを調べる。
     * 段落の左端がまだ決まっていない（どの行も同じ左端）ときは、0〜3文字左にずれた行で左端が決まる
     * @param {Object} paragraph - 段落 { lines, left }
     * @param {Object} line - 新しい行
     * @returns {Object|null} { left: 段落の左端（未定なら undefined） }。そろわなければ null
     */
    function matchLeftEdge(paragraph, line) {
        var lastLine = paragraph.lines[paragraph.lines.length - 1];
        var tolerance = getEdgeTolerance(line, lastLine);
        var maxIndent = Math.min(line.size, lastLine.size) * MAX_FIRST_LINE_INDENT + tolerance;
        var left = paragraph.left;
        if (left === undefined) {
            var shift = lastLine.x0 - line.x0;
            if (Math.abs(shift) <= tolerance) return { left: undefined };
            /* 字下げした行は、次の行と同じくらい右まで届く（見出しと本文のような組み合わせを除く）/ an indented first line reaches about as far right as the line after it */
            if (shift > 0 && shift <= maxIndent && lastLine.x1 >= line.x1 - tolerance) return { left: line.x0 };
            if (shift < 0 && -shift <= maxIndent && line.x1 >= lastLine.x1 - tolerance) return { left: lastLine.x0 };
            return null;
        }
        var indent = line.x0 - left;
        if (Math.abs(indent) <= tolerance || (indent > 0 && indent <= maxIndent)) return { left: left };
        return null;
    }

    /**
     * 最後の行を除くすべての行の右端がそろっていれば均等配置とみなす（3行以上）
     * @param {Object} paragraph - 段落
     * @returns {boolean} 均等配置なら true
     */
    function isJustifiedParagraph(paragraph) {
        var lines = paragraph.lines;
        if (lines.length < 3) return false;
        var tolerance = Math.max(1, lines[0].size * 0.3);
        for (var i = 1; i < lines.length - 1; i++) {
            if (Math.abs(lines[i].x1 - lines[0].x1) > tolerance) return false;
        }
        return lines[lines.length - 1].x1 < lines[0].x1 - tolerance;
    }

    /**
     * 結合した行のまとまりから作業を作る。左揃えのまとまりは、字下げした行で段落を分け、
     * 右端まで届いた行は改行せずに次の行へつなぐ（InDesign で折り返す）。それ以外の行は強制改行でつなぐ
     * @param {Object} paragraph - 行のまとまり { lines, align, left }
     * @returns {Object} テキストの作業
     */
    function createMergedTextTask(paragraph) {
        var lines = paragraph.lines;
        var joins = planLineJoins(paragraph);
        var paragraphSpecs = [];
        var runs = [];
        var lineLeadings = [];
        var lineBaselines = [];
        var x0 = Infinity;
        var x1 = -Infinity;
        var order = 0;
        var startIndex = 0;
        var hasSoftJoin = false;
        var isReflowed = false;
        for (var i = 0; i < lines.length; i++) {
            var line = lines[i];
            if (joins[i] === "paragraph") {
                paragraphSpecs.push(createMergedParagraphSpec(paragraph, startIndex, runs, lineLeadings, hasSoftJoin));
                startIndex = i;
                runs = [];
                lineLeadings = [];
                hasSoftJoin = false;
            } else if (joins[i] === "soft") {
                var softSpace = getSoftJoinText(runs[runs.length - 1].text, line.runs[0].text);
                if (softSpace) runs.push(copyRunWithText(runs[runs.length - 1], softSpace));
                hasSoftJoin = true;
                isReflowed = true;
            } else if (joins[i] === "line") {
                runs.push(copyRunWithText(runs[runs.length - 1], "\n"));
            }
            for (var r = 0; r < line.runs.length; r++) runs.push(line.runs[r]);
            if (joins[i] !== "soft") lineLeadings.push(i > 0 ? line.baseline - lines[i - 1].baseline : 0);
            lineBaselines.push(line.baseline);
            x0 = Math.min(x0, line.x0);
            x1 = Math.max(x1, line.x1);
            order = Math.max(order, line.order);
        }
        paragraphSpecs.push(createMergedParagraphSpec(paragraph, startIndex, runs, lineLeadings, hasSoftJoin));
        if (lines.length > 1) paragraphSpecs[0].lineLeadings[0] = lines[1].baseline - lines[0].baseline;
        else paragraphSpecs[0].lineLeadings[0] = lines[0].leading;
        var firstLine = lines[0];
        var left = paragraph.left !== undefined ? paragraph.left : x0;
        if (isReflowed) x1 = findRightEdge(lines);
        return {
            type: "text",
            order: order,
            paragraphs: paragraphSpecs,
            vertical: false,
            angle: 0,
            kind: "POINTTEXT",
            anchor: [x0, firstLine.baseline],
            bounds: [x0, firstLine.baseline - firstLine.size, x1, lines[lines.length - 1].baseline + firstLine.size * 0.3],
            areaBounds: null,
            blend: "NORMAL",
            align: isReflowed ? "justify" : (paragraph.align || "left"),
            lineBaselines: lineBaselines,
            reflow: isReflowed,
            x0: x0,
            x1: x1,
            firstLineX0: isIndentedLine(paragraph, firstLine, left) ? firstLine.x0 : x0
        };
    }

    /**
     * 行のまとまりの中で、各行を前の行にどうつなぐかを決める。
     * "paragraph" = 字下げした行なので段落を分ける、"soft" = 前の行が右端まで届いたので改行しない、"line" = 強制改行
     * @param {Object} paragraph - 行のまとまり
     * @returns {Array} 行ごとのつなぎ方（1行目は ""）
     */
    function planLineJoins(paragraph) {
        var lines = paragraph.lines;
        var joins = [""];
        var isLeftAligned = paragraph.align === "left" || paragraph.align === "justify";
        var left = paragraph.left;
        var rightEdge = isLeftAligned ? findRightEdge(lines) : null;
        if (rightEdge !== null && rightEdge - getLeftEdge(paragraph) < lines[0].size * MIN_REFLOW_WIDTH) rightEdge = null;
        for (var i = 1; i < lines.length; i++) {
            var previousLine = lines[i - 1];
            var isFilled = rightEdge !== null && previousLine.x1 >= rightEdge - previousLine.size * RIGHT_EDGE_TOLERANCE;
            if (isLeftAligned && left !== undefined && isIndentedLine(paragraph, lines[i], left)) joins.push("paragraph");
            else if (isFilled && !LIST_MARK_PATTERN.test(lines[i].runs[0].text)) joins.push("soft");
            else joins.push("line");
        }
        return joins;
    }

    /**
     * 行のまとまりの左端（字下げしていない行の左端）
     * @param {Object} paragraph - 行のまとまり
     * @returns {number} 左端の x
     */
    function getLeftEdge(paragraph) {
        if (paragraph.left !== undefined) return paragraph.left;
        var left = Infinity;
        for (var i = 0; i < paragraph.lines.length; i++) left = Math.min(left, paragraph.lines[i].x0);
        return left;
    }

    /**
     * 行が段落の左端より右から始まっている（字下げしている）か
     * @param {Object} paragraph - 行のまとまり
     * @param {Object} line - 行
     * @param {number} left - 段落の左端
     * @returns {boolean} 字下げしていれば true
     */
    function isIndentedLine(paragraph, line, left) {
        return paragraph.left !== undefined && line.x0 - left > getEdgeTolerance(line, line);
    }

    /**
     * 行のまとまりの右端（2行以上の右端がそろう位置のうち、いちばん右）を返す。
     * 句読点のぶら下がりのように1行だけ飛び出した右端は使わない
     * @param {Array} lines - 行
     * @returns {number|null} 右端の x。そろう行がなければ null
     */
    function findRightEdge(lines) {
        var rightEdge = null;
        for (var i = 0; i < lines.length; i++) {
            var tolerance = lines[i].size * RIGHT_EDGE_TOLERANCE;
            var count = 0;
            for (var k = 0; k < lines.length; k++) {
                if (Math.abs(lines[k].x1 - lines[i].x1) <= tolerance) count++;
            }
            if (count >= 2 && (rightEdge === null || lines[i].x1 > rightEdge)) rightEdge = lines[i].x1;
        }
        return rightEdge;
    }

    /**
     * 改行せずにつなぐ2行の間に入れる文字（欧文どうしなら半角スペース、それ以外は入れない）
     * @param {string} beforeText - 前の行の最後の文字列
     * @param {string} afterText - 次の行の最初の文字列
     * @returns {string} 入れる文字（入れないときは空文字）
     */
    function getSoftJoinText(beforeText, afterText) {
        if (!beforeText || !afterText || /[\s\-]$/.test(beforeText) || /^\s/.test(afterText)) return "";
        var beforeCode = beforeText.charCodeAt(beforeText.length - 1);
        var afterCode = afterText.charCodeAt(0);
        return beforeCode < 0x2E80 && afterCode < 0x2E80 ? " " : "";
    }

    /**
     * 行のまとまりの中の1つの段落の指定を作る（1行目の字下げを段落の1行目インデントにする）
     * @param {Object} paragraph - 行のまとまり
     * @param {number} startIndex - 段落の最初の行の番号
     * @param {Array} runs - 文字の並び
     * @param {Array} lineLeadings - 強制改行で分けた行ごとの行送り
     * @param {boolean} hasSoftJoin - 改行せずにつないだ行があるか
     * @returns {Object} 段落の指定
     */
    function createMergedParagraphSpec(paragraph, startIndex, runs, lineLeadings, hasSoftJoin) {
        var firstLine = paragraph.lines[startIndex];
        var attributes = firstLine.paragraphAttributes;
        if (paragraph.left !== undefined) {
            var sourceAttributes = firstLine.paragraphAttributes || { justification: "LEFT", leftIndent: 0, rightIndent: 0, firstLineIndent: 0, spaceBefore: 0, spaceAfter: 0 };
            attributes = {};
            for (var key in sourceAttributes) {
                if (sourceAttributes.hasOwnProperty(key)) attributes[key] = sourceAttributes[key];
            }
            attributes.firstLineIndent = isIndentedLine(paragraph, firstLine, paragraph.left) ? (firstLine.x0 - paragraph.left) / firstLine.scale[0] : 0;
        }
        var align = hasSoftJoin ? "justify" : paragraph.align;
        var paragraphSpec = createParagraphSpec(runs, attributes, align, lineLeadings, firstLine.scale);
        if (hasSoftJoin) paragraphSpec.reflow = true;
        return paragraphSpec;
    }

    /**
     * 作業を重なり順（背面から）に並べる
     * @param {Array} tasks - 作業
     * @returns {Array} 並べた作業
     */
    function sortByOrder(tasks) {
        var keys = [];
        for (var i = 0; i < tasks.length; i++) keys.push(padNumber(tasks[i].order, 8) + "\u0001" + padNumber(i, 8));
        keys.sort();
        var sorted = [];
        for (var k = 0; k < keys.length; k++) sorted.push(tasks[Number(keys[k].split("\u0001")[1])]);
        return sorted;
    }

    // =========================================
    // 再構築 / Rebuilding
    // =========================================

    /**
     * 作業の一覧から InDesign のオブジェクトを作り、重なり順・グループ・元のフレームを整える
     * @param {Object} buildPlan - prepareBuildPlan() の戻り値
     * @param {Object} target - 対象
     * @param {Object} options - オプション
     * @param {Object} progress - 進捗
     * @param {Object} report - 結果
     * @returns {void}
     */
    function rebuildObjects(buildPlan, target, options, progress, report) {
        var doc = target.doc;
        var savedSettings = saveMeasurementSettings(doc);
        var savedRedraw = app.scriptPreferences.enableRedraw;
        app.scriptPreferences.enableRedraw = false;
        try {
            applyPointSettings(doc);
            var context = createBuildContext(buildPlan, target, options, report);
            report.inkLimit = options.inkLimit;
            report.positionMode = context.mapping.mode;
            report.positionOffset = context.mapping.offsetSize;
            var tasks = buildPlan.tasks;
            for (var i = 0; i < tasks.length; i++) {
                if (i % 5 === 0) progress.update(getLabel("progress.rebuilding", { current: i + 1, total: tasks.length }), i / tasks.length);
                try {
                    var createdItem = buildTask(tasks[i], context);
                    /* スレッドテキストは、つないだフレームの配列が返る / Threaded text returns the array of linked frames */
                    var createdItems = createdItem instanceof Array ? createdItem : (createdItem ? [createdItem] : []);
                    for (var c = 0; c < createdItems.length; c++) {
                        context.created.push(createdItems[c]);
                        context.createdGroups.push(tasks[i].effectGroups || []);
                    }
                } catch (buildError) {
                    report.counts.errors++;
                    if (!report.firstError) report.firstError = String(buildError) + (buildError.line ? " (line " + buildError.line + ")" : "");
                }
            }
            progress.update(getLabel("progress.finishing"), 1);
            applyShadowGroups(buildPlan.extraction.shadowGroups, context);
            context.fontResolver.save();
            finishCreatedItems(context, target, options, report);
        } finally {
            restoreMeasurementSettings(doc, savedSettings);
            app.scriptPreferences.enableRedraw = savedRedraw;
        }
    }

    /**
     * 単位・定規の設定を控える
     * @param {Document} doc - ドキュメント
     * @returns {Object} 控え
     */
    function saveMeasurementSettings(doc) {
        var viewPreferences = doc.viewPreferences;
        return {
            horizontal: viewPreferences.horizontalMeasurementUnits,
            vertical: viewPreferences.verticalMeasurementUnits,
            typographic: viewPreferences.typographicMeasurementUnits,
            textSize: viewPreferences.textSizeMeasurementUnits,
            stroke: viewPreferences.strokeMeasurementUnits,
            rulerOrigin: viewPreferences.rulerOrigin,
            zeroPoint: doc.zeroPoint
        };
    }

    /**
     * 単位を pt、定規の原点をスプレッドの左上にする（geometricBounds と行の位置を同じ座標で扱うため）
     * @param {Document} doc - ドキュメント
     * @returns {void}
     */
    function applyPointSettings(doc) {
        var viewPreferences = doc.viewPreferences;
        viewPreferences.horizontalMeasurementUnits = MeasurementUnits.POINTS;
        viewPreferences.verticalMeasurementUnits = MeasurementUnits.POINTS;
        viewPreferences.typographicMeasurementUnits = MeasurementUnits.POINTS;
        viewPreferences.textSizeMeasurementUnits = MeasurementUnits.POINTS;
        viewPreferences.strokeMeasurementUnits = MeasurementUnits.POINTS;
        viewPreferences.rulerOrigin = RulerOrigin.SPREAD_ORIGIN;
        doc.zeroPoint = [0, 0];
    }

    /**
     * 単位・定規の設定を戻す
     * @param {Document} doc - ドキュメント
     * @param {Object} savedSettings - 控え
     * @returns {void}
     */
    function restoreMeasurementSettings(doc, savedSettings) {
        var viewPreferences = doc.viewPreferences;
        viewPreferences.horizontalMeasurementUnits = savedSettings.horizontal;
        viewPreferences.verticalMeasurementUnits = savedSettings.vertical;
        viewPreferences.typographicMeasurementUnits = savedSettings.typographic;
        viewPreferences.textSizeMeasurementUnits = savedSettings.textSize;
        viewPreferences.strokeMeasurementUnits = savedSettings.stroke;
        viewPreferences.rulerOrigin = savedSettings.rulerOrigin;
        doc.zeroPoint = savedSettings.zeroPoint;
    }

    /**
     * 再構築に使う値をまとめる
     * @param {Object} buildPlan - 作業の一覧
     * @param {Object} target - 対象
     * @param {Object} options - オプション
     * @param {Object} report - 結果
     * @returns {Object} 再構築の文脈
     */
    function createBuildContext(buildPlan, target, options, report) {
        var doc = target.doc;
        return {
            doc: doc,
            spread: target.spread,
            layer: target.layer,
            options: options,
            report: report,
            mapping: computeMapping(target, buildPlan.extraction),
            noneObjectStyle: doc.objectStyles.item("$ID/[None]"),
            noneSwatch: doc.swatches.itemByName("None"),
            noParagraphStyle: doc.paragraphStyles.item("$ID/[No paragraph style]"),
            paragraphStyleGroup: getStyleGroup(doc.paragraphStyleGroups, SCRIPT_NAME),
            characterStyleGroup: getStyleGroup(doc.characterStyleGroups, SCRIPT_NAME),
            styleCache: {},
            swatchCache: {},
            convertedK100Values: null,
            spotToProcess: {},
            fontResolver: createFontResolver(report),
            created: [],
            createdGroups: []
        };
    }

    /**
     * スクリプト名のスタイルグループを返す（なければ作る）
     * @param {Object} groupCollection - paragraphStyleGroups / characterStyleGroups
     * @param {string} groupName - グループ名
     * @returns {Object} スタイルグループ
     */
    function getStyleGroup(groupCollection, groupName) {
        var styleGroup = groupCollection.itemByName(groupName);
        if (styleGroup.isValid) return styleGroup;
        return groupCollection.add({ name: groupName });
    }

    /**
     * Illustrator のページの座標（左上が原点、pt）を、InDesign のスプレッドの座標に換える値を決める。
     * 配置ボックスの大きさがトリミングと異なるときは、中身の範囲か中央に合わせる
     * @param {Object} target - 対象
     * @param {Object} extraction - Illustrator の結果
     * @returns {Object} { left, top, scaleX, scaleY, originX, originY, mode, offsetSize }
     */
    function computeMapping(target, extraction) {
        var graphicBounds = target.graphic.geometricBounds;
        var scaleX = Math.abs(target.graphic.horizontalScale) / 100;
        var scaleY = Math.abs(target.graphic.verticalScale) / 100;
        var placedWidth = (graphicBounds[3] - graphicBounds[1]) / scaleX;
        var placedHeight = (graphicBounds[2] - graphicBounds[0]) / scaleY;
        var artboardWidth = extraction.artboard[0];
        var artboardHeight = extraction.artboard[1];
        var mapping = { left: graphicBounds[1], top: graphicBounds[0], scaleX: scaleX, scaleY: scaleY, originX: 0, originY: 0, mode: "exact", offsetSize: 0 };
        var widthDifference = placedWidth - artboardWidth;
        var heightDifference = placedHeight - artboardHeight;
        mapping.offsetSize = Math.round(Math.max(Math.abs(widthDifference), Math.abs(heightDifference)) * 10) / 10;
        if (Math.abs(widthDifference) <= SAME_SIZE_TOLERANCE && Math.abs(heightDifference) <= SAME_SIZE_TOLERANCE) return mapping;
        var contentBounds = extraction.contentBounds;
        if (contentBounds) {
            var clippedBounds = [Math.max(contentBounds[0], 0), Math.max(contentBounds[1], 0), Math.min(contentBounds[2], artboardWidth), Math.min(contentBounds[3], artboardHeight)];
            if (Math.abs(placedWidth - (clippedBounds[2] - clippedBounds[0])) <= CONTENT_FIT_TOLERANCE &&
                Math.abs(placedHeight - (clippedBounds[3] - clippedBounds[1])) <= CONTENT_FIT_TOLERANCE) {
                mapping.originX = clippedBounds[0];
                mapping.originY = clippedBounds[1];
                mapping.mode = "content";
                return mapping;
            }
        }
        if (mapping.offsetSize >= LARGE_OFFSET_LIMIT) {
            mapping.mode = "none";
            return mapping;
        }
        mapping.originX = (artboardWidth - placedWidth) / 2;
        mapping.originY = (artboardHeight - placedHeight) / 2;
        mapping.mode = "center";
        return mapping;
    }

    /**
     * Illustrator の座標の点を InDesign の座標にする
     * @param {Object} mapping - computeMapping() の戻り値
     * @param {Array} point - [x, y]
     * @returns {Array} [x, y]
     */
    function mapPoint(mapping, point) {
        return [mapping.left + (point[0] - mapping.originX) * mapping.scaleX, mapping.top + (point[1] - mapping.originY) * mapping.scaleY];
    }

    /**
     * Illustrator の範囲 [左, 上, 右, 下] を InDesign の geometricBounds [上, 左, 下, 右] にする
     * @param {Object} mapping - computeMapping() の戻り値
     * @param {Array} bounds - [左, 上, 右, 下]
     * @returns {Array} [上, 左, 下, 右]
     */
    function mapBounds(mapping, bounds) {
        var topLeft = mapPoint(mapping, [bounds[0], bounds[1]]);
        var bottomRight = mapPoint(mapping, [bounds[2], bounds[3]]);
        return [topLeft[1], topLeft[0], bottomRight[1], bottomRight[0]];
    }

    /**
     * 作業1つを InDesign のオブジェクトにする
     * @param {Object} task - 作業
     * @param {Object} context - 再構築の文脈
     * @returns {PageItem|null} 作ったオブジェクト
     */
    function buildTask(task, context) {
        if (task.type === "path") {
            var pathItem = buildPath(task, context);
            context.report.counts.paths++;
            return pathItem;
        }
        if (task.type === "image") {
            var imageFrame = buildImage(task, context);
            context.report.counts.images++;
            if (task.reason) context.report.counts.rasterized++;
            if (task.original) {
                context.report.counts.originalImages++;
                if (task.extension === "psd" || task.extension === "psb") context.report.counts.psdImages++;
            } else if (task.pngReason) {
                context.report.counts.pngImages++;
                context.report.pngReasons[task.pngReason] = (context.report.pngReasons[task.pngReason] || 0) + 1;
            }
            return imageFrame;
        }
        if (task.type === "text") {
            var textFrame = buildText(task, context);
            context.report.counts.texts++;
            return textFrame;
        }
        return null;
    }

    /**
     * 作ったオブジェクトに［なし］のオブジェクトスタイルを当て、塗りと線を［なし］にする
     * @param {PageItem} pageItem - オブジェクト
     * @param {Object} context - 再構築の文脈
     * @returns {void}
     */
    function resetItemStyle(pageItem, context) {
        pageItem.applyObjectStyle(context.noneObjectStyle, true, true);
        pageItem.fillColor = context.noneSwatch;
        pageItem.strokeColor = context.noneSwatch;
    }

    /**
     * 輪郭の点を InDesign の entirePath の形にする
     * @param {Object} subpath - { points: [[左方向点, アンカー, 右方向点], …], closed }
     * @param {Object} mapping - 座標の換算
     * @returns {Array} entirePath
     */
    function toEntirePath(subpath, mapping) {
        var entirePath = [];
        for (var i = 0; i < subpath.points.length; i++) {
            var point = subpath.points[i];
            entirePath.push([mapPoint(mapping, point[0]), mapPoint(mapping, point[1]), mapPoint(mapping, point[2])]);
        }
        return entirePath;
    }

    /**
     * ポリゴンに輪郭（複合パスなら複数）を入れる
     * @param {Polygon} polygon - ポリゴン
     * @param {Array} subpaths - 輪郭
     * @param {Object} mapping - 座標の換算
     * @param {boolean} [evenOdd] - 偶奇規則の塗りか
     * @returns {void}
     */
    function setPolygonPaths(polygon, subpaths, mapping, evenOdd) {
        if (evenOdd) subpaths = orientForEvenOdd(subpaths);
        var pathCount = 0;
        for (var i = 0; i < subpaths.length; i++) {
            if (subpaths[i].points.length < 2) continue;
            var path = pathCount === 0 ? polygon.paths[0] : polygon.paths.add();
            path.entirePath = toEntirePath(subpaths[i], mapping);
            path.pathType = subpaths[i].closed ? PathType.CLOSED_PATH : PathType.OPEN_PATH;
            pathCount++;
        }
        if (pathCount === 0) throw new Error("Empty path");
    }

    /**
     * 偶奇規則の複合パスの向きをそろえる。InDesign は非ゼロ規則なので、
     * ほかの輪郭に囲まれた数が奇数の輪郭を、偶数のものと逆向きにして穴にする
     * @param {Array} subpaths - 輪郭
     * @returns {Array} 向きをそろえた輪郭
     */
    function orientForEvenOdd(subpaths) {
        var oriented = [];
        for (var i = 0; i < subpaths.length; i++) {
            var points = subpaths[i].points;
            if (points.length < 3) {
                oriented.push(subpaths[i]);
                continue;
            }
            var depth = 0;
            for (var j = 0; j < subpaths.length; j++) {
                if (j !== i && subpaths[j].points.length >= 3 && isPointInAnchors(points[0][1], subpaths[j].points)) depth++;
            }
            var wantPositive = depth % 2 === 0;
            if ((getSignedArea(points) > 0) !== wantPositive) oriented.push(reverseSubpath(subpaths[i]));
            else oriented.push(subpaths[i]);
        }
        return oriented;
    }

    /**
     * アンカーを結んだ多角形の符号付き面積
     * @param {Array} points - [[左方向点, アンカー, 右方向点], …]
     * @returns {number} 面積（向きで符号が変わる）
     */
    function getSignedArea(points) {
        var area = 0;
        for (var i = 0; i < points.length; i++) {
            var current = points[i][1];
            var next = points[(i + 1) % points.length][1];
            area += current[0] * next[1] - next[0] * current[1];
        }
        return area / 2;
    }

    /**
     * 点がアンカーを結んだ多角形の中にあるか
     * @param {Array} point - [x, y]
     * @param {Array} points - [[左方向点, アンカー, 右方向点], …]
     * @returns {boolean} 中にあれば true
     */
    function isPointInAnchors(point, points) {
        var inside = false;
        for (var i = 0, j = points.length - 1; i < points.length; j = i++) {
            var a = points[i][1];
            var b = points[j][1];
            if ((a[1] > point[1]) !== (b[1] > point[1]) && point[0] < (b[0] - a[0]) * (point[1] - a[1]) / (b[1] - a[1]) + a[0]) inside = !inside;
        }
        return inside;
    }

    /**
     * 輪郭の向きを逆にする（方向点の左右も入れ替える）
     * @param {Object} subpath - { points, closed }
     * @returns {Object} 逆向きの輪郭
     */
    function reverseSubpath(subpath) {
        var reversed = [];
        for (var i = subpath.points.length - 1; i >= 0; i--) {
            var point = subpath.points[i];
            reversed.push([point[2], point[1], point[0]]);
        }
        return { points: reversed, closed: subpath.closed };
    }

    /**
     * クリッピングマスクの形のフレームを作る
     * @param {Object} mask - { subpaths }
     * @param {Object} context - 再構築の文脈
     * @returns {Polygon} フレーム
     */
    function createMaskFrame(mask, context) {
        return createShape(null, mask.subpaths, context, false, 0);
    }

    /**
     * パス（複合パスを含む）を作る。クリッピングマスクがあれば、マスクの形のフレームの中に作る
     * @param {Object} task - パスの作業
     * @param {Object} context - 再構築の文脈
     * @returns {PageItem} 作ったオブジェクト
     */
    function buildPath(task, context) {
        var maskFrame = task.clip ? createMaskFrame(task.clip, context) : null;
        var shape = createShape(maskFrame, task.subpaths, context, task.evenOdd, task.corners || 0);
        applyPaint(shape, task.paint, context);
        if (task.shadow) applyDropShadow(shape, task.shadow, context);
        return maskFrame || shape;
    }

    /**
     * 輪郭の形のオブジェクトを作る。角丸長方形は長方形にして角オプションで角を丸め、
     * Illustrator の「角を丸くする」効果は角オプションにする
     * @param {PageItem|null} container - 入れるフレーム（なければスプレッド）
     * @param {Array} subpaths - 輪郭
     * @param {Object} context - 再構築の文脈
     * @param {boolean} evenOdd - 偶奇規則の塗りか
     * @param {number} effectRadius - 「角を丸くする」効果の半径（Illustrator の pt、なければ 0）
     * @returns {PageItem} 長方形またはポリゴン
     */
    function createShape(container, subpaths, context, evenOdd, effectRadius) {
        var mapping = context.mapping;
        var effectSize = effectRadius * (mapping.scaleX + mapping.scaleY) / 2;
        var roundRect = findRoundedRectangle(subpaths, mapping);
        var shape;
        if (roundRect) {
            shape = container ? container.rectangles.add() : context.spread.rectangles.add(context.layer);
            resetItemStyle(shape, context);
            shape.geometricBounds = roundRect.bounds;
            var radii = [];
            for (var i = 0; i < roundRect.radii.length; i++) radii.push(roundRect.radii[i] > 0 ? roundRect.radii[i] : effectSize);
            setCornerOptions(shape, radii);
        } else {
            shape = container ? container.polygons.add() : context.spread.polygons.add(context.layer);
            resetItemStyle(shape, context);
            setPolygonPaths(shape, subpaths, mapping, evenOdd);
            if (effectSize > 0) setCornerOptions(shape, [effectSize, effectSize, effectSize, effectSize]);
        }
        if (roundRect || effectSize > 0) context.report.counts.cornerOptions++;
        return shape;
    }

    /**
     * 角オプションを当てる（半径が 0 の角は角なし）
     * @param {PageItem} pageItem - 長方形・ポリゴン
     * @param {Array} radii - 左上・右上・右下・左下の半径（pt）
     * @returns {void}
     */
    function setCornerOptions(pageItem, radii) {
        for (var i = 0; i < CORNER_NAMES.length; i++) {
            if (radii[i] > 0) {
                pageItem[CORNER_NAMES[i] + "CornerOption"] = CornerOptions.ROUNDED_CORNER;
                pageItem[CORNER_NAMES[i] + "CornerRadius"] = radii[i];
            } else {
                pageItem[CORNER_NAMES[i] + "CornerOption"] = CornerOptions.NONE;
            }
        }
    }

    /**
     * 輪郭が、辺が水平・垂直で角が円弧の角丸長方形（丸くない角があってもよい）かを調べる
     * @param {Array} subpaths - 輪郭
     * @param {Object} mapping - 座標の換算
     * @returns {Object|null} { bounds: [上, 左, 下, 右], radii: [左上, 右上, 右下, 左下] }。丸い角がなければ null
     */
    function findRoundedRectangle(subpaths, mapping) {
        if (subpaths.length !== 1 || !subpaths[0].closed) return null;
        var source = subpaths[0].points;
        if (source.length < 5 || source.length > 8) return null;
        var points = [];
        for (var p = 0; p < source.length; p++) points.push([mapPoint(mapping, source[p][0]), mapPoint(mapping, source[p][1]), mapPoint(mapping, source[p][2])]);
        var count = points.length;
        var corners = [];
        var isStraight = [];
        for (var i = 0; i < count; i++) {
            var start = points[i];
            var end = points[(i + 1) % count];
            if (isSamePoint(start[2], start[1]) && isSamePoint(end[0], end[1])) {
                if (!isAxisSegment(start[1], end[1])) return null;
                isStraight.push(true);
            } else {
                var arcCorner = findArcCorner(start, end);
                if (!arcCorner) return null;
                corners.push(arcCorner);
                isStraight.push(false);
            }
        }
        for (var j = 0; j < count; j++) {
            var previous = (j + count - 1) % count;
            if (!isStraight[j] || !isStraight[previous]) continue;
            var before = points[previous][1];
            var at = points[j][1];
            var wasVertical = Math.abs(at[0] - before[0]) <= ROUND_RECT_TOLERANCE;
            var goesVertical = Math.abs(points[(j + 1) % count][1][0] - at[0]) <= ROUND_RECT_TOLERANCE;
            if (wasVertical === goesVertical) return null;
            corners.push({ x: at[0], y: at[1], radius: 0 });
        }
        if (corners.length !== 4) return null;
        return placeRoundedCorners(corners);
    }

    /**
     * 角の位置から、長方形の範囲と、左上から時計回りの半径を決める
     * @param {Array} corners - [{ x, y, radius }, …]（4つ）
     * @returns {Object|null} { bounds, radii }。角が長方形の4隅にそろわないか、丸い角がなければ null
     */
    function placeRoundedCorners(corners) {
        var left = corners[0].x;
        var right = corners[0].x;
        var top = corners[0].y;
        var bottom = corners[0].y;
        for (var i = 1; i < corners.length; i++) {
            left = Math.min(left, corners[i].x);
            right = Math.max(right, corners[i].x);
            top = Math.min(top, corners[i].y);
            bottom = Math.max(bottom, corners[i].y);
        }
        var radii = [null, null, null, null];
        var hasRound = false;
        for (var c = 0; c < corners.length; c++) {
            var corner = corners[c];
            var isLeft = Math.abs(corner.x - left) <= ROUND_RECT_TOLERANCE;
            var isRight = Math.abs(corner.x - right) <= ROUND_RECT_TOLERANCE;
            var isTop = Math.abs(corner.y - top) <= ROUND_RECT_TOLERANCE;
            var isBottom = Math.abs(corner.y - bottom) <= ROUND_RECT_TOLERANCE;
            if (isLeft === isRight || isTop === isBottom) return null;
            var slot = isTop ? (isLeft ? 0 : 1) : (isLeft ? 3 : 2);
            if (radii[slot] !== null) return null;
            radii[slot] = corner.radius;
            if (corner.radius > 0) hasRound = true;
        }
        return hasRound ? { bounds: [top, left, bottom, right], radii: radii } : null;
    }

    /**
     * 2つの点のあいだの曲線が、水平と垂直の辺をつなぐ 1/4 の円弧なら、その角（接線の交点）と半径を返す
     * @param {Array} start - 始点 [左方向点, アンカー, 右方向点]
     * @param {Array} end - 終点 [左方向点, アンカー, 右方向点]
     * @returns {Object|null} { x, y, radius }
     */
    function findArcCorner(start, end) {
        var from = start[1];
        var to = end[1];
        var outHandle = [start[2][0] - from[0], start[2][1] - from[1]];
        var inHandle = [end[0][0] - to[0], end[0][1] - to[1]];
        var width = Math.abs(to[0] - from[0]);
        var height = Math.abs(to[1] - from[1]);
        var radius = (width + height) / 2;
        if (radius <= ROUND_RECT_TOLERANCE || Math.abs(width - height) > Math.max(ROUND_RECT_TOLERANCE, radius * 0.01)) return null;
        var corner;
        if (Math.abs(outHandle[1]) <= ROUND_RECT_TOLERANCE && Math.abs(inHandle[0]) <= ROUND_RECT_TOLERANCE) corner = [to[0], from[1]];
        else if (Math.abs(outHandle[0]) <= ROUND_RECT_TOLERANCE && Math.abs(inHandle[1]) <= ROUND_RECT_TOLERANCE) corner = [from[0], to[1]];
        else return null;
        var handles = [[outHandle, from], [inHandle, to]];
        for (var i = 0; i < handles.length; i++) {
            var handle = handles[i][0];
            var anchor = handles[i][1];
            var ratio = (Math.abs(handle[0]) + Math.abs(handle[1])) / radius;
            if (ratio < ARC_HANDLE_RATIO_MIN || ratio > ARC_HANDLE_RATIO_MAX) return null;
            if (handle[0] * (corner[0] - anchor[0]) + handle[1] * (corner[1] - anchor[1]) <= 0) return null;
        }
        return { x: corner[0], y: corner[1], radius: radius };
    }

    /**
     * 2つの点が同じ位置か
     * @param {Array} first - [x, y]
     * @param {Array} second - [x, y]
     * @returns {boolean} 同じなら true
     */
    function isSamePoint(first, second) {
        return Math.abs(first[0] - second[0]) <= ROUND_RECT_TOLERANCE && Math.abs(first[1] - second[1]) <= ROUND_RECT_TOLERANCE;
    }

    /**
     * 線分が水平か垂直で、長さがあるか
     * @param {Array} from - [x, y]
     * @param {Array} to - [x, y]
     * @returns {boolean} 水平・垂直なら true
     */
    function isAxisSegment(from, to) {
        var width = Math.abs(to[0] - from[0]);
        var height = Math.abs(to[1] - from[1]);
        return (width <= ROUND_RECT_TOLERANCE && height > ROUND_RECT_TOLERANCE) || (height <= ROUND_RECT_TOLERANCE && width > ROUND_RECT_TOLERANCE);
    }

    /**
     * Illustrator のドロップシャドウを、InDesign のドロップシャドウにする
     * @param {PageItem} pageItem - オブジェクト
     * @param {Object} shadow - { x, y, blur（pt）, opacity（%）, blend, color }
     * @param {Object} context - 再構築の文脈
     * @returns {void}
     */
    function applyDropShadow(pageItem, shadow, context) {
        var mapping = context.mapping;
        var settings = pageItem.transparencySettings.dropShadowSettings;
        settings.mode = ShadowMode.DROP;
        settings.useGlobalLight = false;
        settings.xOffset = shadow.x * mapping.scaleX;
        settings.yOffset = shadow.y * mapping.scaleY;
        settings.size = shadow.blur * SHADOW_SIZE_PER_BLUR * (mapping.scaleX + mapping.scaleY) / 2;
        settings.spread = 0;
        settings.noise = 0;
        settings.opacity = Math.max(0, Math.min(100, shadow.opacity));
        var blendName = BLEND_MODE_NAMES[shadow.blend];
        settings.blendMode = (blendName && BlendMode[blendName]) ? BlendMode[blendName] : BlendMode.MULTIPLY;
        settings.effectColor = getColorSwatch(shadow.color, context).swatch;
    }

    /**
     * ドロップシャドウのある Illustrator のグループを、InDesign でもグループにしてシャドウを当てる（内側のグループから）
     * @param {Array} shadowGroups - [{ id, shadow }, …]（外側のグループほど前）
     * @param {Object} context - 再構築の文脈
     * @returns {void}
     */
    function applyShadowGroups(shadowGroups, context) {
        if (!shadowGroups) return;
        for (var g = shadowGroups.length - 1; g >= 0; g--) {
            var groupId = shadowGroups[g].id;
            var members = [];
            for (var i = 0; i < context.created.length; i++) {
                if (isInList(context.createdGroups[i], groupId)) members.push(i);
            }
            if (members.length === 0) continue;
            var target = context.created[members[0]];
            if (members.length > 1) {
                var items = [];
                for (var m = 0; m < members.length; m++) items.push(context.created[members[m]]);
                target = context.spread.groups.add(items, context.layer);
                context.created[members[0]] = target;
                for (var r = members.length - 1; r >= 1; r--) {
                    context.created.splice(members[r], 1);
                    context.createdGroups.splice(members[r], 1);
                }
            }
            applyDropShadow(target, shadowGroups[g].shadow, context);
        }
    }

    /**
     * 塗り・線・描画モードを当てる
     * @param {PageItem} pageItem - オブジェクト
     * @param {Object} paint - Illustrator の塗りと線
     * @param {Object} context - 再構築の文脈
     * @returns {void}
     */
    function applyPaint(pageItem, paint, context) {
        if (paint.fill) applyColor(pageItem, "fill", paint.fill, context);
        if (paint.stroke) {
            applyColor(pageItem, "stroke", paint.stroke, context);
            pageItem.strokeWeight = paint.strokeWidth * (context.mapping.scaleX + context.mapping.scaleY) / 2;
            pageItem.strokeAlignment = StrokeAlignment.CENTER_ALIGNMENT;
            if (paint.cap === "ROUNDENDCAP") pageItem.endCap = EndCap.ROUND_END_CAP;
            else if (paint.cap === "PROJECTINGENDCAP") pageItem.endCap = EndCap.PROJECTING_END_CAP;
            else pageItem.endCap = EndCap.BUTT_END_CAP;
            if (paint.join === "ROUNDENDJOIN") pageItem.endJoin = EndJoin.ROUND_END_JOIN;
            else if (paint.join === "BEVELENDJOIN") pageItem.endJoin = EndJoin.BEVEL_END_JOIN;
            else pageItem.endJoin = EndJoin.MITER_END_JOIN;
            pageItem.miterLimit = Math.max(MIN_MITER_LIMIT, Math.min(MAX_MITER_LIMIT, paint.miter));
            if (paint.dashes.length > 0) applyDashes(pageItem, paint.dashes, context);
        } else {
            pageItem.strokeWeight = 0;
        }
        applyBlendMode(pageItem, paint.blend);
    }

    /**
     * 破線を当てる（線種を破線にして、線分と間隔を入れる）
     * @param {PageItem} pageItem - オブジェクト
     * @param {Array} dashes - 線分と間隔（pt）
     * @param {Object} context - 再構築の文脈
     * @returns {void}
     */
    function applyDashes(pageItem, dashes, context) {
        var scale = (context.mapping.scaleX + context.mapping.scaleY) / 2;
        var dashAndGap = [];
        for (var i = 0; i < dashes.length; i++) dashAndGap.push(dashes[i] * scale);
        if (dashAndGap.length % 2 === 1) dashAndGap = dashAndGap.concat(dashAndGap);
        pageItem.strokeType = context.doc.strokeStyles.item("$ID/Dashed");
        pageItem.strokeDashAndGap = dashAndGap.slice(0, 12);
        /* Illustrator の破線は角で調整しない / Illustrator does not adjust dashes at corners */
        pageItem.strokeCornerAdjustment = StrokeCornerAdjustment.NONE;
    }

    /**
     * 描画モードを当てる
     * @param {PageItem} pageItem - オブジェクト
     * @param {string} blendName - Illustrator の描画モードの名前（"MULTIPLY" など）
     * @returns {void}
     */
    function applyBlendMode(pageItem, blendName) {
        if (!blendName || blendName === "NORMAL") return;
        var inDesignName = BLEND_MODE_NAMES[blendName];
        if (inDesignName && BlendMode[inDesignName]) pageItem.transparencySettings.blendingSettings.blendMode = BlendMode[inDesignName];
    }

    /**
     * 塗りか線にカラーを当てる（グラデーションはグラデーションスウォッチを作って、角度・長さを合わせる）
     * @param {PageItem} pageItem - オブジェクト
     * @param {string} paintKind - "fill" / "stroke"
     * @param {Object} colorDescription - Illustrator のカラー
     * @param {Object} context - 再構築の文脈
     * @returns {void}
     */
    function applyColor(pageItem, paintKind, colorDescription, context) {
        if (colorDescription.space === "GRADIENT") {
            pageItem[paintKind + "Color"] = getGradientSwatch(colorDescription, context);
            applyGradientGeometry(pageItem, paintKind, colorDescription, context);
            return;
        }
        var swatchInfo = getColorSwatch(colorDescription, context);
        pageItem[paintKind + "Color"] = swatchInfo.swatch;
        if (swatchInfo.tint < 100) pageItem[paintKind + "Tint"] = swatchInfo.tint;
    }

    /**
     * Illustrator のカラーに当たるスウォッチと濃淡を返す（なければプロセスカラーを作る）。
     * スポットカラーは、同じ名前のスウォッチがドキュメントにあるときだけ使う
     * @param {Object} colorDescription - Illustrator のカラー
     * @param {Object} context - 再構築の文脈
     * @returns {{swatch: Swatch, tint: number}} スウォッチと濃淡
     */
    function getColorSwatch(colorDescription, context) {
        if (!colorDescription) return { swatch: context.noneSwatch, tint: 100 };
        if (colorDescription.space === "SPOT") {
            var spotSwatch = context.doc.swatches.itemByName(colorDescription.name);
            if (spotSwatch.isValid) return { swatch: spotSwatch, tint: colorDescription.tint };
            context.spotToProcess[colorDescription.name] = true;
            return { swatch: getProcessColor(applyTintToColor(colorDescription.base, colorDescription.tint), context), tint: 100 };
        }
        return { swatch: getProcessColor(colorDescription, context), tint: 100 };
    }

    /**
     * スポットカラーの濃淡を、元のカラーの値に掛けたプロセスカラーにする
     * @param {Object} baseColor - スポットカラーの元のカラー
     * @param {number} tint - 濃淡（%）
     * @returns {Object} カラー
     */
    function applyTintToColor(baseColor, tint) {
        var ratio = tint / 100;
        if (!baseColor) return { space: "CMYK", values: [0, 0, 0, 100 * ratio] };
        var values = [];
        var i;
        if (baseColor.space === "RGB") {
            for (i = 0; i < 3; i++) values.push(255 - (255 - baseColor.values[i]) * ratio);
        } else if (baseColor.space === "LAB") {
            values = [100 - (100 - baseColor.values[0]) * ratio, baseColor.values[1] * ratio, baseColor.values[2] * ratio];
        } else {
            for (i = 0; i < baseColor.values.length; i++) values.push(baseColor.values[i] * ratio);
        }
        return { space: baseColor.space, values: values };
    }

    /**
     * プロセスカラーのスウォッチを返す（同じ値の名前のものがあれば使い、なければ作る）。
     * オプションがオンなら、RGB は CMYK に変換してから作る
     * @param {Object} colorDescription - カラー（RGB / CMYK / GRAY / LAB）
     * @param {Object} context - 再構築の文脈
     * @returns {Color} スウォッチ
     */
    function getProcessColor(colorDescription, context) {
        var space;
        var values;
        var name;
        var v = colorDescription.values;
        if (colorDescription.space === "RGB") {
            values = [Math.round(v[0]), Math.round(v[1]), Math.round(v[2])];
            space = ColorSpace.RGB;
            name = "R=" + values[0] + " G=" + values[1] + " B=" + values[2];
            if (context.options.convertRgbToCmyk) {
                if (!context.swatchCache[name]) {
                    context.swatchCache[name] = getProcessColor({ space: "CMYK", values: convertRgbToPrintCmyk(values, context) }, context);
                    context.report.counts.rgbToCmyk++;
                }
                return context.swatchCache[name];
            }
        } else if (colorDescription.space === "LAB") {
            values = [roundTo(v[0], 1), roundTo(v[1], 1), roundTo(v[2], 1)];
            space = ColorSpace.LAB;
            name = "L=" + values[0] + " a=" + values[1] + " b=" + values[2];
        } else {
            values = colorDescription.space === "GRAY" ? [0, 0, 0, roundTo(v[0], 1)] : [roundTo(v[0], 1), roundTo(v[1], 1), roundTo(v[2], 1), roundTo(v[3], 1)];
            space = ColorSpace.CMYK;
            name = "C=" + values[0] + " M=" + values[1] + " Y=" + values[2] + " K=" + values[3];
            /* RGB と CMYK が混ざったファイルは、Illustrator が開くときに RGB の黒を4色の黒にするので K100 に戻す
               When a file mixes RGB and CMYK, Illustrator turns RGB black into four-color black on opening */
            if (context.options.convertRgbToCmyk && hasFraction(values) && (isNearBlack(values) || isConvertedK100(values, context))) {
                if (!context.swatchCache[name]) {
                    context.swatchCache[name] = getProcessColor({ space: "CMYK", values: [0, 0, 0, 100] }, context);
                    context.report.counts.nearBlackToK100++;
                }
                return context.swatchCache[name];
            }
        }
        if (context.swatchCache[name]) return context.swatchCache[name];
        var color = context.doc.colors.itemByName(name);
        if (!color.isValid) color = context.doc.colors.add({ name: name, model: ColorModel.PROCESS, space: space, colorValue: values });
        context.swatchCache[name] = color;
        return color;
    }

    /**
     * RGB の値を、印刷向けに整えた CMYK の値にする。
     * K100_RGB_COLORS の色とほぼ黒は K100、ほかは総インク量を上限に収めて CMYK_STEP 刻みにする
     * @param {Array<number>} rgbValues - RGB の値（0〜255）
     * @param {Object} context - 再構築の文脈
     * @returns {Array<number>} CMYK の値（%）
     */
    function convertRgbToPrintCmyk(rgbValues, context) {
        for (var i = 0; i < K100_RGB_COLORS.length; i++) {
            if (rgbValues.join(",") === K100_RGB_COLORS[i].join(",")) return [0, 0, 0, 100];
        }
        var cmykValues = convertRgbToCmyk(rgbValues, context);
        if (isNearBlack(cmykValues)) return [0, 0, 0, 100];
        return roundCmykWithinLimit(limitTotalInk(cmykValues, context.options.inkLimit), context.options.inkLimit);
    }

    /**
     * RGB の値を、ドキュメントのプロファイルで CMYK の値にする
     * @param {Array<number>} rgbValues - RGB の値（0〜255）
     * @param {Object} context - 再構築の文脈
     * @returns {Array<number>} CMYK の値（%）
     */
    function convertRgbToCmyk(rgbValues, context) {
        /* 一時的なカラーのカラースペースを変えて、ドキュメントのプロファイルで変換する
           Convert with the document profiles by switching the color space of a temporary color */
        var probeColor = context.doc.colors.add({ model: ColorModel.PROCESS, space: ColorSpace.RGB, colorValue: rgbValues });
        probeColor.space = ColorSpace.CMYK;
        var cmykValues = probeColor.colorValue;
        probeColor.remove();
        return cmykValues;
    }

    /**
     * K100_RGB_COLORS の色を、Illustrator が CMYK に変換した値かどうか。
     * 同じプロファイルなら InDesign の変換と同じ値になる（2026-12-16 実測）
     * @param {Array<number>} cmykValues - CMYK の値（%、小数点以下1桁）
     * @param {Object} context - 再構築の文脈
     * @returns {boolean} 変換した値と同じなら true
     */
    function isConvertedK100(cmykValues, context) {
        var i;
        if (!context.convertedK100Values) {
            context.convertedK100Values = [];
            for (i = 0; i < K100_RGB_COLORS.length; i++) context.convertedK100Values.push(convertRgbToCmyk(K100_RGB_COLORS[i], context));
        }
        for (i = 0; i < context.convertedK100Values.length; i++) {
            var isSame = true;
            for (var ink = 0; ink < 4; ink++) {
                if (Math.abs(cmykValues[ink] - context.convertedK100Values[i][ink]) > K100_MATCH_TOLERANCE) isSame = false;
            }
            if (isSame) return true;
        }
        return false;
    }

    /**
     * 4色ともインクが多く、CMY の差が小さい「ほぼ黒」かどうか
     * @param {Array<number>} cmykValues - CMYK の値（%）
     * @returns {boolean} ほぼ黒なら true
     */
    function isNearBlack(cmykValues) {
        var lowestCmy = Math.min(cmykValues[0], cmykValues[1], cmykValues[2]);
        var highestCmy = Math.max(cmykValues[0], cmykValues[1], cmykValues[2]);
        return cmykValues[3] >= NEAR_BLACK_MIN && lowestCmy >= NEAR_BLACK_MIN && highestCmy - lowestCmy <= NEAR_BLACK_MAX_SPREAD;
    }

    /**
     * 小数の値があるかどうか（プロファイルで変換した色の目印。レジストレーションの 100・100・100・100 などは含めない）
     * @param {Array<number>} values - 値
     * @returns {boolean} 小数の値があれば true
     */
    function hasFraction(values) {
        for (var i = 0; i < values.length; i++) {
            if (values[i] !== Math.round(values[i])) return true;
        }
        return false;
    }

    /**
     * 総インク量を上限に収める。CMY のグレー成分を K に置き換え、足りなければ CMY を同じ比率で減らす
     * @param {Array<number>} cmykValues - CMYK の値（%）
     * @param {number} inkLimit - 総インク量の上限（%）
     * @returns {Array<number>} CMYK の値（%）
     */
    function limitTotalInk(cmykValues, inkLimit) {
        var cyan = cmykValues[0];
        var magenta = cmykValues[1];
        var yellow = cmykValues[2];
        var black = cmykValues[3];
        var excess = cyan + magenta + yellow + black - inkLimit;
        if (excess <= 0) return cmykValues;
        /* CMY を1ずつ減らして K を1増やすと、合計は2減る / Moving 1 from each of CMY to K lowers the total by 2 */
        var moved = Math.min(cyan, magenta, yellow, Math.ceil(excess / 2), 100 - black);
        cyan -= moved;
        magenta -= moved;
        yellow -= moved;
        black += moved;
        var cmyRatio = Math.min(1, (inkLimit - black) / (cyan + magenta + yellow));
        return [cyan * cmyRatio, magenta * cmyRatio, yellow * cmyRatio, black];
    }

    /**
     * CMYK の値を CMYK_STEP 刻みに丸め、丸めて上限を超えた分は CMY のいちばん大きい値から減らす
     * @param {Array<number>} cmykValues - CMYK の値（%）
     * @param {number} inkLimit - 総インク量の上限（%）
     * @returns {Array<number>} CMYK の値（%）
     */
    function roundCmykWithinLimit(cmykValues, inkLimit) {
        var rounded = [];
        var total = 0;
        for (var i = 0; i < 4; i++) {
            rounded.push(Math.round(cmykValues[i] / CMYK_STEP) * CMYK_STEP);
            total += rounded[i];
        }
        while (total > inkLimit) {
            var highest = 0;
            if (rounded[1] > rounded[highest]) highest = 1;
            if (rounded[2] > rounded[highest]) highest = 2;
            rounded[highest] -= CMYK_STEP;
            total -= CMYK_STEP;
        }
        return rounded;
    }

    /**
     * 小数点以下の桁で丸める
     * @param {number} value - 数値
     * @param {number} digits - 桁数
     * @returns {number} 丸めた数値
     */
    function roundTo(value, digits) {
        var factor = Math.pow(10, digits);
        return Math.round(value * factor) / factor;
    }

    /**
     * グラデーションスウォッチを作る（同じ中身のものは使い回す）
     * @param {Object} gradientDescription - Illustrator のグラデーション
     * @param {Object} context - 再構築の文脈
     * @returns {Gradient} グラデーションスウォッチ
     */
    function getGradientSwatch(gradientDescription, context) {
        var cacheKey = "gradient:" + serializeToSource({ type: gradientDescription.gradientType, stops: gradientDescription.stops });
        if (context.swatchCache[cacheKey]) return context.swatchCache[cacheKey];
        var gradientName = getUniqueName(context.doc.gradients, SCRIPT_NAME + " Gradient");
        var gradient = context.doc.gradients.add({ name: gradientName, type: gradientDescription.gradientType === "RADIAL" ? GradientType.RADIAL : GradientType.LINEAR });
        var stops = gradientDescription.stops;
        while (gradient.gradientStops.length < stops.length) gradient.gradientStops.add();
        for (var i = 0; i < stops.length; i++) {
            var gradientStop = gradient.gradientStops[i];
            var swatchInfo = getColorSwatch(stops[i].color, context);
            gradientStop.stopColor = swatchInfo.tint < 100 ? getTintSwatch(swatchInfo.swatch, swatchInfo.tint, context) : swatchInfo.swatch;
            gradientStop.location = Math.max(0, Math.min(100, stops[i].ramp));
            /* InDesign の中間点は前の分岐点との間、Illustrator は次の分岐点との間 / InDesign's midpoint is toward the previous stop */
            if (i > 0) gradientStop.midpoint = Math.max(13, Math.min(87, stops[i - 1].mid));
        }
        context.swatchCache[cacheKey] = gradient;
        return gradient;
    }

    /**
     * 濃淡スウォッチを返す（なければ作る）
     * @param {Swatch} baseSwatch - 元のスウォッチ
     * @param {number} tint - 濃淡（%）
     * @param {Object} context - 再構築の文脈
     * @returns {Tint} 濃淡スウォッチ
     */
    function getTintSwatch(baseSwatch, tint, context) {
        var tintValue = roundTo(tint, 1);
        var cacheKey = "tint:" + baseSwatch.name + ":" + tintValue;
        if (context.swatchCache[cacheKey]) return context.swatchCache[cacheKey];
        var tintSwatch = context.doc.tints.add(baseSwatch, { tintValue: tintValue });
        context.swatchCache[cacheKey] = tintSwatch;
        return tintSwatch;
    }

    /**
     * コレクションの中で重ならない名前を返す（「名前」「名前 2」…）
     * @param {Object} collection - スウォッチなどのコレクション
     * @param {string} baseName - 元の名前
     * @returns {string} 名前
     */
    function getUniqueName(collection, baseName) {
        var candidate = baseName;
        var counter = 2;
        while (collection.itemByName(candidate).isValid) {
            candidate = baseName + " " + counter;
            counter++;
        }
        return candidate;
    }

    /**
     * グラデーションの始点・長さ・角度を合わせる
     * @param {PageItem} pageItem - オブジェクト
     * @param {string} paintKind - "fill" / "stroke"
     * @param {Object} gradientDescription - Illustrator のグラデーション
     * @param {Object} context - 再構築の文脈
     * @returns {void}
     */
    function applyGradientGeometry(pageItem, paintKind, gradientDescription, context) {
        var geometry = getGradientGeometry(gradientDescription, context.mapping);
        var prefix = paintKind === "fill" ? "gradientFill" : "gradientStroke";
        pageItem[prefix + "Start"] = geometry.start;
        pageItem[prefix + "Length"] = geometry.length;
        pageItem[prefix + "Angle"] = geometry.angle;
    }

    /**
     * Illustrator のグラデーション（行列で変形した始点・終点）から、InDesign の始点・長さ・角度を求める
     * @param {Object} gradientDescription - Illustrator のグラデーション
     * @param {Object} mapping - 座標の換算
     * @returns {{start: Array, length: number, angle: number}} 始点・長さ・角度
     */
    function getGradientGeometry(gradientDescription, mapping) {
        var start = mapPoint(mapping, gradientDescription.start);
        var end = mapPoint(mapping, gradientDescription.end);
        var deltaX = end[0] - start[0];
        var deltaY = end[1] - start[1];
        var length = Math.sqrt(deltaX * deltaX + deltaY * deltaY);
        if (gradientDescription.gradientType === "RADIAL") {
            /* 縦横比が異なる円形は、2つの半径の相乗平均にする / For an elliptical radial, use the geometric mean of the two radii */
            var side = mapPoint(mapping, gradientDescription.side);
            var sideX = side[0] - start[0];
            var sideY = side[1] - start[1];
            length = Math.sqrt(length * Math.sqrt(sideX * sideX + sideY * sideY));
        }
        return {
            start: start,
            length: length,
            /* InDesign の角度は反時計回り（y は下向き）/ InDesign angles are counterclockwise (y down) */
            angle: Math.atan2(-deltaY, deltaX) * 180 / Math.PI
        };
    }

    /**
     * 画像（元の画像ファイル・書き出した PNG）を配置する。クリッピングマスクがあれば、マスクの形のフレームに入れる。
     * 元の画像ファイルも PNG も、Illustrator での画像の範囲に合わせて大きさを決める
     * @param {Object} task - 画像の作業
     * @param {Object} context - 再構築の文脈
     * @returns {PageItem} フレーム
     */
    function buildImage(task, context) {
        var imageBounds = mapBounds(context.mapping, task.bounds);
        var frame;
        if (task.clip) {
            frame = createMaskFrame(task.clip, context);
        } else {
            frame = context.spread.rectangles.add(context.layer);
            resetItemStyle(frame, context);
            frame.geometricBounds = imageBounds;
        }
        var placedGraphic = frame.place(new File(task.file))[0];
        placedGraphic.geometricBounds = imageBounds;
        applyBlendMode(frame, task.blend);
        return frame;
    }

    // =========================================
    // テキストの再構築 / Rebuilding text
    // =========================================

    /**
     * テキストフレームを作る。行の位置を元のベースラインと左端（揃えの側）に合わせ、あふれたら少しずつ広げる
     * @param {Object} task - テキストの作業
     * @param {Object} context - 再構築の文脈
     * @returns {TextFrame} テキストフレーム
     */
    function buildText(task, context) {
        var mapping = context.mapping;
        var frame = context.spread.textFrames.add(context.layer);
        resetItemStyle(frame, context);
        var framePreferences = frame.textFramePreferences;
        framePreferences.insetSpacing = [0, 0, 0, 0];
        framePreferences.firstBaselineOffset = FirstBaseline.ASCENT_OFFSET;
        framePreferences.autoSizingType = AutoSizingTypeEnum.OFF;
        framePreferences.verticalJustification = VerticalJustification.TOP_ALIGN;
        framePreferences.ignoreWrap = true;
        frame.geometricBounds = getInitialTextBounds(task, mapping);
        if (task.vertical) frame.parentStory.storyPreferences.storyOrientation = StoryHorizontalOrVertical.VERTICAL;
        var frames = [frame];
        if (task.chainBounds) {
            /* Illustrator のスレッドテキストは、フレームをつないでから流し込む / Link the frames of threaded text before filling */
            for (var c = 1; c < task.chainBounds.length; c++) {
                var linkedFrame = context.spread.textFrames.add(context.layer);
                resetItemStyle(linkedFrame, context);
                linkedFrame.textFramePreferences.properties = {
                    insetSpacing: [0, 0, 0, 0], firstBaselineOffset: FirstBaseline.ASCENT_OFFSET, autoSizingType: AutoSizingTypeEnum.OFF,
                    verticalJustification: VerticalJustification.TOP_ALIGN, ignoreWrap: true
                };
                linkedFrame.geometricBounds = mapBounds(mapping, task.chainBounds[c]);
                frames[frames.length - 1].nextTextFrame = linkedFrame;
                frames.push(linkedFrame);
            }
        }

        fillTextFrame(frame, task, context);
        var isRotated = Math.abs(task.angle) > 0.05 && task.anchor;
        if (task.kind !== "AREATEXT") {
            resolveOverflow(frame, task, context);
            if (isRotated) rotateAroundAnchor(frame, task, mapping);
            else if (!task.vertical) alignFirstLine(frame, task, mapping);
        }
        if (frames[frames.length - 1].overflows) context.report.counts.overflow++;
        for (var f = 0; f < frames.length; f++) {
            applyBlendMode(frames[f], task.blend);
            if (task.shadow) applyDropShadow(frames[f], task.shadow, context);
        }
        return frames.length > 1 ? frames : frame;
    }

    /**
     * テキストフレームの最初の大きさ（広げすぎず、あふれにくい大きさ）を決める
     * @param {Object} task - テキストの作業
     * @param {Object} mapping - 座標の換算
     * @returns {Array} geometricBounds
     */
    function getInitialTextBounds(task, mapping) {
        if (task.kind === "AREATEXT" && task.areaBounds) return mapBounds(mapping, task.areaBounds);
        var size = getLargestSize(task.paragraphs[0].runs.length ? task.paragraphs[0].runs : [{ size: 12 }]) * mapping.scaleY * task.paragraphs[0].scale[1];
        var bounds = task.bounds;
        if (task.vertical || Math.abs(task.angle) > 0.05) {
            if (Math.abs(task.angle) > 0.05 && task.anchor) {
                /* 回転は後で当てるので、回転していない形で作る / Build unrotated; rotation comes later */
                var width = estimateTextWidth(task) * mapping.scaleX;
                var anchor = mapPoint(mapping, task.anchor);
                return [anchor[1] - size * 1.2, anchor[0], anchor[1] + size * 0.5 + (task.paragraphs.length - 1) * size * 1.5, anchor[0] + width + size];
            }
            var mapped = mapBounds(mapping, bounds);
            return [mapped[0], mapped[1] - size * 0.25, mapped[2] + size, mapped[3] + size * 0.25];
        }
        var firstBaseline = task.lineBaselines ? task.lineBaselines[0] : task.anchor[1];
        var lastBaseline = task.lineBaselines ? task.lineBaselines[task.lineBaselines.length - 1] : firstBaseline;
        var left = task.x0 !== undefined ? task.x0 : bounds[0];
        var right = task.x1 !== undefined ? task.x1 : bounds[2];
        var topLeft = mapPoint(mapping, [left, firstBaseline]);
        var bottomRight = mapPoint(mapping, [right, lastBaseline]);
        var slack = task.align === "justify" ? 0 : size * 0.5;
        var frameLeft = topLeft[0];
        var frameRight = bottomRight[0];
        if (task.align === "right") frameLeft -= slack;
        else if (task.align === "center") {
            frameLeft -= slack / 2;
            frameRight += slack / 2;
        } else frameRight += slack;
        return [topLeft[1] - size * 1.1, frameLeft, bottomRight[1] + size * 0.5, frameRight];
    }

    /**
     * 回転したテキストの幅の見当（文字数×文字サイズ）
     * @param {Object} task - テキストの作業
     * @returns {number} 幅（pt）
     */
    function estimateTextWidth(task) {
        var longest = 0;
        for (var i = 0; i < task.paragraphs.length; i++) {
            var runs = task.paragraphs[i].runs;
            var width = 0;
            for (var r = 0; r < runs.length; r++) width += countCharacters(runs[r].text) * runs[r].size * (runs[r].hScale || 100) / 100;
            longest = Math.max(longest, width);
        }
        return longest;
    }

    /**
     * テキストを流し込み、段落スタイル・文字スタイル・行送りを当てる
     * @param {TextFrame} frame - テキストフレーム
     * @param {Object} task - テキストの作業
     * @param {Object} context - 再構築の文脈
     * @returns {void}
     */
    function fillTextFrame(frame, task, context) {
        var paragraphTexts = [];
        for (var i = 0; i < task.paragraphs.length; i++) paragraphTexts.push(joinRunTexts(task.paragraphs[i].runs));
        frame.parentStory.contents = paragraphTexts.join("\r");
        var story = frame.parentStory;
        var characterIndex = 0;
        var manualKerns = [];
        for (var p = 0; p < task.paragraphs.length; p++) {
            var paragraphSpec = task.paragraphs[p];
            var paragraphLength = countCharacters(paragraphTexts[p]);
            var baseRun = findDominantRun(paragraphSpec.runs);
            var paragraphFormat = createParagraphFormat(paragraphSpec, baseRun, context);
            var paragraphStyle = getParagraphStyle(paragraphFormat, context);
            var paragraphEnd = characterIndex + paragraphLength + (p < task.paragraphs.length - 1 ? 1 : 0);
            if (paragraphEnd > characterIndex) {
                story.characters.itemByRange(characterIndex, paragraphEnd - 1).applyParagraphStyle(paragraphStyle, true);
            } else {
                story.insertionPoints[characterIndex].applyParagraphStyle(paragraphStyle, true);
            }
            var baseCharacterKey = serializeToSource(createCharacterFormat(baseRun, paragraphSpec.scale, context));
            var runStart = characterIndex;
            for (var r = 0; r < paragraphSpec.runs.length; r++) {
                var run = paragraphSpec.runs[r];
                var runLength = countCharacters(run.text);
                if (runLength > 0) {
                    var characterFormat = createCharacterFormat(run, paragraphSpec.scale, context);
                    if (serializeToSource(characterFormat) !== baseCharacterKey) {
                        story.characters.itemByRange(runStart, runStart + runLength - 1).applyCharacterStyle(getCharacterStyle(characterFormat, context));
                    }
                    if (run.kerns) {
                        for (var k = 0; k < run.kerns.length; k++) manualKerns.push([runStart + run.kerns[k][0], run.kerns[k][1]]);
                    }
                }
                runStart += runLength;
            }
            applyLineLeadings(story, characterIndex, paragraphTexts[p], paragraphSpec, paragraphFormat, context);
            characterIndex = paragraphEnd;
        }
        applyManualKerns(story, manualKerns);
    }

    /**
     * 手動カーニングを当てる。Illustrator も InDesign も、値は文字の前（insertionPoints の同じ位置）に入る
     * @param {Story} story - ストーリー
     * @param {Array} manualKerns - [ストーリーの文字の位置, 値（1/1000 em）] の一覧
     * @returns {void}
     */
    function applyManualKerns(story, manualKerns) {
        for (var i = 0; i < manualKerns.length; i++) {
            var position = manualKerns[i][0];
            if (position <= 0 || position >= story.insertionPoints.length) continue;
            story.insertionPoints[position].kerningValue = Math.round(manualKerns[i][1]);
        }
    }

    /**
     * 段落の中で最も文字数の多い書式の文字の並び（段落スタイルの元にする）
     * @param {Array} runs - 文字の並び
     * @returns {Object} 文字の並び
     */
    function findDominantRun(runs) {
        var bestRun = runs[0];
        var bestCount = -1;
        for (var i = 0; i < runs.length; i++) {
            var count = countCharacters(runs[i].text.replace(/\s/g, ""));
            if (count > bestCount) {
                bestCount = count;
                bestRun = runs[i];
            }
        }
        return bestRun || { font: { name: "", family: "", style: "" }, size: 12, tracking: 0, leading: 14.4, hScale: 100, vScale: 100, baselineShift: 0, fill: null, stroke: null, strokeWeight: 0 };
    }

    /**
     * 文字の書式（InDesign で当てる値）を作る
     * @param {Object} run - 文字の並び
     * @param {Array} scale - テキストの変形の倍率
     * @param {Object} context - 再構築の文脈
     * @returns {Object} 文字の書式
     */
    function createCharacterFormat(run, scale, context) {
        var mapping = context.mapping;
        var verticalFactor = mapping.scaleY * scale[1];
        var horizontalFactor = mapping.scaleX * scale[0];
        var font = context.fontResolver.resolve(run.font);
        return {
            fontName: font.fontName,
            fontLabel: font.label,
            size: roundTo(run.size * verticalFactor, 3),
            tracking: roundTo(run.tracking, 1),
            hScale: roundTo((run.hScale || 100) * horizontalFactor / verticalFactor, 2),
            vScale: roundTo(run.vScale || 100, 2),
            baselineShift: roundTo((run.baselineShift || 0) * verticalFactor, 3),
            kerningMethod: KERNING_METHOD_NAMES[run.kerningMethod] || null,
            /* Illustrator はオプティカルのときプロポーショナルメトリクスを使わない（2026-12-13 実測）/ Illustrator ignores proportional metrics with optical kerning */
            proportionalMetrics: typeof run.proportionalMetrics === "boolean" ? (run.proportionalMetrics && run.kerningMethod !== "OPTICAL") : null,
            tsume: typeof run.tsume === "number" ? roundTo(Math.max(0, Math.min(100, run.tsume)) / 100, 3) : null,
            leadingAki: typeof run.akiLeft === "number" ? roundTo(run.akiLeft, 3) : null,
            trailingAki: typeof run.akiRight === "number" ? roundTo(run.akiRight, 3) : null,
            fill: run.fill,
            stroke: run.stroke,
            strokeWeight: run.stroke ? roundTo(run.strokeWeight * verticalFactor, 3) : 0
        };
    }

    /**
     * 段落の書式を作る（文字の書式に、揃え・インデント・アキ・行送りを足す）
     * @param {Object} paragraphSpec - 段落の指定
     * @param {Object} baseRun - 段落の元になる文字の並び
     * @param {Object} context - 再構築の文脈
     * @returns {Object} 段落の書式
     */
    function createParagraphFormat(paragraphSpec, baseRun, context) {
        var mapping = context.mapping;
        var format = createCharacterFormat(baseRun, paragraphSpec.scale, context);
        var horizontalFactor = mapping.scaleX * paragraphSpec.scale[0];
        var verticalFactor = mapping.scaleY * paragraphSpec.scale[1];
        format.justification = paragraphSpec.justification;
        format.leftIndent = roundTo(paragraphSpec.leftIndent * horizontalFactor, 3);
        format.rightIndent = roundTo(paragraphSpec.rightIndent * horizontalFactor, 3);
        format.firstLineIndent = roundTo(paragraphSpec.firstLineIndent * horizontalFactor, 3);
        format.spaceBefore = roundTo(paragraphSpec.spaceBefore * verticalFactor, 3);
        format.spaceAfter = roundTo(paragraphSpec.spaceAfter * verticalFactor, 3);
        format.mojikumi = resolveMojikumi(paragraphSpec.mojikumi, context);
        var leading = paragraphSpec.lineLeadings.length > 0 ? paragraphSpec.lineLeadings[0] * mapping.scaleY : (baseRun.leading || baseRun.size * 1.2) * verticalFactor;
        format.leading = roundTo(leading, 2);
        if (paragraphSpec.reflow) format.singleLineComposer = true;
        return format;
    }

    /**
     * Illustrator の文字組みアキ量設定を、InDesign で当てる値の目印にする。
     * 約物半角・ツメ組みは同じ組み方の設定をドキュメントに作る。ドキュメントにないカスタムの設定は「行末約物半角」にして結果に出す
     * @param {string|null} sourceMojikumi - Illustrator で読んだ値（"" は「なし」、組み込みは ID、カスタムは名前）。null は読めなかった
     * @param {Object} context - 再構築の文脈
     * @returns {string|null} "nothing" / "enum:MojikumiTableDefaults の名前" / "table:ドキュメントの設定の名前"。null なら当てない
     */
    function resolveMojikumi(sourceMojikumi, context) {
        if (typeof sourceMojikumi !== "string") return null;
        if (sourceMojikumi === "") return "nothing";
        if (MOJIKUMI_TABLES.hasOwnProperty(sourceMojikumi)) return "enum:" + MOJIKUMI_TABLES[sourceMojikumi];
        if (MOJIKUMI_EMULATED_SETS.hasOwnProperty(sourceMojikumi)) return "table:" + getEmulatedMojikumiTable(sourceMojikumi, context);
        if (context.doc.mojikumiTables.itemByName(sourceMojikumi).isValid) return "table:" + sourceMojikumi;
        addUniqueName(context.report.mojikumiFallbacks, sourceMojikumi);
        return "enum:" + MOJIKUMI_FALLBACK_TABLE;
    }

    /**
     * 約物半角・ツメ組みと同じ組み方の文字組みアキ量設定を返す（ドキュメントになければ作る）
     * @param {string} setId - Illustrator の設定の ID（"YakumonoHankaku" / "TsumeGumi"）
     * @param {Object} context - 再構築の文脈
     * @returns {string} 設定の名前
     */
    function getEmulatedMojikumiTable(setId, context) {
        var tableName = getLabel("mojikumiTableName." + setId);
        if (!context.doc.mojikumiTables.itemByName(tableName).isValid) {
            context.doc.mojikumiTables.add({
                name: tableName,
                basedOnMojikumiSet: MojikumiTableDefaults.LINE_END_ALL_ONE_HALF_EM_ENUM,
                overrideMojikumiAkiList: createEmulatedAkiList(setId)
            });
            addUniqueName(context.report.mojikumiCreated, tableName);
        }
        return tableName;
    }

    /**
     * 約物半角・ツメ組みのアキの上書きの一覧を作る。
     * 約物半角：括弧・読点・句点の前後をベタにする（中点の四分アキと和欧間は残す）。
     * ツメ組み：すべてベタにし、句点のあと（約物と行末を除く）だけ八分アキにする
     * @param {string} setId - Illustrator の設定の ID
     * @returns {Array} overrideMojikumiAkiList に入れる一覧
     */
    function createEmulatedAkiList(setId) {
        var akiList = [];
        var isTsume = setId === "TsumeGumi";
        for (var previousClass = 0; previousClass <= MOJIKUMI_CLASS_MAX; previousClass++) {
            for (var nextClass = 0; nextClass <= MOJIKUMI_CLASS_MAX; nextClass++) {
                if (!isTsume && !isInList(MOJIKUMI_PUNCTUATION_CLASSES, previousClass) && !isInList(MOJIKUMI_PUNCTUATION_CLASSES, nextClass)) continue;
                akiList.push([previousClass, nextClass, false, 0, 0, 0, 1, false]);
                akiList.push([previousClass, nextClass, true, 0, 0, 0, 1, false]);
            }
        }
        if (isTsume) {
            /* あとの件が優先されるので、ベタのあとに足す / later entries win, so these go after the zero entries */
            for (var p = 0; p < MOJIKUMI_PERIOD_CLASSES.length; p++) {
                for (var sideClass = 0; sideClass <= MOJIKUMI_CLASS_MAX; sideClass++) {
                    if (isInList(MOJIKUMI_PUNCTUATION_CLASSES, sideClass) || sideClass === MOJIKUMI_LINE_END_CLASS) continue;
                    akiList.push([MOJIKUMI_PERIOD_CLASSES[p], sideClass, true, MOJIKUMI_TSUME_PERIOD_AKI, MOJIKUMI_TSUME_PERIOD_AKI, MOJIKUMI_TSUME_PERIOD_AKI, 1, false]);
                }
            }
        }
        return akiList;
    }

    /**
     * 配列に値が含まれるか
     * @param {Array} list - 配列
     * @param {*} value - 値
     * @returns {boolean} 含まれれば true
     */
    function isInList(list, value) {
        for (var i = 0; i < list.length; i++) {
            if (list[i] === value) return true;
        }
        return false;
    }

    /**
     * 名前の一覧に、まだなければ足す
     * @param {Array} names - 名前の一覧
     * @param {string} name - 名前
     * @returns {void}
     */
    function addUniqueName(names, name) {
        if (!isInList(names, name)) names.push(name);
    }

    /**
     * 段落スタイルに文字組みアキ量設定を当てる
     * @param {ParagraphStyle} paragraphStyle - 段落スタイル
     * @param {string} mojikumiKey - resolveMojikumi() の値
     * @returns {void}
     */
    function applyMojikumi(paragraphStyle, mojikumiKey) {
        if (mojikumiKey === "nothing") {
            /* スタイルに MojikumiTableDefaults.NOTHING を入れると「行末約物半角」に戻るので、文字列で「なし」にする
               NOTHING set as an enum on a style falls back to the default, so set "none" by its key string */
            paragraphStyle.mojikumi = "$ID/Nothing";
        } else if (mojikumiKey.indexOf("enum:") === 0) {
            paragraphStyle.mojikumi = MojikumiTableDefaults[mojikumiKey.substring(5)];
        } else if (mojikumiKey.indexOf("table:") === 0) {
            paragraphStyle.mojikumi = mojikumiKey.substring(6);
        }
    }

    /**
     * 結合した行の行送りが段落の行送りと異なるとき、その行の文字に行送りを当てる
     * @param {Story} story - ストーリー
     * @param {number} startIndex - 段落の最初の文字の位置
     * @param {string} paragraphText - 段落の文字列
     * @param {Object} paragraphSpec - 段落の指定
     * @param {Object} paragraphFormat - 段落の書式
     * @param {Object} context - 再構築の文脈
     * @returns {void}
     */
    function applyLineLeadings(story, startIndex, paragraphText, paragraphSpec, paragraphFormat, context) {
        if (paragraphSpec.lineLeadings.length < 2) return;
        var lineTexts = paragraphText.split("\n");
        var lineStart = startIndex;
        for (var i = 0; i < lineTexts.length; i++) {
            var lineLength = countCharacters(lineTexts[i]);
            var leading = roundTo(paragraphSpec.lineLeadings[i] * context.mapping.scaleY, 2);
            if (lineLength > 0 && Math.abs(leading - paragraphFormat.leading) > 0.05) {
                story.characters.itemByRange(lineStart, lineStart + lineLength - 1).leading = leading;
            }
            lineStart += lineLength + 1;
        }
    }

    /**
     * 段落スタイルを返す（同じ書式なら同じスタイル。スタイルの label に書式のキーを入れて見分ける）
     * @param {Object} format - 段落の書式
     * @param {Object} context - 再構築の文脈
     * @returns {ParagraphStyle} 段落スタイル
     */
    function getParagraphStyle(format, context) {
        var styleKey = "P:" + serializeToSource(format);
        if (context.styleCache[styleKey]) return context.styleCache[styleKey];
        var styleGroup = context.paragraphStyleGroup;
        var existing = findStyleByLabel(styleGroup.paragraphStyles, styleKey);
        if (existing) {
            context.styleCache[styleKey] = existing;
            return existing;
        }
        var styleName = getUniqueName(styleGroup.paragraphStyles, createStyleName(format));
        var paragraphStyle = styleGroup.paragraphStyles.add({ name: styleName, basedOn: context.noParagraphStyle });
        paragraphStyle.label = styleKey;
        applyCharacterProperties(paragraphStyle, format, context);
        paragraphStyle.leading = format.leading;
        paragraphStyle.justification = Justification[format.justification];
        paragraphStyle.leftIndent = format.leftIndent;
        paragraphStyle.rightIndent = format.rightIndent;
        paragraphStyle.firstLineIndent = format.firstLineIndent;
        paragraphStyle.spaceBefore = format.spaceBefore;
        paragraphStyle.spaceAfter = format.spaceAfter;
        paragraphStyle.hyphenation = false;
        if (format.mojikumi) applyMojikumi(paragraphStyle, format.mojikumi);
        if (format.singleLineComposer) {
            /* 段落コンポーザーは段落全体で改行の位置を選び直すので、元の改行に近い単数行コンポーザーにする / the single-line composer keeps the original line breaks */
            try {
                paragraphStyle.composer = app.translateKeyString("$ID/HL Single J");
            } catch (composerError) {}
        }
        /* 行送りをベースラインの間隔にする（和文の段落コンポーザーの既定は仮想ボディの上下で測る）/ measure leading baseline to baseline */
        paragraphStyle.leadingModel = LeadingModel.LEADING_MODEL_ROMAN;
        context.styleCache[styleKey] = paragraphStyle;
        return paragraphStyle;
    }

    /**
     * 文字スタイルを返す（同じ書式なら同じスタイル）
     * @param {Object} format - 文字の書式
     * @param {Object} context - 再構築の文脈
     * @returns {CharacterStyle} 文字スタイル
     */
    function getCharacterStyle(format, context) {
        var styleKey = "C:" + serializeToSource(format);
        if (context.styleCache[styleKey]) return context.styleCache[styleKey];
        var styleGroup = context.characterStyleGroup;
        var existing = findStyleByLabel(styleGroup.characterStyles, styleKey);
        if (existing) {
            context.styleCache[styleKey] = existing;
            return existing;
        }
        var styleName = getUniqueName(styleGroup.characterStyles, createStyleName(format));
        var characterStyle = styleGroup.characterStyles.add({ name: styleName });
        characterStyle.label = styleKey;
        applyCharacterProperties(characterStyle, format, context);
        context.styleCache[styleKey] = characterStyle;
        return characterStyle;
    }

    /**
     * スタイルのコレクションから、label が一致するものを探す
     * @param {Object} styles - スタイルのコレクション
     * @param {string} styleKey - 書式のキー
     * @returns {Object|null} スタイル
     */
    function findStyleByLabel(styles, styleKey) {
        if (styles.length === 0) return null;
        var labels = styles.everyItem().label;
        if (!(labels instanceof Array)) labels = [labels];
        for (var i = 0; i < labels.length; i++) {
            if (labels[i] === styleKey) return styles[i];
        }
        return null;
    }

    /**
     * スタイルの名前（フォント・サイズ・色が分かる名前）
     * @param {Object} format - 書式
     * @returns {string} 名前
     */
    function createStyleName(format) {
        var name = format.fontLabel.replace(/\t/g, " ") + " " + roundTo(format.size, 1) + "pt";
        if (format.justification && format.justification !== "LEFT_ALIGN") name += " " + format.justification.toLowerCase().replace(/_/g, " ");
        return name;
    }

    /**
     * 段落スタイル・文字スタイルに文字の書式を当てる
     * @param {Object} style - スタイル
     * @param {Object} format - 書式
     * @param {Object} context - 再構築の文脈
     * @returns {void}
     */
    function applyCharacterProperties(style, format, context) {
        if (format.fontName) {
            style.appliedFont = format.fontName;
        } else {
            setMissingFont(style, format.fontLabel);
        }
        style.pointSize = format.size;
        style.tracking = format.tracking;
        style.horizontalScale = Math.max(1, Math.min(1000, format.hScale));
        style.verticalScale = Math.max(1, Math.min(1000, format.vScale));
        style.baselineShift = format.baselineShift;
        /* Illustrator で読めなかった値（null）は当てない。アキの -1 は「自動」。文字ツメは Illustrator が 0〜100、InDesign が 0〜1
           Values Illustrator could not read stay unset; an aki of -1 means automatic; tsume is 0-100 in Illustrator and 0-1 in InDesign */
        if (format.kerningMethod) style.kerningMethod = format.kerningMethod;
        if (format.proportionalMetrics !== null) style.otfProportionalMetrics = format.proportionalMetrics;
        if (format.tsume !== null) style.tsume = format.tsume;
        if (format.leadingAki !== null) style.leadingAki = format.leadingAki;
        if (format.trailingAki !== null) style.trailingAki = format.trailingAki;
        var fillInfo = getColorSwatch(format.fill, context);
        style.fillColor = fillInfo.swatch;
        if (fillInfo.tint < 100) style.fillTint = fillInfo.tint;
        if (format.stroke) {
            var strokeInfo = getColorSwatch(format.stroke, context);
            style.strokeColor = strokeInfo.swatch;
            style.strokeWeight = format.strokeWeight;
        } else {
            style.strokeColor = context.noneSwatch;
        }
    }

    /**
     * 見つからないフォントを名前で当てる（InDesign が受け付けなければそのまま）
     * @param {Object} style - スタイル
     * @param {string} fontLabel - フォント名
     * @returns {void}
     */
    function setMissingFont(style, fontLabel) {
        try {
            style.appliedFont = fontLabel;
        } catch (fontError) {
            /* 見つからないフォントは結果に出しているので、既定のフォントのままにする / The missing font is listed in the result; keep the default font */
        }
    }

    /**
     * あふれがなくなるまで、少しずつフレームを広げる（揃えの側は動かさない）
     * @param {TextFrame} frame - テキストフレーム
     * @param {Object} task - テキストの作業
     * @param {Object} context - 再構築の文脈
     * @returns {void}
     */
    function resolveOverflow(frame, task, context) {
        var steps = 0;
        while (frame.overflows && steps < OVERFLOW_MAX_STEPS) {
            var bounds = frame.geometricBounds;
            var width = bounds[3] - bounds[1];
            var height = bounds[2] - bounds[0];
            var widthStep = Math.max(1, width * 0.04);
            var heightStep = Math.max(1, height * 0.08);
            if (task.reflow && steps < OVERFLOW_MAX_STEPS / 2) {
                /* 折り返す段落は、幅を変えると改行の位置が変わるので、まず高さだけ広げる / Reflowed text: grow the height first so line breaks stay */
                frame.geometricBounds = [bounds[0], bounds[1], bounds[2] + heightStep, bounds[3]];
            } else if (task.vertical) {
                frame.geometricBounds = [bounds[0], bounds[1] - widthStep, bounds[2] + heightStep, bounds[3]];
            } else if (task.align === "right") {
                frame.geometricBounds = [bounds[0], bounds[1] - widthStep, bounds[2] + heightStep, bounds[3]];
            } else if (task.align === "center") {
                frame.geometricBounds = [bounds[0], bounds[1] - widthStep / 2, bounds[2] + heightStep, bounds[3] + widthStep / 2];
            } else {
                frame.geometricBounds = [bounds[0], bounds[1], bounds[2] + heightStep, bounds[3] + widthStep];
            }
            steps++;
        }
    }

    /**
     * 最初の行のベースラインと、揃えの側の端を、元の位置に合わせてフレームを動かす
     * @param {TextFrame} frame - テキストフレーム
     * @param {Object} task - テキストの作業
     * @param {Object} mapping - 座標の換算
     * @returns {void}
     */
    function alignFirstLine(frame, task, mapping) {
        if (frame.lines.length === 0) return;
        var firstLine = frame.lines[0];
        var firstBaseline = task.lineBaselines ? task.lineBaselines[0] : task.anchor[1];
        var left = task.firstLineX0 !== undefined ? task.firstLineX0 : (task.x0 !== undefined ? task.x0 : task.bounds[0]);
        var right = task.x1 !== undefined ? task.x1 : task.bounds[2];
        var targetLeft = mapPoint(mapping, [left, firstBaseline]);
        var targetRight = mapPoint(mapping, [right, firstBaseline]);
        var deltaY = targetLeft[1] - firstLine.baseline;
        var deltaX;
        var lineEnd = getVisibleLineEnd(firstLine);
        if (task.align === "right") deltaX = targetRight[0] - lineEnd;
        else if (task.align === "center") deltaX = (targetLeft[0] + targetRight[0]) / 2 - (firstLine.horizontalOffset + lineEnd) / 2;
        else deltaX = targetLeft[0] - firstLine.horizontalOffset;
        if (Math.abs(deltaX) > 0.001 || Math.abs(deltaY) > 0.001) frame.move(undefined, [deltaX, deltaY]);
    }

    /**
     * 行の右端を返す。行末の強制改行・改行・スペースは含めない
     * @param {Line} line - 行
     * @returns {number} 右端の x
     */
    function getVisibleLineEnd(line) {
        var characters = line.characters;
        for (var i = characters.length - 1; i >= 0; i--) {
            var character = characters[i];
            var contents = character.contents;
            if (contents === SpecialCharacters.FORCED_LINE_BREAK || contents === "\n" || contents === "\r" || contents === " " || contents === "\u3000") continue;
            return character.endHorizontalOffset;
        }
        return line.endHorizontalOffset;
    }

    /**
     * 回転したテキストを、最初の行の始点（Illustrator のアンカー）を中心に回す
     * @param {TextFrame} frame - テキストフレーム
     * @param {Object} task - テキストの作業
     * @param {Object} mapping - 座標の換算
     * @returns {void}
     */
    function rotateAroundAnchor(frame, task, mapping) {
        var anchor = mapPoint(mapping, task.anchor);
        if (frame.lines.length > 0) {
            var firstLine = frame.lines[0];
            frame.move(undefined, [anchor[0] - firstLine.horizontalOffset, anchor[1] - firstLine.baseline]);
        }
        var bounds = frame.geometricBounds;
        var offsetX = anchor[0] - bounds[1];
        var offsetY = anchor[1] - bounds[0];
        var radians = task.angle * Math.PI / 180;
        frame.transform(CoordinateSpaces.PASTEBOARD_COORDINATES, AnchorPoint.TOP_LEFT_ANCHOR, app.transformationMatrices.add({ counterclockwiseRotationAngle: task.angle }));
        /* 左上を中心に回したあと、アンカーが元の位置に来るように動かす（y は下向き）/ After rotating about the top-left, move the anchor back (y down) */
        var rotatedX = offsetX * Math.cos(radians) + offsetY * Math.sin(radians);
        var rotatedY = -offsetX * Math.sin(radians) + offsetY * Math.cos(radians);
        frame.move(undefined, [offsetX - rotatedX, offsetY - rotatedY]);
    }

    // =========================================
    // フォント / Fonts
    // =========================================

    /**
     * Illustrator のフォントを InDesign で使えるフォントに対応づける。対応はファイルに控えて次回に使う
     * @param {Object} report - 結果
     * @returns {{resolve: Function, save: Function}} 対応づける関数と、控えを書く関数
     */
    function createFontResolver(report) {
        var cacheFile = new File(Folder.userData.fsName + "/" + SCRIPT_NAME + "/font-map.txt");
        var fontCount = app.fonts.length;
        var cache = { fontCount: fontCount, map: {} };
        if (cacheFile.exists) {
            var cachedText = readTextFile(cacheFile);
            var cachedValue = null;
            try {
                cachedValue = cachedText ? eval("(" + cachedText + ")") : null;
            } catch (parseError) {
                cachedValue = null;
            }
            if (cachedValue && cachedValue.fontCount === fontCount && cachedValue.map) cache = cachedValue;
        }
        var isDirty = false;
        var fontIndex = null;
        var resolved = {};
        var missingNames = {};

        function addIndexEntry(indexTable, key, fontName, isPreferred) {
            if (!indexTable[key]) indexTable[key] = [];
            if (isPreferred) indexTable[key].unshift(fontName);
            else indexTable[key].push(fontName);
        }

        function buildIndex() {
            fontIndex = { byPostscript: {}, byNormalized: {} };
            var allFonts = app.fonts.everyItem();
            var names = allFonts.name;
            /* 一部のフォントで読めないプロパティがあり、everyItem() がまとめて失敗することがある / everyItem() fails as a whole when one font lacks a property */
            var postscriptNames = readEveryFontProperty(allFonts, "postscriptName");
            var statuses = readEveryFontProperty(allFonts, "status");
            for (var i = 0; i < names.length; i++) {
                if (statuses && !isSameEnum(statuses[i], FontStatus.INSTALLED)) continue;
                var nameParts = String(names[i]).split("\t");
                var family = nameParts[0];
                var style = nameParts[1] || "";
                if (postscriptNames && postscriptNames[i]) addIndexEntry(fontIndex.byPostscript, String(postscriptNames[i]).toLowerCase(), names[i], false);
                addIndexEntry(fontIndex.byNormalized, normalizeFontName(family + style), names[i], false);
                addIndexEntry(fontIndex.byNormalized, "family:" + normalizeFontName(family), names[i], /^(regular|w3|r|book|medium|normal|roman)$/i.test(style));
            }
        }

        function pickInstalled(candidates) {
            if (!candidates) return "";
            for (var i = 0; i < candidates.length; i++) {
                if (isInstalledFont(candidates[i])) return candidates[i];
            }
            return "";
        }

        function searchFont(postscriptName, family, style) {
            if (!fontIndex) buildIndex();
            var found = pickInstalled(fontIndex.byPostscript[postscriptName.toLowerCase()]);
            if (found) return found;
            var keys = [normalizeFontName(postscriptName), normalizeFontName(family + style), normalizeFontName(postscriptName + "Regular")];
            for (var i = 0; i < keys.length; i++) {
                found = pickInstalled(fontIndex.byNormalized[keys[i]]);
                if (found) return found;
            }
            /* ファミリー名がローカライズされているフォント（游ゴシック体 など）は、英語の名前で直接引く
               Fonts with a localized family name are looked up directly by their English name */
            var postscriptBase = postscriptName.replace(/-[^-]*$/, "");
            var postscriptSuffix = postscriptName.indexOf("-") > 0 ? postscriptName.replace(/^.*-/, "") : "";
            var directNames = [family + "\t" + style, postscriptBase + "\t" + style, postscriptBase + "\t" + postscriptSuffix];
            if (!style || /^(regular|normal|roman|book)$/i.test(style)) {
                directNames.push(postscriptBase + "\tRegular", postscriptBase + "\tMedium", postscriptBase + "\tW3", postscriptBase + "\tR");
            }
            for (var d = 0; d < directNames.length; d++) {
                if (isInstalledFont(directNames[d])) return app.fonts.itemByName(directNames[d]).name;
            }
            /* 同じファミリーの標準のウエイト（Regular など）/ the regular weight of the same family */
            if (!style || /^(regular|normal|roman|book|medium)$/i.test(style)) {
                var familyKeys = [normalizeFontName(family || postscriptName), normalizeFontName(postscriptBase)];
                for (var k = 0; k < familyKeys.length; k++) {
                    found = pickInstalled(fontIndex.byNormalized["family:" + familyKeys[k]]);
                    if (found) return found;
                }
            }
            return "";
        }

        return {
            resolve: function (sourceFont) {
                var postscriptName = stripSubsetPrefix(sourceFont.name || "");
                var family = stripCMapSuffix(stripSubsetPrefix(sourceFont.family || ""));
                var style = stripCMapSuffix(sourceFont.style || "");
                var key = postscriptName + "|" + family + "|" + style;
                if (resolved[key]) return resolved[key];
                var fontName = "";
                if (cache.map.hasOwnProperty(key)) {
                    fontName = cache.map[key];
                    if (fontName && !isInstalledFont(fontName)) fontName = "";
                } else {
                    fontName = searchFont(postscriptName, family, style);
                    cache.map[key] = fontName;
                    isDirty = true;
                }
                var label = fontName ? fontName.replace("\t", " ") : (family && style ? family + "\t" + style : postscriptName);
                if (!fontName && !missingNames[postscriptName]) {
                    missingNames[postscriptName] = true;
                    report.missingFonts.push(postscriptName);
                }
                resolved[key] = { fontName: fontName, label: label };
                return resolved[key];
            },
            save: function () {
                if (!isDirty) return;
                writeTextFile(cacheFile, serializeToSource(cache));
            }
        };
    }

    /**
     * everyItem() でフォントのプロパティをまとめて読む。読めなければ null
     * @param {Object} allFonts - app.fonts.everyItem()
     * @param {string} propertyName - プロパティ名
     * @returns {Array|null} 値の配列
     */
    function readEveryFontProperty(allFonts, propertyName) {
        var values = null;
        try {
            values = allFonts[propertyName];
        } catch (readError) {
            values = null;
        }
        return values;
    }

    /**
     * フォントがインストールされていて使えるか
     * @param {string} fontName - 「ファミリー\tスタイル」
     * @returns {boolean} 使えれば true
     */
    function isInstalledFont(fontName) {
        var font = app.fonts.itemByName(fontName);
        if (!font.isValid) return false;
        var status = null;
        try {
            status = font.status;
        } catch (statusError) {
            status = null;
        }
        return status === null || isSameEnum(status, FontStatus.INSTALLED);
    }

    /**
     * フォント名の先頭のサブセットの印（「ABCDEF+」）を外す
     * @param {string} fontName - フォント名
     * @returns {string} 外した名前
     */
    function stripSubsetPrefix(fontName) {
        return fontName.replace(/^[A-Z]{6}\+/, "");
    }

    /**
     * フォントのファミリー名・スタイル名の末尾の CMap の名前（「-83pv-RKSJ-H」など）を外す
     * （PDF を開いて保存した AI ファイルでは、ファミリー名・スタイル名に付いていることがある）
     * @param {string} fontName - ファミリー名・スタイル名
     * @returns {string} 外した名前
     */
    function stripCMapSuffix(fontName) {
        return fontName.replace(/[\s\-]*(?:[0-9]+(?:pv|ms)-RKSJ|Ext-RKSJ|Add-RKSJ|Uni[A-Za-z0-9]+-UTF(?:8|16|32)|Identity|EUC)-[HV]$/, "");
    }

    /**
     * フォント名を比べやすい形にする（小文字、空白・ハイフン・下線を除く）
     * @param {string} fontName - フォント名
     * @returns {string} 比べる形
     */
    function normalizeFontName(fontName) {
        return String(fontName).toLowerCase().replace(/[\s\-_]/g, "");
    }

    // =========================================
    // 仕上げ / Finishing
    // =========================================

    /**
     * 作ったオブジェクトを元の重なり順で配置フレームの前に置き、グループ化・選択し、元のフレームを扱う
     * @param {Object} context - 再構築の文脈
     * @param {Object} target - 対象
     * @param {Object} options - オプション
     * @param {Object} report - 結果
     * @returns {void}
     */
    function finishCreatedItems(context, target, options, report) {
        var createdItems = context.created;
        for (var name in context.spotToProcess) {
            if (context.spotToProcess.hasOwnProperty(name)) report.spotToProcess.push(name);
        }
        if (createdItems.length === 0) return;
        var resultItem = null;
        if (options.groupResult && createdItems.length > 1) {
            resultItem = context.spread.groups.add(createdItems, context.layer);
            moveInFrontOf(resultItem, target.frame);
        } else {
            for (var i = createdItems.length - 1; i >= 0; i--) moveInFrontOf(createdItems[i], target.frame);
        }

        if (options.originalFrame === "hide") {
            var hiddenLayer = target.doc.layers.itemByName(ORIGINAL_LAYER_NAME);
            if (!hiddenLayer.isValid) hiddenLayer = target.doc.layers.add({ name: ORIGINAL_LAYER_NAME });
            hiddenLayer.visible = true;
            hiddenLayer.locked = false;
            target.frame.itemLayer = hiddenLayer;
            hiddenLayer.visible = false;
            report.originalAction = "hide";
        } else if (options.originalFrame === "remove") {
            target.frame.remove();
            report.originalAction = "remove";
        }
        app.select(resultItem ? resultItem : createdItems);
    }

    /**
     * オブジェクトを、元のフレームのすぐ前面に置く
     * @param {PageItem} pageItem - オブジェクト
     * @param {PageItem} referenceFrame - 元のフレーム
     * @returns {void}
     */
    function moveInFrontOf(pageItem, referenceFrame) {
        if (referenceFrame.parent.toSpecifier() !== pageItem.parent.toSpecifier()) return;
        pageItem.bringToFront(referenceFrame);
    }

    // =========================================
    // 結果 / Result
    // =========================================

    /**
     * 結果をためるオブジェクトを作る
     * @param {Object} target - 対象
     * @returns {Object} 結果
     */
    function createReport(target) {
        return {
            fileName: target.fileName,
            sourceKind: target.sourceKind,
            pageNumber: target.pageNumber,
            counts: {
                paths: 0, images: 0, texts: 0, rasterized: 0, originalImages: 0, psdImages: 0, pngImages: 0, emptyPaths: 0, fillNoneTexts: 0, blankTexts: 0, hidden: 0,
                skippedLayers: 0, symbols: 0, appearance: 0, shadows: 0, splitAppearance: 0, cornerOptions: 0, rgbToCmyk: 0, nearBlackToK100: 0,
                overflow: 0, errors: 0, textSources: 0, textResults: 0,
                reread: 0, rereadFailed: 0, garbledOnWindows: 0, kangxi: 0, restoredGlyphs: 0, glyphPaths: 0
            },
            firstError: "",
            missingFonts: [],
            spotToProcess: [],
            mojikumiFallbacks: [],
            mojikumiCreated: [],
            rasterReasons: {},
            pngReasons: {},
            positionMode: "",
            positionOffset: 0,
            imageFolder: "",
            inkLimit: 0,
            originalAction: "keep"
        };
    }

    /**
     * 結果の文章を作る
     * @param {Object} report - 結果
     * @returns {string} 文章
     */
    function composeReportText(report) {
        var counts = report.counts;
        var lines = [];
        var isAi = report.sourceKind === "ai";
        lines.push(getLabel(isAi ? "report.headingAi" : "report.heading", { name: report.fileName, page: report.pageNumber }));
        lines.push("");
        lines.push("■ " + getLabel("report.created"));
        lines.push(labelValueText("report.paths", counts.paths));
        lines.push(labelValueText("report.images", counts.images));
        if (counts.originalImages > 0) lines.push("  " + labelValueText("report.originalImages", counts.originalImages));
        if (counts.pngImages > 0) lines.push("  " + labelValueText("report.pngImages", counts.pngImages) + composeReasons(report.pngReasons, "report.pngReasons"));
        if (counts.rasterized > 0) lines.push("  " + labelValueText("report.rasterized", counts.rasterized) + composeReasons(report.rasterReasons, "report.rasterReasons"));
        lines.push(labelValueText("report.texts", counts.texts));
        if (counts.textSources > 0) lines.push(getLabel("report.merged", { from: counts.textSources, to: counts.textResults }));

        var skipped = [];
        if (counts.emptyPaths > 0) skipped.push(labelValueText("report.emptyPaths", counts.emptyPaths));
        if (counts.fillNoneTexts > 0) skipped.push(labelValueText("report.fillNoneTexts", counts.fillNoneTexts));
        if (counts.blankTexts > 0) skipped.push(labelValueText("report.blankTexts", counts.blankTexts));
        if (counts.hidden > 0) skipped.push(labelValueText("report.hiddenItems", counts.hidden));
        if (counts.skippedLayers > 0) skipped.push(labelValueText("report.skippedLayers", counts.skippedLayers));
        if (counts.overflow > 0) skipped.push(labelValueText("report.overflow", counts.overflow));
        if (counts.errors > 0) {
            skipped.push(labelValueText("report.errors", counts.errors));
            if (report.firstError) skipped.push("  " + labelValueText("report.firstError", report.firstError));
        }
        if (skipped.length > 0) {
            lines.push("");
            lines.push("■ " + getLabel("report.notCreated"));
            for (var s = 0; s < skipped.length; s++) lines.push(skipped[s]);
        }

        if (report.missingFonts.length > 0) {
            lines.push("");
            lines.push("■ " + getLabel("report.missingFonts"));
            for (var f = 0; f < report.missingFonts.length; f++) lines.push("- " + report.missingFonts[f]);
        }

        lines.push("");
        lines.push("■ " + getLabel("report.notices"));
        if (report.positionMode === "content") lines.push("- " + getLabel("report.positionContent"));
        else if (report.positionMode === "center") lines.push("- " + getLabel("report.positionCenter"));
        else if (report.positionMode === "none") lines.push("- " + getLabel("report.positionNone", { size: report.positionOffset }));
        else lines.push("- " + getLabel(isAi ? "report.positionExactAi" : "report.positionExact"));
        if (counts.symbols > 0) lines.push("- " + getLabel("report.symbols", { count: counts.symbols }));
        if (counts.shadows > 0) lines.push("- " + getLabel("report.shadows", { count: counts.shadows }));
        if (counts.cornerOptions > 0) lines.push("- " + getLabel("report.cornerOptions", { count: counts.cornerOptions }));
        if (counts.splitAppearance > 0) lines.push("- " + getLabel("report.splitAppearance", { count: counts.splitAppearance }));
        if (counts.appearance > 0) lines.push("- " + getLabel("report.appearance", { count: counts.appearance }));
        if (counts.reread > 0) lines.push("- " + getLabel("report.reread", { count: counts.reread }));
        if (counts.restoredGlyphs > 0) lines.push("- " + getLabel("report.restoredGlyphs", { count: counts.restoredGlyphs, paths: counts.glyphPaths }));
        if (counts.rereadFailed > 0) lines.push("- " + getLabel("report.rereadFailed", { count: counts.rereadFailed }));
        if (counts.garbledOnWindows > 0) lines.push("- " + getLabel("report.garbledWindows", { count: counts.garbledOnWindows }));
        if (counts.kangxi > 0) lines.push("- " + getLabel("report.kangxi", { count: counts.kangxi }));
        if (report.mojikumiCreated.length > 0) lines.push("- " + getLabel("report.mojikumiCreated", { names: report.mojikumiCreated.join(getCurrentLang() === "ja" ? "、" : ", ") }));
        if (report.mojikumiFallbacks.length > 0) {
            var quotedNames = [];
            for (var m = 0; m < report.mojikumiFallbacks.length; m++) {
                quotedNames.push(getCurrentLang() === "ja" ? "「" + report.mojikumiFallbacks[m] + "」" : report.mojikumiFallbacks[m]);
            }
            lines.push("- " + getLabel("report.mojikumiFallback", { names: quotedNames.join(getCurrentLang() === "ja" ? "" : ", ") }));
        }
        if (report.spotToProcess.length > 0) lines.push("- " + getLabel("report.spotToProcess", { names: report.spotToProcess.join(", ") }));
        if (counts.rgbToCmyk > 0) lines.push("- " + getLabel("report.rgbToCmyk", { count: counts.rgbToCmyk, limit: report.inkLimit }));
        if (counts.nearBlackToK100 > 0) lines.push("- " + getLabel("report.nearBlackToK100", { count: counts.nearBlackToK100 }));
        if (report.originalAction === "hide") lines.push("- " + getLabel("report.originalHidden", { name: ORIGINAL_LAYER_NAME }));
        else if (report.originalAction === "remove") lines.push("- " + getLabel("report.originalRemoved"));
        if (counts.images > counts.originalImages) lines.push("- " + getLabel("report.imageFolder", { path: report.imageFolder }));

        lines.push("");
        lines.push("■ " + getLabel("report.checklist"));
        lines.push("□ " + getLabel("report.checkPosition"));
        if (report.missingFonts.length > 0) lines.push("□ " + getLabel("report.checkFonts"));
        if (counts.rasterized > 0) lines.push("□ " + getLabel("report.checkImages"));
        lines.push("□ " + getLabel("report.checkEffects"));
        if (counts.appearance > 0) lines.push("□ " + getLabel("report.checkAppearance"));
        if (counts.psdImages > 0) lines.push("□ " + getLabel("report.checkPsdLayers"));
        lines.push("□ " + getLabel(counts.images > counts.originalImages ? "report.checkColorsPng" : "report.checkColors"));
        return lines.join("\n");
    }

    /**
     * 理由の内訳を「（パス上文字 1、シンボル 2）」の形にする
     * @param {Object} reasonCounts - 理由 → 数
     * @param {string} labelGroupPath - 理由の文言の LABELS のパス（"report.rasterReasons" など）
     * @returns {string} 内訳（なければ空文字）
     */
    function composeReasons(reasonCounts, labelGroupPath) {
        var parts = [];
        for (var reason in reasonCounts) {
            if (!reasonCounts.hasOwnProperty(reason)) continue;
            var reasonLabel = getLabel(labelGroupPath + "." + reason);
            parts.push(reasonLabel + " " + reasonCounts[reason]);
        }
        if (parts.length === 0) return "";
        return getCurrentLang() === "ja" ? "（" + parts.join("、") + "）" : " (" + parts.join(", ") + ")";
    }

    /**
     * 結果のダイアログボックスを出す
     * @param {Object} report - 結果
     * @returns {void}
     */
    function showReport(report) {
        var reportText = composeReportText(report);
        var reportDialog = new Window("dialog", getLabel("dialog.resultTitle"));
        setupWindow(reportDialog);
        var reportField = reportDialog.add("edittext", undefined, reportText, { multiline: true, readonly: true, scrolling: true });
        reportField.preferredSize = REPORT_SIZE;
        var buttonRow = addButtonRow(reportDialog);
        buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);
        reportDialog.show();
    }

    // =========================================
    // ファイル / Files
    // =========================================

    /**
     * テキストファイルを UTF-8 で書く
     * @param {File} targetFile - ファイル
     * @param {string} text - 中身
     * @returns {void}
     */
    function writeTextFile(targetFile, text) {
        targetFile.encoding = "UTF-8";
        targetFile.lineFeed = "Unix";
        targetFile.open("w");
        targetFile.write(text);
        targetFile.close();
    }

    /**
     * テキストファイルを UTF-8 で読む
     * @param {File} sourceFile - ファイル
     * @returns {string} 中身（読めなければ空文字）
     */
    function readTextFile(sourceFile) {
        sourceFile.encoding = "UTF-8";
        if (!sourceFile.open("r")) return "";
        var text = sourceFile.read();
        sourceFile.close();
        return text;
    }

    main();

})();
