# Convert a Placed PDF or AI File to Objects

[![Direct](https://img.shields.io/badge/Direct%20Link-IdConvertPlacedPdfToObjects.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/misc/IdConvertPlacedPdfToObjects.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdConvertPlacedPdfToObjects.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Reads one page of a linked PDF, or one artboard of a linked AI (Illustrator) file, in Illustrator and replaces it in InDesign with paths, images and editable text, keeping the placed position and appearance. Word and PowerPoint documents can be converted too: export them to PDF and place the PDF.

### Features

- **Paths**: fill, stroke, colors (CMYK, RGB, grayscale, spot), compound paths and blending modes
  - Linear and radial gradients are rebuilt as gradient swatches
  - Fills that cannot be rebuilt, such as patterns and freeform gradients, are placed as images
  - Rounded rectangles (horizontal and vertical sides with circular-arc corners) become InDesign rectangles with rounded corner options. This includes corners with different radii, a mix of rounded and square corners, and clipping mask shapes
- **RGB to CMYK**: RGB colors of paths, text, gradients and drop shadows become CMYK swatches
  - Converted with InDesign's color settings (the document profiles), with values rounded to 5% steps
  - Black (R=0 G=0 B=0), the RGB look of K100 (R=35 G=24 B=21, #231815) and colors that convert to near black become K100
  - Colors over the total ink limit are brought within it by replacing the gray part of CMY with K
- **Images**: images in the placed file are exported as PNG files and placed as links, with their clipping mask shapes
  - Images linked in an AI file (JPEG, TIFF, PSD, PNG, GIF, BMP and so on) are not exported; the original image files are placed as links, with the same position and size as in Illustrator
  - Embedded images, missing links, rotated, sheared or flipped images, and placed PDF, AI, EPS, SVG and similar files become PNG files. The result shows how many, by reason
- **Text**: rebuilt as editable text frames
  - Font, size, tracking, leading, color, horizontal and vertical scale, alignment, indents, space before and after, and rotation
  - Kerning method (Metrics, Optical, Japanese fixed-width or none) and manual kerning values, proportional metrics, tsume, and aki before and after characters
  - Mojikumi sets become the InDesign set that places the characters the same way (none, line-end half-width, line-end uke full/half-width, or full-width punctuation)
  - YakumonoHankaku and TsumeGumi, which InDesign does not have, are reproduced by creating matching sets (YakumonoHankaku (Illustrator), TsumeGumi (Illustrator)) in the document
  - Custom sets are used when the InDesign document has one with the same name
  - Paragraph and character styles are created and applied
- **Merging split text**: text in PDFs is often split into lines, words or single characters; it is joined into lines and paragraphs
  - Left-aligned body text is split into paragraphs at first-line indents (0 to 3 characters), and the indent becomes the paragraph's first-line indent
  - A line that reaches the right edge runs on into the next line without a break, so InDesign rewraps it. A line that stops short of the right edge ends with a forced line break
  - Text made only of spaces (such as the spaces at the ends of lines in Word PDFs) does not become a text frame. Spaces inside a line are kept
- **AI files**: AI files saved with Create PDF Compatible File turned on are opened as Illustrator documents and converted
  - The page (artboard) placed in InDesign is converted. Objects that extend past the artboard are clipped to the artboard
  - Symbols are broken apart and rebuilt as paths and other objects
  - Drop shadows become InDesign drop shadows (offset, blur, opacity, blending mode and color). A drop shadow on a group is applied to a group in InDesign too
  - Other effects, multiple fills and strokes, and brushes are expanded and rebuilt as paths. Blurred effects become images. When a drop shadow is applied last, the expanded objects get an InDesign drop shadow
  - The Round Corners effect becomes InDesign corner options (rounded). On paths with curves and on groups, it is expanded and rebuilt as paths
  - Threaded area type is rebuilt as linked text frames
  - Type on a path, graphs, blends, gradient meshes and the like are placed as images
  - Hidden and non-printing layers (including template layers) and hidden objects are not converted. Locked objects are converted
- **PDFs exported from PowerPoint and similar apps**
  - Re-reading garbled text (macOS): text that Illustrator shows as symbols such as "!"#$" is re-read from the PDF's text information
  - Unfilled overprinted copies (used to imitate bold) are removed
  - Kangxi radicals (such as ⼿ and ⽤) are replaced with regular kanji (手, 用)
- **Turning outlined characters back into text (macOS)**: characters that Illustrator turns into outlines (paths), such as the half-width digits and Latin letters in PDFs exported from Word, are re-read from the PDF's text information (PDFKit), turned back into text and joined with the text on the same line
  - The font, size and baseline follow the text on the same line; the color comes from the path's fill
  - So that icons, symbols, rules and other shapes are never removed, a path counts as a character only when all of these hold
    - It has a plain fill and no stroke (a stroke-only copy of the same shape, used to fake bold, is removed too)
    - The PDF has a character at that position, and the path fits inside that character's box
    - Illustrator has no text at that position
    - Illustrator has text on the same line
- **Positioning**: the position is corrected even when the placed box differs from the page size, for example when the PDF is cropped to the bounding box. The scale of the placed graphic is kept
- Shows the number of created objects, missing fonts and points to check when done

### Usage

1. In InDesign, select one frame that holds a PDF or AI file placed as a link
2. Run the script, choose the options and click Convert
3. Illustrator opens the file and InDesign rebuilds it (this can take a few minutes). The document is closed without saving, so the original file does not change
4. In the result dialog box, check the missing fonts and the points to check

### Options

- **Text**
  - Merge into paragraphs (default): joins nearby text on the same line, then gathers stacked lines into one text frame. Left-aligned body text is split into paragraphs at indented lines
  - Merge into lines: joins nearby text on the same line only
  - Do not merge: keeps the text split as it is in the placed file
  - Keep gaps as spaces (on by default): when joining text on the same line, inserts full-width or regular spaces matching each original gap; when off, the text is closed up. Not available with Do not merge
  - Text is joined up to 2 × the font size on a line and 1.5 × the leading between lines
- **Fills**
  - Gradients: Keep (default) or Rasterize. Keep rebuilds linear and radial gradients with gradient swatches
  - Image resolution: 150, 300 (default) or 600 ppi, for rasterized objects and for the images exported from the placed file
- **Color**
  - Convert RGB to CMYK (on by default): when off, the swatches are created in RGB
  - Total ink limit: 250 (default), 300 or 350%. Used only when Convert RGB to CMYK is on
- **Original Placement**
  - Hide (default), Keep or Delete. Hide moves the frame to the hidden layer "元データ_PdfToIndd"
  - Group the converted objects (on by default)

### Notes

- Illustrator is required. The Illustrator of the same generation as InDesign is used first.
- PDFs and AI files placed as links are supported. Embedded files and EPS files are not. Password-protected PDFs are not supported either.
- AI files must be saved with Create PDF Compatible File turned on. For other AI files, the script tells you why and stops.
- Effects and multiple fills and strokes in AI files are found by reading the appearance of each object. To read it, a copy of the AI file is saved in the working folder and deleted at the end (the original file is not changed).
- Text, and groups that contain text, are not expanded so that the text stays editable. Effects other than drop shadows are not reproduced on them, and the result shows how many there are. Objects that cannot be expanded are rebuilt with the basic fill and stroke and counted too.
- Drop shadows colored by Darkness become InDesign drop shadows only for CMYK and grayscale objects. In RGB documents and on gradient fills the color cannot be matched, so the object is expanded and the shadow becomes an image.
- The drop shadow blur is reproduced with the InDesign size (twice the blur). The softness is nearly the same but not identical.
- Type on a path in AI files becomes an image, not editable text.
- Template layers in AI files are skipped as non-printing layers. Layer visibility changed in InDesign's Object Layer Options is not reflected.
- Re-reading garbled text works on macOS only. On Windows, the result tells you when some text looks garbled.
- Turning outlined characters back into text works on macOS only. On Windows they stay as paths, as before.
- Characters with no Illustrator text on the same line (such as a line of digits only) stay as outlines. Restored characters take the font of the text on the same line, so the font differs from the original.
- The following are not reproduced:
  - Opacity and opacity masks
  - Clipping of the part of a text frame that extends past the artboard
  - Rotation and shear of the placed frame
  - The start offset of dashed lines
- Rotated text is not merged.
- Custom mojikumi sets not in the InDesign document become the line-end half-width set and are listed in the result. Optical kerning and tsume are computed differently in Illustrator and InDesign, so characters may shift slightly from the original.
- Paragraphs whose lines run on are wrapped with InDesign's Adobe Japanese Single-line Composer. When fonts are substituted, the line breaks may differ from the original.
- In text whose paragraphs have no first-line indent, a paragraph whose last line reaches the right edge runs on into the next paragraph.
- Text made only of spaces is not created; the count appears under Not created in the result (also with Do not merge).
- When Illustrator reads vertical text in a PDF as single horizontal characters, the result is a paragraph with a line break after each character instead of a vertical story. It looks the same as the original.
- Elliptical radial gradients are approximated with circular ones.
- Only images whose original file is found and that are not rotated, sheared or flipped are placed from the original file.
- When a PSD is placed from the original file, InDesign shows its default layers. Layer visibility can differ from the placement in Illustrator, so compare with the original.
- Images exported as PNG and rasterized objects become RGB. They are saved in the `IdConvertPlacedPdfToObjects` folder in `Folder.userData` (~/Library/Application Support on Mac), in a separate folder for each run.
- Only the RGB colors this script creates are converted to CMYK. RGB swatches already in the document, CMYK colors in the placed file and Lab colors are not changed.
- When a PDF mixes RGB and CMYK, Illustrator converts the RGB colors to CMYK on opening. The script cannot tell which colors were RGB, so the 5% steps and the ink limit are not applied; only four-color near blacks (with fractional values) and the converted #231815 become K100. The latter is recognized only when Illustrator and InDesign use the same color settings.
- Spot colors are used only when a swatch with the same name exists in the document. Otherwise they become process colors.
- Font name matches are saved to `font-map.txt` in the same folder and reused next time.

### Script info

| Item | Details |
| --- | --- |
| File | `jsx/misc/IdConvertPlacedPdfToObjects.jsx` |
| Version | v1.6.0 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-12-12 |
| Last updated | 2026-12-16 |

### Update History

- v1.6.1 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.6.0 (2026-12-16) RGB colors are converted to CMYK swatches (5% steps, black as K100, total ink limit chosen from 250, 300 or 350%). Turn off Convert RGB to CMYK to keep RGB
- v1.5.0 (2026-12-13) Rounded rectangles are rebuilt as InDesign rectangles with corner options. The Round Corners effect becomes corner options. Effects that do not extend the appearance and multiple fills and strokes are found too
- v1.4.0 (2026-12-13) Drop shadows in AI files become InDesign drop shadows, and other effects and brushes are expanded and rebuilt as paths. Threaded text is rebuilt with its frames linked
- v1.3.2 (2026-12-13) The YakumonoHankaku and TsumeGumi mojikumi sets are reproduced by creating matching sets in the document
- v1.3.1 (2026-12-13) Kerning method (Metrics, Optical, Japanese fixed-width or none) and manual kerning values, proportional metrics, tsume, aki before and after characters, and mojikumi sets are carried over from Illustrator
- v1.3.0 (2026-12-13) Characters that Illustrator turns into outlines (such as the half-width digits and Latin letters in PDFs exported from Word) are re-read with PDFKit and turned back into text (macOS)
- v1.2.0 (2026-12-12) Images linked in an AI file are placed from the original image files instead of being exported as PNG. Body text in PDFs exported from Word no longer splits into separate frames at first-line indents and short last lines; it is gathered into paragraphs, and lines that reach the right edge are rewrapped by InDesign. Text made only of spaces no longer becomes a text frame
- v1.1.2 (2026-12-12) Renamed the option "Insert spaces where text is joined" to "Keep gaps as spaces"
- v1.1.1 (2026-12-12) Paths under a clipping mask that does not cut them are now created as they are, not inside a frame
- v1.1.0 (2026-12-12): Supports AI files that contain PDF content. The options dialog box was rebuilt into three panels, Text, Fills and Original Placement (fixed joining gaps; resolution chosen from 150, 300 or 600 ppi)
- v1.0.0 (2026-12-12): Initial release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
