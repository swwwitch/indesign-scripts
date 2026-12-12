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
- **Images**: images in the placed file are exported as PNG files and placed as links, with their clipping mask shapes
- **Text**: rebuilt as editable text frames
  - Font, size, tracking, leading, color, horizontal and vertical scale, alignment, indents, space before and after, and rotation
  - Paragraph and character styles are created and applied
- **Merging split text**: text in PDFs is often split into lines, words or single characters; it is joined into lines and paragraphs
- **AI files**: AI files saved with Create PDF Compatible File turned on are opened as Illustrator documents and converted
  - The page (artboard) placed in InDesign is converted. Objects that extend past the artboard are clipped to the artboard
  - Symbols are broken apart and rebuilt as paths and other objects
  - Type on a path, graphs, blends, gradient meshes and the like are placed as images
  - Hidden and non-printing layers (including template layers) and hidden objects are not converted. Locked objects are converted
- **PDFs exported from PowerPoint and similar apps**
  - Re-reading garbled text (macOS): text that Illustrator shows as symbols such as "!"#$" is re-read from the PDF's text information
  - Unfilled overprinted copies (used to imitate bold) are removed
  - Kangxi radicals (such as ⼿ and ⽤) are replaced with regular kanji (手, 用)
- **Positioning**: the position is corrected even when the placed box differs from the page size, for example when the PDF is cropped to the bounding box. The scale of the placed graphic is kept
- Shows the number of created objects, missing fonts and points to check when done

### Usage

1. In InDesign, select one frame that holds a PDF or AI file placed as a link
2. Run the script, choose the options and click Convert
3. Illustrator opens the file and InDesign rebuilds it (this can take a few minutes). The document is closed without saving, so the original file does not change
4. In the result dialog box, check the missing fonts and the points to check

### Options

- **Text**
  - Merge into paragraphs (default): joins nearby text on the same line, then gathers stacked lines into one paragraph
  - Merge into lines: joins nearby text on the same line only
  - Do not merge: keeps the text split as it is in the placed file
  - Keep gaps as spaces (on by default): when joining text on the same line, inserts full-width or regular spaces matching each original gap; when off, the text is closed up. Not available with Do not merge
  - Text is joined up to 2 × the font size on a line and 1.5 × the leading between lines
- **Fills**
  - Gradients: Keep (default) or Rasterize. Keep rebuilds linear and radial gradients with gradient swatches
  - Image resolution: 150, 300 (default) or 600 ppi, for rasterized objects and for the images exported from the placed file
- **Original Placement**
  - Hide (default), Keep or Delete. Hide moves the frame to the hidden layer "元データ_PdfToIndd"
  - Group the converted objects (on by default)

### Notes

- Illustrator is required. The Illustrator of the same generation as InDesign is used first.
- PDFs and AI files placed as links are supported. Embedded files and EPS files are not. Password-protected PDFs are not supported either.
- AI files must be saved with Create PDF Compatible File turned on. For other AI files, the script tells you why and stops.
- Effects (such as drop shadows and blurs), multiple fills and strokes, and brushes in AI files are not reproduced. Objects are rebuilt with the basic fill and stroke, and the result shows how many objects seem to have effects or brushes.
- Type on a path in AI files becomes an image, not editable text.
- Template layers in AI files are skipped as non-printing layers. Layer visibility changed in InDesign's Object Layer Options is not reflected.
- Re-reading garbled text works on macOS only. On Windows, the result tells you when some text looks garbled.
- The following are not reproduced:
  - Opacity, effects (such as drop shadows) and opacity masks
  - Clipping of the part of a text frame that extends past the artboard
  - Rotation and shear of the placed frame
  - The start offset of dashed lines
- Rotated text is not merged.
- When Illustrator reads vertical text in a PDF as single horizontal characters, the result is a paragraph with a line break after each character instead of a vertical story. It looks the same as the original.
- Elliptical radial gradients are approximated with circular ones.
- Embedded images and rasterized objects become RGB PNG files. They are saved in the `IdConvertPlacedPdfToObjects` folder in `Folder.userData` (~/Library/Application Support on Mac), in a separate folder for each run.
- Spot colors are used only when a swatch with the same name exists in the document. Otherwise they become process colors.
- Font name matches are saved to `font-map.txt` in the same folder and reused next time.

### Script info

| Item | Details |
| --- | --- |
| File | `jsx/misc/IdConvertPlacedPdfToObjects.jsx` |
| Version | v1.1.2 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-12-12 |
| Last updated | 2026-12-12 |

### Update History

- v1.1.2 (2026-12-12) Renamed the option "Insert spaces where text is joined" to "Keep gaps as spaces"
- v1.1.1 (2026-12-12) Paths under a clipping mask that does not cut them are now created as they are, not inside a frame
- v1.1.0 (2026-12-12): Supports AI files that contain PDF content. The options dialog box was rebuilt into three panels, Text, Fills and Original Placement (fixed joining gaps; resolution chosen from 150, 300 or 600 ppi)
- v1.0.0 (2026-12-12): Initial release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
