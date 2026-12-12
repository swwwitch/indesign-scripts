# Convert a Placed PDF to Objects

[![Direct](https://img.shields.io/badge/Direct%20Link-IdConvertPlacedPdfToObjects.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/misc/IdConvertPlacedPdfToObjects.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdConvertPlacedPdfToObjects.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Reads one page of a linked PDF in Illustrator and replaces it in InDesign with paths, images and editable text, keeping the placed position and appearance. Word and PowerPoint documents can be converted too: export them to PDF and place the PDF.

### Features

- **Paths**: fill, stroke, colors (CMYK, RGB, grayscale, spot), compound paths and blending modes
  - Linear and radial gradients are rebuilt as gradient swatches
  - Fills that cannot be rebuilt, such as patterns and freeform gradients, are placed as images
- **Images**: images in the PDF are exported as PNG files and placed as links, with their clipping mask shapes
- **Text**: rebuilt as editable text frames
  - Font, size, tracking, leading, color, horizontal and vertical scale, alignment, indents, space before and after, and rotation
  - Paragraph and character styles are created and applied
- **Merging split text**: text in PDFs is often split into lines, words or single characters; it is joined into lines and paragraphs
- **PDFs exported from PowerPoint and similar apps**
  - Re-reading garbled text (macOS): text that Illustrator shows as symbols such as "!"#$" is re-read from the PDF's text information
  - Unfilled overprinted copies (used to imitate bold) are removed
  - Kangxi radicals (such as ⼿ and ⽤) are replaced with regular kanji (手, 用)
- **Positioning**: the position is corrected even when the placed box differs from the page size, for example when the PDF is cropped to the bounding box. The scale of the placed graphic is kept
- Shows the number of created objects, missing fonts and points to check when done

### Usage

1. In InDesign, select one frame that holds a PDF placed as a link
2. Run the script, choose the options and click Convert
3. Illustrator opens the PDF and InDesign rebuilds it (this can take a few minutes)
4. In the result dialog box, check the missing fonts and the points to check

### Options

- **Rasterize**
  - Also rasterize linear and radial gradients (off by default): when on, gradients become images too
  - Resolution (300 ppi by default): for rasterized objects and for the images exported from the PDF
- **Text**
  - Merge split text (on by default)
  - Horizontal gap (2 × font size by default): joins text on the same line when the gap is at most this
  - Vertical gap (1.5 × leading by default): joins stacked lines into one paragraph when the gap is at most this
  - Gaps: Insert spaces (default) or Close up
- **After Conversion**
  - Group (on by default)
  - Original frame: Keep, Move to a hidden layer (default) or Delete

### Notes

- Illustrator is required. The Illustrator of the same generation as InDesign is used first.
- Only PDFs placed as links are supported. Embedded PDFs, .ai and EPS files are not. Password-protected PDFs are not supported either.
- Re-reading garbled text works on macOS only. On Windows, the result tells you when some text looks garbled.
- The following are not reproduced:
  - Opacity, effects (such as drop shadows) and opacity masks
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
| Version | v1.0.0 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-12-12 |
| Last updated | 2026-12-12 |

### Update History

- v1.0.0 (2026-12-12): Initial release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
