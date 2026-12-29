# Place a PDF one page per page

[![Direct](https://img.shields.io/badge/Direct%20Link-IdPlacePdfPages.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdPlacePdfPages.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdPlacePdfPages.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Places each page of the chosen PDF on its own page (or spread) of the frontmost or a new document. When the document runs out of pages, it adds pages with the same parent page as the last one.

### Features

- Places the PDF from its first page to its last, one PDF page per document page (or spread)
- Adds pages at the end, with the last page's parent page, when the document has too few
- Shows the PDF's page count and the number of pages to add in the dialog (updated when the start page changes)
- Shows the total in the progress, such as "Placing page 3 of 12..."
- Place into: frontmost document / new document (only a new document when none is open)
- New document: size (match the first PDF page / custom size), facing pages, binding (left / right; the default comes from the PDF's binding direction)
- Place on: single pages / spreads (each PDF page spans both pages of a spread)
- Start page: first page / current page (its spread when placing on spreads)
- Placement: actual size, centered / fit to page (proportional) / fit to page (stretch)
- Crop to: Trim, Bleed, Media, Crop, Art, Bounding Box (visible layers only / all layers). The choice also stays in InDesign's place preferences as the next default
- One undo removes everything

### Usage

1. To place into the frontmost document, make the target layer the active layer
2. Run the script and choose a PDF
3. Choose where to place, single pages or spreads, the start page, placement and crop, then click OK

### Notes and limitations

- The page count shown is read from the file itself. Files it cannot read, such as compressed PDF 1.5+ files, show "Unknown" and are counted while placing.
- Where placing stops is found by placing pages until InDesign returns a page other than the one asked for, so every PDF page is placed even if the shown count is wrong.
- Nothing is placed when the frontmost document's active layer is locked or hidden.
- A new document for spreads starts at page number 2, so its first spread has both pages.
- In the frontmost document, a spread with a single page (such as page 1) gets the PDF page fitted to that one page.
- "Match the first PDF page" uses the size measured with the chosen crop (half its width per page when placing on spreads).
- Pages are placed on top of what is already on the document pages (nothing is removed).

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/page/IdPlacePdfPages.jsx` |
| Version | v1.1.0 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-12-12 |
| Last updated | 2026-12-13 |

### Update History
- v1.1.1 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.1.0 (2026-12-13) Added where to place (frontmost / new document), the new document's size, facing pages and binding, single pages or spreads, and "fit to page (stretch)"
- v1.0.0 (2026-12-12) First release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
