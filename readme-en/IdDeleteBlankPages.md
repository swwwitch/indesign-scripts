# Delete blank pages

[![Direct](https://img.shields.io/badge/Direct%20Link-IdDeleteBlankPages.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdDeleteBlankPages.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdDeleteBlankPages.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Deletes the pages of the active document that have no objects other than their parent page items. Pages that show only page numbers or running heads from the parent page are included.

### Features

- Finds and deletes pages that have no objects other than parent page items
- Shows the number of pages and their page numbers before deleting (No is the default button)
- A single undo restores the pages

### How to use

1. Open a document
2. Run the script
3. Choose Yes in the confirmation

### Notes

- Overridden parent page items count as page objects (the page is kept).
- Objects on hidden or locked layers count too.
- Empty text frames count as objects.
- A spread with objects on its pasteboard is kept even when all of its pages qualify (deleting the pages would remove the spread together with those objects).
- When every page qualifies, the first page is kept.
- In a facing-pages document, the left and right sides of the remaining pages may change.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/page/IdDeleteBlankPages.jsx` |
| Version | v1.0.0 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-12-13 |
| Last updated | 2026-12-13 |

### Update History
- v1.0.0 (2026-12-13) First release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
