# Fit the table width to the frame using the last column

[![Direct](https://img.shields.io/badge/Direct%20Link-IdSetLastColumnToFrameWidth.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/table/IdSetLastColumnToFrameWidth.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdSetLastColumnToFrameWidth.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Resizes the last column of the table at the cursor so the whole table matches the width of its parent text frame.

### Features

- Only the last column is stretched or shrunk; the other column widths stay as they are
- The width of the text frame holding the table is used as the reference

### Usage

1. Place the cursor inside the table
2. Run the script

### Notes and limitations

- The table must live inside a text frame.
- If the other columns already exceed the frame width, the resulting last-column width can be negative.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/table/IdSetLastColumnToFrameWidth.jsx` |
| Version | v1.0.1 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-04-17 |
| Last updated | 2026-09-30 |

### Update History
- v1.0.4 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.0.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.0.1 (2026-09-30)

- Fixed picking the wrong table, or none, when text inside a cell was selected
- Unified the table-selection and localization code with the shared parts

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
