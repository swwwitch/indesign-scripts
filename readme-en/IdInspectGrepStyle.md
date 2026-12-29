# List and export GREP style settings

[![Direct](https://img.shields.io/badge/Direct%20Link-IdInspectGrepStyle.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdInspectGrepStyle.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdInspectGrepStyle.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Lists the GREP styles defined on the document's paragraph styles and exports them as text.

### Features

- Shows paragraph style, applied character style and GREP expression in three columns
- Sort by any column
- Exports both the full list and a deduplicated list of GREP expressions
- The export goes to the Desktop, named after the document plus a timestamp

### Usage

1. Open the target document
2. Run the script
3. Click Export to Text if you need a file

### Notes and limitations

- If the document has no GREP styles, the script reports it and stops.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/style/IdInspectGrepStyle.jsx` |
| Version | v1.0.5 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-05-04 |
| Last updated | 2026-11-20 |

### Update History
- v1.0.7 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.0.6 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.5 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.0.4 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.0.3 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v1.0.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.0.1 (2026-09-30)

- Fixed slow sorting of the list that could also produce the wrong order
- Unified the button row with the shared part: Export to Text… on the left, Close on the right

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
