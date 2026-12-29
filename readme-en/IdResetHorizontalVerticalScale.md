# Reset horizontal and vertical text scale to 100%

[![Direct](https://img.shields.io/badge/Direct%20Link-IdResetHorizontalVerticalScale.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/text/IdResetHorizontalVerticalScale.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdResetHorizontalVerticalScale.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Scans every story in the active document, including table cells and nested tables, and resets horizontal and vertical text scaling to 100%.

### Features

- Resets any style range whose horizontal or vertical scale is not 100%
- Recurses into table cells and nested tables
- Reports the number of changed text ranges when finished

### Usage

1. Open the target document
2. Run the script

### Notes and limitations

- The whole run is a single undo step.
- Every story in the active document is processed; the scope cannot be narrowed.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/text/IdResetHorizontalVerticalScale.jsx` |
| Version | v1.0.1 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-07-19 |
| Last updated | 2026-09-30 |

### Update History
- v1.0.4 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.0.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.0.1 (2026-09-30)

- Unified the localization code with the shared part (no change in behavior)

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
