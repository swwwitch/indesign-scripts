# Fit anchored image height to the text size

[![Direct](https://img.shields.io/badge/Direct%20Link-IdFitAnchoredImageHeight.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/frame/IdFitAnchoredImageHeight.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdFitAnchoredImageHeight.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Scales inline anchored graphic frames so their height matches the surrounding text size, keeping the aspect ratio.

### Features

- Finds paragraphs containing anchored objects with a GREP search for `~a`
- Uses the largest non-image point size in the paragraph as the target height
- `resize()` scales the placed image along with the frame
- The scope is document, story or selection (set at the top of the script)

### Usage

1. Open the target document (select text first if you target a story or selection)
2. Run the script

### Notes and limitations

- Paragraphs that contain only the image are skipped.
- Units are switched to millimetres during the run and always restored afterwards.
- Change the scope via `SEARCH_SCOPE` (default `"document"`).

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/frame/IdFitAnchoredImageHeight.jsx` |
| Version | v1.0.1 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-06-01 |
| Last updated | 2026-09-30 |

### Update History
- v1.0.4 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.0.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.0.1 (2026-09-30)

- Unified the localization code with the shared part (no change in behavior)

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
