# Edit text in a dialog, then replace or insert

[![Direct](https://img.shields.io/badge/Direct%20Link-IdEditTextsByDialog.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/text/IdEditTextsByDialog.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdEditTextsByDialog.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Edits text in a multi-line dialog, then replaces the selection, inserts at the caret, or creates a new text frame.

### Features

- Replaces selected text, inserts at an insertion point, or appends to a selected text frame
- Creates a new text frame at the page centre when nothing is selected
- Treats `@#` as a visible marker for a forced line break (\n)
- A Remove Breaks button strips line breaks and markers at once

### Usage

1. Select the text you want to edit (running with no selection also works)
2. Run the script
3. Edit the field and click OK

### Notes and limitations

- Enter in the field inserts a paragraph return (\r).
- Use the Add @# button to add a forced line break (it is appended to the end of the field).

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/text/IdEditTextsByDialog.jsx` |
| Version | v0.1.9 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2025-05-28 |
| Last updated | 2026-11-20 |

### Update History
- v0.1.11 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v0.1.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v0.1.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v0.1.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v0.1.7 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v0.1.6 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v0.1.5 (2026-09-30)

- Unified the button row, spacing and localization code with the shared parts (no change in behavior)

#### v0.1.4 (2026-09-25)

- Renamed the buttons to Remove Breaks / Add @#
- Added tooltips to the input field and the left-hand buttons
- Shows a message and exits when no document is open
- Fixed an error when a single special character was selected

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
