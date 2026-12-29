# Configure composition settings for paragraph styles

[![Direct](https://img.shields.io/badge/Direct%20Link-IdTypesettingStyleManager.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdTypesettingStyleManager.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdTypesettingStyleManager.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Sets typesetting options (kinsoku, mojikumi, grid alignment, hyphenation, and more) for paragraph styles from a single dialog.

### Features

- Target the selection, all styles, or a specified set
- Reads the current typesetting, language and hyphenation settings from the selected paragraph as defaults
- Apply presets (Western typesetting, grid-first, ignore grid, source code, InDesign defaults)
- Export the current settings to the Desktop as a preset code snippet
- Hyphenation-related controls enable and disable with the hyphenation checkbox
- The number fields step with the ∧∨ buttons or the arrow keys to the next whole number (1.5 → 2); Shift snaps to the next multiple of 10, Option steps by 0.1

### Usage

1. Open the target document (place the cursor in a paragraph to seed the defaults)
2. Run the script
3. Choose the settings and click OK

### Notes and limitations

- [No Paragraph Style], [Basic Paragraph] and styles inside groups whose name starts with "_" are excluded.
- Overrides in the selection are always cleared after applying.
- Quotes, language and units are written to the application preferences.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/style/IdTypesettingStyleManager.jsx` |
| Version | v1.3.7 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-05-06 |
| Last updated | 2026-11-20 |
| Article | https://note.com/dtp_tranist/n/n7f67e8da571f |

### Update History
- v1.3.9 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.3.8 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.3.7 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.3.6 (2026-11-06) Fixed the "dialog is undefined" error that stopped the script at launch
- v1.3.5 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.3.4 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v1.3.3 (2026-10-06) Confirmation dialogs for deleting or overwriting now default to No (Enter cancels)
- v1.3.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.3.1 (2026-10-01)

- A button row with only right-side buttons is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones

#### v1.3.0 (2026-09-30)

- Fixed field labels in the Japanese UI showing key strings such as "field.autoKerning"
- Shared the kinsoku, mojikumi and composer lists with IdJapaneseParagraphTypesettingManager, and localized the remaining hard-coded Japanese text
- Unified the button row, spacing and localization code with the shared parts

#### v1.2.0 (2026-09-27)

- Added stepper buttons to the number fields (Auto leading and hyphenation). The arrow keys step them the same way (to the next whole number; Shift to the next multiple of ten)
- Fixed an error on load that kept the script from starting

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
