# Set the space between paragraphs of the same style

[![Direct](https://img.shields.io/badge/Direct%20Link-IdSetSameParaStyleSpacing.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdSetSameParaStyleSpacing.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdSetSameParaStyleSpacing.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Sets a paragraph style's "Spacing (Same Style)" at the style-definition level.

### Features

- Collects paragraph styles recursively, including those inside style groups
- Spacing can be Ignore, 0, or a specific value
- The value follows the document display units and steps with the ∧∨ buttons or the arrow keys to the next whole number (1.5 → 2; Shift snaps to the next multiple of 10, Option steps by 0.1)
- With text selected, the applied paragraph style is preselected and its current value shown

### Usage

1. Open the target document (place the cursor in the target paragraph for a convenient default)
2. Run the script
3. Choose the paragraph style and spacing, then click OK

### Notes and limitations

- The change is written to the style definition, so it affects every paragraph using that style.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/style/IdSetSameParaStyleSpacing.jsx` |
| Version | v1.2.3 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-06-30 |
| Last updated | 2026-11-20 |

### Update History
- v1.2.5 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.2.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.2.3 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.2.2 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.2.1 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v1.1.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.0 (2026-10-06) Length fields now hold their unit ("10 mm"); values typed in another unit (such as "1in") and arithmetic are converted to the field's unit

#### v1.1.2 (2026-10-01)

- A button row with only right-side buttons is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones

#### v1.1.1 (2026-09-30)

- Unified the button row, spacing and localization code with the shared parts (no change in behavior)

#### v1.1.0 (2026-09-27)

- Added stepper buttons to the value field. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten, Option by 0.1)

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
