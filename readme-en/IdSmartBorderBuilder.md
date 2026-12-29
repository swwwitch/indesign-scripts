# Draw and clear table borders with a preview

[![Direct](https://img.shields.io/badge/Direct%20Link-IdSmartBorderBuilder.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/table/IdSmartBorderBuilder.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdSmartBorderBuilder.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Draws and clears table-cell borders with a live preview, letting you set the mode, weight, colour and tint.

### Features

- Modes: all, outer only, inner only, horizontal only, vertical only, bottom only, right only, header row, header column, clear left/right, clear all
- Keyboard shortcuts for mode switching (A/E/I/H/V/B/U/L/R/C)
- The weight follows the document's stroke-weight unit, with presets, stepper buttons and arrow-key stepping
- Border colour from a document swatch, plus a 0-100 tint
- A Normal / Preview toggle button switches the screen mode
- Remembers the settings confirmed with OK and restores them on the next run

### Usage

1. Select the table cells you want to change
2. Run the script
3. Set the mode, weight, colour and tint, then click OK

### Notes and limitations

- Partial selections are rebuilt from the selection rectangle; merged cells that partly overlap the rectangle are included.
- Turn off Clear Existing Borders First to overwrite while keeping the current borders.
- The selection state from before the run is restored when the dialog closes.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/table/IdSmartBorderBuilder.jsx` |
| Version | v1.7.6 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-04-11 |
| Last updated | 2026-11-20 |
| Article | https://note.com/dtp_tranist/n/n8c1bcb9a2844 |

### Update History
- v1.7.8 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.7.7 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.7.6 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.5 (2026-11-06) Fixed the "dlg is undefined" error that stopped the script at launch
- v1.7.4 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.7.3 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v1.7.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.7.1 (2026-09-30)

- Unified the button row, preview screen-mode toggle and localization code with the shared parts

#### v1.7.0 (2026-09-27)

- Added stepper buttons to the Weight and Tint fields. The arrow keys now share the steppers' logic (weight by 0.1, tint to the next whole number; Shift to the next multiple of ten)

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
