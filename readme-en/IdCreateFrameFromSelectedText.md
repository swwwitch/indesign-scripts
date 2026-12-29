# Create a graphic frame sized to the selected text

[![Direct](https://img.shields.io/badge/Direct%20Link-IdCreateFrameFromSelectedText.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/frame/IdCreateFrameFromSelectedText.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdCreateFrameFromSelectedText.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Creates a graphic frame sized from the selected text, either inline (anchored) or placed on the page.

### Features

- Choose between inline (anchored) placement and a graphic frame on the page
- Pick the frame width from selected text, column width, parent frame or page margins
- With no text selected, specify the height in lines or millimetres
- The dialog shows a thumbnail of where the frame will be created and how large it is, over the page, margins, columns, parent frame and selected text; it redraws as you change the settings (the inline position is approximate)
- The height field steps with the ∧∨ buttons or the arrow keys to the next whole number (1.5 → 2); Shift snaps to the next multiple of 10, Option steps by 0.1
- Set the paragraph style of the inserted line, the object style and the text wrap

### Usage

1. Select the text you want to size the frame from (running with no selection also works)
2. Run the script
3. Choose the placement and size, then click OK

### Notes and limitations

- Text wrap applies only to page placement with the None object style.
- Line-count height is approximate: first-line point size plus leading for the remaining lines.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/frame/IdCreateFrameFromSelectedText.jsx` |
| Version | v2.8.1 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-03-17 |
| Last updated | 2026-11-20 |
| Article | https://note.com/dtp_tranist/n/ndd1b7c5246a3 |

### Update History
- v2.8.4 (2026-12-30) Fixed a possible error when the selected text is overset
- v2.8.3 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v2.8.2 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v2.8.1 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v2.8.0 (2026-11-15) Added a thumbnail of the frame to be created to the dialog. It redraws as you change the placement, width or height. Fixed the frame being offset from the margin guides on left-hand pages of a spread when an insertion point or nothing was selected
- v2.7.5 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v2.7.4 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v2.7.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v2.7.2 (2026-10-01)

- A button row with only right-side buttons is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones

#### v2.7.1 (2026-09-30)

- Unified the button row, spacing, UI brightness check and localization code with the shared parts and merged the text-bounds calculation (no change in behavior)

#### v2.7.0 (2026-09-27)

- Added stepper buttons to the height field. The arrow keys step it the same way (to the next whole number; Shift to the next multiple of ten, Option by 0.1)

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
