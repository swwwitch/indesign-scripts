# Auto-merge cells with identical contents

[![Direct](https://img.shields.io/badge/Direct%20Link-IdCellMergeAuto.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/table/IdCellMergeAuto.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdCellMergeAuto.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Merges adjacent cells with identical contents in the selected table. The dialog picks the merge direction and the scope.

### Features

- Merge in a single direction or in both directions with a priority order
- Choose horizontal or vertical (in both-directions mode this is the one processed first)
- Target the whole table or only the selected cells
- Contents are compared after trimming surrounding whitespace
- Each panel carries a tooltip explaining the choice

### Usage

1. Select a table or cells inside a table
2. Run the script
3. Choose the merge mode, direction and scope, then click OK

### Notes and limitations

- "Selected cells only" uses the rectangle that encloses the selected cells.
- Cells whose existing row or column spans do not line up cannot be merged and are skipped.
- The whole run is a single undo step.


### Script info

| Item | Value |
| --- | --- |
| File | `jsx/table/IdCellMergeAuto.jsx` |
| Version | v1.1.5 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-04-17 |
| Last updated | 2026-11-20 |
| Article | https://note.com/dtp_tranist/n/na84f68305844 |

### Update History
- v1.1.7 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.1.6 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.5 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.4 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.3 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v1.1.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.1.1 (2026-10-01)

- A button row with only right-side buttons is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones

#### v1.1.0 (2026-09-30)

- Fixed Selected Cells Only treating a multi-cell selection as just the top-left cell, so nothing was merged
- Unified the button row and table-selection code with the shared parts. Buttons are now centered

#### v1.0.1 (2026-08-27)

- Fixed "Selected cells only" always reporting that no valid cell selection was found; the selected cells were looked up the wrong way
- Added tooltips to the Merge, Direction and Scope panels
- Renamed the file from `MergeCell-Auto.jsx` to `IdCellMergeAuto.jsx`
- Merged the horizontal and vertical passes into one routine (no behavior change)

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
