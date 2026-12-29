# Set table row heights with a preview

[![Direct](https://img.shields.io/badge/Direct%20Link-IdTableRowHeightManager.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/table/IdTableRowHeightManager.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdTableRowHeightManager.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Sets table row heights with a live preview, choosing the scope (selection / story / document) and which rows to target.

![Dialog with the Scope and Target panels on the left, and the Row Height and Options panels on the right](../png/ss-952-692-144-20260925-063059.png)

### Features

- Scope can be the selection, the story, or the whole document, applying to several tables at once
- Target the whole table, the whole table except header rows, or only the selected rows
- Row height can be At Least (minimum) or Exactly (a specified value)
- The initial value comes from the current row height (the shared value, or the average of non-header rows)
- Fit Frame to Content (on by default) fits the height of the text frame containing the table to its content, including in the preview
- The Preview Mode button switches the screen mode to hide guides and frame edges

### Usage

1. Select a table, a cell, or a text frame containing a table
2. Run the script
3. Choose the scope, target and height, then click OK

### Notes and limitations

- "Selected Rows Only" is available only when the scope is Selection.
- Selections that mix multiple tables are treated as an error.
- Values are shown and entered in the document's vertical units and converted to points internally.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/table/IdTableRowHeightManager.jsx` |
| Version | v1.4.5 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-04-20 |
| Last updated | 2026-11-20 |
| Article | https://note.com/dtp_tranist/n/n9f95f8e98db6 |

### Update History
- v1.4.7 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.4.6 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.5 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.4.4 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.4.3 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v1.4.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.4.1 (2026-09-30)

- Fixed items in the same table sometimes being treated as different tables
- Unified the button row, preview screen-mode toggle and localization code with the shared parts. The toggle now reads Preview / Normal Mode

#### v1.4.0 (2026-09-27)

- Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
