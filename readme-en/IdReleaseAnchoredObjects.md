# Release anchored objects in bulk

[![Direct](https://img.shields.io/badge/Direct%20Link-IdReleaseAnchoredObjects.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/frame/IdReleaseAnchoredObjects.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdReleaseAnchoredObjects.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Releases the anchored objects in the selected frames, on a chosen page, or throughout the document, filtered by anchor type and frame type.

![Dialog with four panels: Target, Anchor Type, Frame Type and After Release](../png/ss-682-960-144-20260925-104233.png)

### Features

Does the same as Object > Anchored Object > Release in one pass, without selecting anything or using the menu. Released objects stay where they are.

#### Target

- **Selected Frames**: the selected anchored objects, plus any inside the selected text frames or text
- **Current Page**: shows the page number next to it; change it to target another page (Up/Down arrow keys move between pages, add Shift to move 10 pages)
- **Document**: everything in the document. Include Parent Pages also covers anchored objects on parent pages

#### Filters

- **Anchor Type**: Inline, Above Line, Custom
- **Frame Type**: Text Frames, Graphic Frames (rectangles, ellipses and polygons, including empty frames)
- Option-click a checkbox to turn off all the others; Option-click it again to turn them all back on

#### After release

- Select Released Objects leaves the released objects selected, ready for moving or aligning
- Shows how many objects were released, and how many were skipped because they could not be released
- The whole run is a single undo step (Cmd+Z)
- Every option carries a tooltip describing what it does

### Usage

1. If needed, select anchored objects (or the text frames or text that contain them)
2. Run the script
3. Choose the target, anchor types and frame types, then click OK

### Notes and limitations

- Selected Frames is the default when the selection contains anchored objects; otherwise Current Page is, and Selected Frames is disabled.
- The type checkboxes and Select Released Objects are on by default; Include Parent Pages is off.
- At least one Anchor Type and one Frame Type must be checked before OK becomes available.
- If the page number does not exist, clicking OK shows a message and returns to the dialog.
- Current Page does not cover anchored objects in overset text or in text frames on the pasteboard.
- Objects that cannot be released (locked objects, for example) are skipped.
- When the released objects span several spreads, only those on the spread currently shown are selected.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/frame/IdReleaseAnchoredObjects.jsx` |
| Version | v1.0.6 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-09-25 |
| Last updated | 2026-11-20 |
| Article | https://note.com/dtp_tranist/n/ne3ee16f466bf |

### Update History
- v1.0.8 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.0.7 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.6 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.0.5 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.0.4 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v1.0.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.0.2 (2026-10-01)

- A button row with only right-side buttons is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones

#### v1.0.1 (2026-09-30)

- Unified the dialog layout, button row and localization code with the shared parts. Buttons are now centered

#### v1.0.0 (2026-09-25)

- First release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
