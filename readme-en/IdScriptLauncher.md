# Filter scripts by keyword and run them

[![Direct](https://img.shields.io/badge/Direct%20Link-IdScriptLauncher.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/runner/IdScriptLauncher.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdScriptLauncher.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

A launcher that filters .jsx / .js / .jsxbin files in a chosen folder by keyword and runs the selected script on the spot. Folders and file names are shown in two side-by-side lists, with each script's description next to its file name.

### Features

- Typing in the keyword field filters both the folder list and the file name list instantly (space-separated terms are AND-matched)
- Matching ignores case, full-width vs. half-width, hiragana vs. katakana, and voiced/small kana differences
- The column next to each file name shows the script's description (`SCRIPT_DESCRIPTION_JA`), and the keyword search covers it too. Drag the header divider to resize the columns
- Words that appear often in the filtered results become one-click keyword buttons automatically (English words from file names on the first row, Japanese words from descriptions on the second)
- A clear (×) button next to the keyword field empties it in one click, and is dimmed while the field is empty
- "Include subdirectories" switches between the folders directly under the target folder and the whole tree
- "Full path" switches the target folder display between the full path and a `~`-abbreviated one
- Preferences let you change the target folder and the keyword button rules (occurrences and number of keywords)
- The target folder and keyword button settings are restored the next time you run the script
- While "Remember the search" is on, the keyword, "Include subdirectories", "Full path" and the list selections carry over until InDesign quits (on by default)

### Usage

1. Run the script
2. On the first run, choose the script folder to search (later runs reopen the last folder)
3. Type a keyword or click a keyword button to filter
4. Select a file name and click [Run], or double-click it

#### Keyboard

| Key | Action |
| --- | --- |
| `↓` (keyword field) | Move to the file name list |
| `Enter` | Run the selected script (from anywhere in the dialog) |
| `↑` `↓` in a Preferences number field | ±1 (`shift` for ±10, `option` for ±0.1) |

#### Mouse

| Action | Result |
| --- | --- |
| Double-click a file name | Run it |
| `option` + double-click a file name | Reveal it in the Finder instead of running it |
| Double-click a folder | Open that folder in the Finder |
| `option` + keyword button | Append the word to the current keyword instead of replacing it (AND search) |
| Click the × in the keyword field | Clear the keyword and drop the filter |

### Notes and limitations

- Undo grouping is left to the launched script (it is not wrapped in `doScript`).
- Only ASCII words of three characters or more from file names go on the first row of keyword buttons. Japanese file names can still be filtered, but they produce no buttons on the first row.
- The second row takes runs of katakana and runs of kanji (two characters or more) from the descriptions as words, up to eight, skipping a few generic ones (`スクリプト`, `選択`, `指定`, `複数`). Each row shows only the buttons that fit the dialog width.
- Descriptions are read from the `var SCRIPT_DESCRIPTION_JA = "…";` line near the top of each script. Scripts without that line and `.jsxbin` files show an empty column. A folder where no script has a description gets the plain file-name list (with up to two rows of English buttons). Set `SHOW_DESCRIPTION_COLUMN` near the top of the script to `false` to always use that layout and skip reading the descriptions. Long file names are cut short with "..." (the search still uses the full name).
- If the launcher itself sits in the target folder, it is left out of the list.
- Alias folders are not followed, to avoid loops.
- "Reveal in Finder" uses `/Applications/RevealInFinder.app`. Without it, the enclosing folder is opened instead (as on platforms other than macOS).
- With the helper app `/Applications/OpenInFileViewer.app` installed, files and folders are shown in Path Finder when it is running, and in Finder otherwise (it takes priority over RevealInFinder.app). Build it from [OpenInFileViewer.applescript](https://github.com/swwwitch/illustrator-scripts/blob/master/helpers/OpenInFileViewer.applescript) with `osacompile -o /Applications/OpenInFileViewer.app OpenInFileViewer.applescript`.
- Settings are stored in `IdScriptLauncher-prefs.txt` in the user data folder.
- While "Remember the search" is on, the keyword, the "Include subdirectories" and "Full path" states and the list selections are stored in `IdScriptLauncher.session.txt` in the temp folder, tagged with the name of a working file InDesign only keeps while it runs, so a restart changes that name and brings back the defaults (macOS only). Changing the target folder drops the list selections only.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/runner/IdScriptLauncher.jsx` |
| Version | v1.4.0 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-08-26 |
| Last updated | 2026-11-20 |
| Article | https://note.com/dtp_tranist/n/n86fe7e6251ec |

### Update History
- v1.4.2 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.4.1 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.0 (2026-11-20) Split the file name list into two columns; the right column shows each script's description (`SCRIPT_DESCRIPTION_JA`), which the keyword search now covers. Drag the header divider to resize the columns. Keyword buttons now take two rows: English words from the file names on the first, and up to eight frequent Japanese words from the descriptions on the second
- v1.3.4 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.3.3 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.3.2 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v1.3.1 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.3.0 (2026-10-01)

- Folders and files are now shown in Path Finder while it is running, when the helper app OpenInFileViewer.app is installed (takes priority over RevealInFinder.app)

#### v1.2.3 (2026-10-01)

- Removed the explicit center() so the dialogs use the default position like the other scripts

#### v1.2.2 (2026-10-01)

- A button row with only right-side buttons is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones

#### v1.2.1 (2026-09-30)

- Unified the button row, spacing and localization code with the shared parts. The number fields in Preferences now use the shared stepper part with right-aligned labels

- v1.2.0 (2026-09-27): Added stepper buttons to the Occurrences and Keywords fields in Preferences. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten; kept between 1 and the limit)
- v1.1.0 (2026-09-20): Added "Remember the search". While it is on, the keyword and the list selections carry over between runs within an InDesign session
- v1.0.2 (2026-09-20): Added keyword buttons that always appear regardless of match count (font)
- v1.0.1 (2026-08-27): Added a clear (×) button to the keyword field
- v1.0.0 (2026-08-26): Initial release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
