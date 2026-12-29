# Install composite fonts from Document fonts

[![Direct](https://img.shields.io/badge/Direct%20Link-IdInstallCompositeFonts.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/font/IdInstallCompositeFonts.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdInstallCompositeFonts.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Places the composite fonts in the "Document fonts" folder next to the active document into InDesign's CompositeFont preferences folder, so that composite fonts received with a package can be used in other documents too.

### Features

- Lists only the composite font files in "Document fonts" (font files and AdobeFnt*.lst are skipped)
- Choose how to place them
  - Copy: leaves the files in "Document fonts"
  - Move: removes the files from "Document fonts"
  - Create symbolic link: places links that point to the files in "Document fonts"
- Shows whether a file with the same name already exists in the preferences (New / Exists (different) / Exists (identical)). Identical ones start unchecked
- Before replacing a file with the same name, moves the existing file to a backup folder
- Remembers the last method until InDesign quits

### How to use

1. Open a document saved next to its "Document fonts" folder
2. Run the script
3. Check the composite fonts to place, choose the method and click OK
4. Restart InDesign

### Notes

- InDesign reads composite fonts at launch, so restart it to use them.
- The destination is `~/Library/Preferences/Adobe InDesign/Version <N>-J/<locale>/CompositeFont`, found from the Scripts panel folder.
- Backups of replaced files are in `~/Library/Application Support/indesign-scripts/IdInstallCompositeFonts/<date-time>`.
- Symbolic links break when the original files are moved or deleted. In synced folders such as Dropbox, make sure the files are not online-only.
- The Roman and Japanese fonts used by the composite fonts must be activated separately.
- macOS only (copying, moving and linking use shell commands).
- The initial method can be changed with `DEFAULT_METHOD` in the Default settings block at the top of the script.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/font/IdInstallCompositeFonts.jsx` |
| Version | v1.0.0 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-12-13 |
| Last updated | 2026-12-13 |

### Update History
- v1.0.1 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.0.0 (2026-12-13) First release
