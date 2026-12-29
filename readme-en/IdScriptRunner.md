# Pick and run an ExtendScript file

[![Direct](https://img.shields.io/badge/Direct%20Link-IdScriptRunner.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/runner/IdScriptRunner.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdScriptRunner.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

A launcher that runs any ExtendScript file (.jsx / .jsxbin / .js) chosen from a file dialog.

### Features

- Pick the script to run from a file dialog
- Checks that the file exists and has a supported extension before running
- On error, shows the filename, line number, error number and message

### Usage

1. Run the script
2. Choose the ExtendScript file you want to run

### Notes and limitations

- Undo grouping is left to the launched script.
- See IdScriptRunnerSimple.jsx for a minimal variant.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/runner/IdScriptRunner.jsx` |
| Version | v1.0.1 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-04-17 |
| Last updated | 2026-09-30 |

### Update History
- v1.0.4 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.0.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.0.1 (2026-09-30)

- Unified the localization and file-selection code with the shared code (no change in behavior)

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
