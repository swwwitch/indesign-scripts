# Apply and manage GREP styles on paragraph styles

[![Direct](https://img.shields.io/badge/Direct%20Link-IdGrepStyleApplier.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdGrepStyleApplier.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdGrepStyleApplier.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Applies and manages GREP styles on paragraph styles: pick a rule and a character style, then apply it to several paragraph styles at once.

### Features

- Choose from saved rules (bullet label, language, no-break ending, TOC number, inline graphic)
- Add custom rules through a dedicated dialog
- Select or create the character style, with rule-specific defaults applied automatically
- Select multiple target paragraph styles (Option/Alt-click toggles select all)
- An existing GREP style with the same expression in the same paragraph style is overwritten

### Usage

1. Open the target document
2. Run the script
3. Choose the rule, character style and target paragraph styles, then click OK

### Notes and limitations

- The OK button stays disabled until both a paragraph style and a character style are selected.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/style/IdGrepStyleApplier.jsx` |
| Version | v1.0.6 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-05-03 |
| Last updated | 2026-11-20 |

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

- Fixed the default character style for the language rule being named "currentLang-US" (now "lang-US", matching IdStyleSetup)
- Unified the button row, spacing and localization code with the shared parts. Buttons are now centered

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
