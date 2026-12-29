# Apply a type scale to paragraph styles (body, headings, lists, tables)

[![Direct](https://img.shields.io/badge/Direct%20Link-IdTypeScaleStyleApplier.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdTypeScaleStyleApplier.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdTypeScaleStyleApplier.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Builds a type scale from a base size and ratio, then applies it to the body, heading, list and table paragraph styles.

### Features

- Lists default to 100% and tables to 94% of the body size
- Set leading (%) per body and heading, the kerning method, and the size rounding step
- Space before and after is derived from fixed percentages and can be overridden per row in the preview (size likewise)
- Fonts are left untouched while "Include fonts & styles" is off; turning it on offers "same for body and headings" or "specify separately"
- The weight can be changed on its own, without picking a font family; the options come from the font each paragraph style already uses
- With "Size only" on, everything but the point size (font, leading, spacing, kerning) keeps its original value
- The font list is loaded at startup and cached on disk

### Usage

1. Open the target document
2. Run the script
3. Set the base size and ratio, adjust rows in the preview, then click OK

### Notes and limitations

- sameParaStyleSpacing follows per-style rules: 0 for ul-li, the same value as spaceBefore for p and ol-li, and unchanged otherwise.
- Forcing the justification is off by default (`ENABLE_JUSTIFICATION`).
- The whole run is a single undo step.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/style/IdTypeScaleStyleApplier.jsx` |
| Version | v1.7.6 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-05-05 |
| Last updated | 2026-11-20 |
| Article | https://note.com/dtp_tranist/n/n4f9b0666db66 |

### Update History
- v1.7.8 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.7.7 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.7.6 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.5 (2026-11-08) Improved how font styles are ranked by weight (same as TypefaceSampler v1.4.13 for Illustrator): run-together styles such as BoldItalic and LtIt, abbreviations and terms such as Hv, Dm, SemiLight and UltraBold, Chinese and Korean style names and full-width "Ｗ３" are recognized, and width words such as Ultra Condensed are no longer read as weights. YoOne, FOT-芯・鉛筆, MLチョコレート and Othoro Pro follow their own family order
- v1.7.4 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.7.3 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v1.7.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.7.1 (2026-09-30)

- Unified the button row, spacing, UI brightness check and localization code with the shared parts (no change in behavior)

#### v1.7.0 (2026-09-27)

- Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)

#### v1.6.1 (2026-09-20)

- "Size only" now defaults to off. With the previous default, leading and paragraph spacing were never applied unless the box was cleared first
- "Include fonts & styles" became a checkbox and moved into the Font Assignment panel. Clearing it means what "Do not change fonts" used to mean, so that radio button was removed
- Fixed the weight not being changeable on its own when no font family is selected; the options now come from the font each paragraph style already uses
- Fixed space before and after being read in the document's ruler units, which made them about 2.83x too large in millimeter documents
- Fixed the default base size being off when the text size unit is not points (Q, for example); the unit now comes from the document rather than the application preferences

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
