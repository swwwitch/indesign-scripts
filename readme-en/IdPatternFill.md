# Fill the selected objects with an Illustrator pattern

[![Direct](https://img.shields.io/badge/Direct%20Link-IdPatternFill.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/frame/IdPatternFill.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdPatternFill.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Places an .ai file filled with an Illustrator pattern swatch inside each object selected in InDesign, as a link. It uses Illustrator's patterns to make up for InDesign's lack of pattern fills.

### Features

- Pick a pattern swatch by its sample image, from the documents open in Illustrator
- Set the scale, angle and outer margin
- Fill several objects at once (one .ai file is made for each object, at its size)
- The pattern is cropped by the object's shape: rectangles, ellipses, polygons and so on
- The files are linked, so you can edit an .ai in Illustrator and update the link
- Placing is undone in a single step

### Usage

1. In Illustrator, open a document that has the pattern swatch you want
2. Save the InDesign document and select the objects to fill
3. Run the script, then choose the document and click a pattern sample (double-clicking is the same as OK)
4. Set the options and click OK

### Options

- Scale: scales only the pattern (1-1000%)
- Angle: rotates only the pattern. For a rotated object, the angle is relative to the object
- Outer margin: makes the artwork larger than the object, so the pattern still covers it if you enlarge the object a little

### Notes and limitations

- The .ai files are saved in a "Links" folder next to the InDesign document (created if missing). Existing files are never overwritten.
- File names use only letters, digits and hyphens: "document-pattern-01.ai". Other characters in the document name, such as Japanese, are dropped; if nothing is left, the name is "pattern-01.ai".
- A sample shows an area of about 42 mm square at 100%. It does not reflect the scale and angle.
- Samples are made for up to 300 patterns. For the rest, hover over or click a cell to see the name.
- Undo does not delete the .ai files. Delete them yourself if you do not need them.
- If an object already has content, the script asks before replacing it.
- Text frames, lines and locked objects are skipped.
- When a group is selected, each object inside it is filled.
- The script does not create new patterns. Make them in Illustrator with Object > Pattern > Make.
- Tested with InDesign 2027 and Illustrator 2027.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/frame/IdPatternFill.jsx` |
| Version | v1.0.0 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-12-31 |
| Last updated | 2026-12-31 |

### Update History

- v1.0.0 (2026-12-31) First release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
