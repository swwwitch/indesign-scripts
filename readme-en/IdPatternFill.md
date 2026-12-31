# Fill the selected objects with an Illustrator pattern

[![Direct](https://img.shields.io/badge/Direct%20Link-IdPatternFill.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/frame/IdPatternFill.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdPatternFill.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Places a pattern inside each object selected in InDesign, as a linked .ai file. It uses Illustrator to make up for InDesign's lack of pattern fills.

### Features

- Three kinds of sources
  - Basic patterns: dots, staggered dots, and diagonal lines (rising or falling), with size, pitch and color
  - Libraries: the pattern libraries bundled with Illustrator, including the classic ones
  - Pattern swatches of documents open in Illustrator
- Click a sample to choose a pattern
- Set the scale, angle and outer margin
- Optionally expand the pattern to regular paths
- Fill several objects at once (one .ai file is made for each object, at its size)
- The pattern is cropped by the object's shape: rectangles, ellipses, polygons and so on
- The files are linked, so you can edit an .ai in Illustrator and update the link
- Placing is undone in a single step

### Usage

1. Save the InDesign document and select the objects to fill
2. Run the script and choose a Source
3. Click a pattern sample (double-clicking is the same as OK)
4. Set the options and click OK

### Options

#### Basic Pattern Settings (when the source is Basic Patterns)

- Size: dot diameter or line width
- Pitch: distance between the centers of neighboring dots or lines
- Color: a swatch of the InDesign document (CMYK or RGB). Spot colors are converted to their CMYK or RGB values

#### Options

- Scale: scales only the pattern (1-1000%). Not used for the basic patterns
- Angle: rotates only the pattern. For a rotated object, the angle is relative to the object. For diagonal lines it is added to their 45 degrees
- Outer margin: makes the artwork larger than the object, so the pattern still covers it if you enlarge the object a little
- Expand Pattern: saves the pattern fill (strokes for the basic patterns) as regular paths. You can edit each shape in Illustrator, but it is no longer a pattern fill

### Notes and limitations

- The .ai files are saved in a "Links" folder next to the InDesign document (created if missing). Existing files are never overwritten.
- File names use only letters, digits and hyphens: "document-pattern-01.ai". Other characters in the document name, such as Japanese, are dropped; if nothing is left, the name is "pattern-01.ai".
- A sample shows an area of about 42 mm square at 100%. It does not reflect the scale and angle. Samples of the basic patterns are schematic: they show only the size-to-pitch ratio and the color.
- Library samples are made in Illustrator the first time you choose the library and kept in `~/Library/Application Support/IdPatternFill/samples`, so they appear at once from then on.
- When the color is RGB, the .ai of a basic pattern is an RGB document.
- Nothing proceeds while a dialog is open in Illustrator. Close it before running the script.
- Expand Pattern merges the art into regular paths without clipping masks. In patterns with gradients, the gradient areas become 300 ppi images.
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
| Version | v1.1.0 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-12-31 |
| Last updated | 2026-12-31 |

### Update History

- v1.1.0 (2026-12-31) Added Source, with basic patterns (dots and diagonal lines) and the pattern libraries bundled with Illustrator. Added Expand Pattern
- v1.0.0 (2026-12-31) First release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
