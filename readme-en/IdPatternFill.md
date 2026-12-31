# Fill the selected objects with an Illustrator pattern

[![Direct](https://img.shields.io/badge/Direct%20Link-IdPatternFill.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/frame/IdPatternFill.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdPatternFill.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Places a pattern inside each object selected in InDesign, as a linked .ai file. It uses Illustrator to make up for InDesign's lack of pattern fills.

### Features

- Three kinds of sources
  - Basic patterns: dots (grid, staggered, brick by row, brick by column, hexagon, random), diagonal lines (rising or falling), horizontal lines, vertical lines, checkerboard, triangles and hexagons, with size, pitch and color
  - Libraries: the pattern libraries bundled with Illustrator, including the classic ones
  - Pattern swatches of documents open in Illustrator
- Only dots, checkerboard squares, triangles and hexagons that fit completely inside the object's shape are placed, so none are cut off at the edge (you can also keep those crossing the edge, cropped by the shape)
- Click a sample to choose a pattern
- Patterns are previewed in the dialog, inside the selected object's shape
- Set the scale, angle and margin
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

- Diameter / Width / Square side / Side: dot diameter, line width, side of a checkerboard square or triangle, or width of a hexagon between opposite sides (the label follows the selected pattern). If it exceeds the pitch, the pitch grows to match
- Horizontal pitch: distance between the centers of neighboring dots, lines, triangles or hexagons. Only dots also use the vertical pitch. Triangles meet when this equals their side; for hexagons, the difference from their width is the gap (equal values give a solid fill). The checkerboard does not use it
- Vertical pitch: center-to-center distance between dots above and below. With Link on, it equals the horizontal pitch. In the hexagonal layout, rows are about 87% of this apart
- Color: a swatch of the InDesign document (CMYK or RGB). Spot colors are converted to their CMYK or RGB values

#### Dot Settings (when a dot pattern is selected)

- Size jitter: varies the dot size. Dots shrink from the given diameter by up to this percentage (0-90%)
- Density: share of the randomly placed dots to keep. Used only by Dots (Random)
- Offset: fits the dots inside the object's shape offset by this amount. Negative values shrink it; positive values allow overflow
- Reshuffle: draws a new random arrangement and size jitter

#### Options

- Scale: scales only the pattern (1-1000%). Not used for the basic patterns
- Angle: rotates only the pattern. For a rotated object, the angle is relative to the object. For diagonal lines it is added to their 45 degrees. Not used by Dots (Random)
- Margin: space between the object's edge and the pattern. The pattern fills the shape moved inward by this width, following ellipses and rounded corners too. For dots, it is combined with Offset
- Remove Shapes Cut by the Edge: when on (default), only the dots, checkerboard squares, triangles or hexagons that fit completely inside the object's shape (inside the margin, if any) are placed. When off, those crossing the edge are kept and cropped by the shape, and Offset for dots is not used. Not used for lines or library and document patterns
- Expand Pattern: saves the pattern fill (strokes for the basic lines) as regular paths. You can edit each shape in Illustrator, but it is no longer a pattern fill. Basic patterns other than lines are always regular paths
- Replace Existing Content: when on (default), images and other content in the objects are removed and replaced with the pattern. When off, objects that already have content are skipped
- Reset (button at the lower left): returns every setting to its default, except the source and the selected pattern

### Notes and limitations

- The .ai files are saved in a "Links" folder next to the InDesign document (created if missing). Existing files are never overwritten.
- File names use only letters, digits and hyphens: "document-pattern-01.ai". Other characters in the document name, such as Japanese, are dropped; if nothing is left, the name is "pattern-01.ai".
- A sample shows an area of about 42 mm square at 100%. It does not reflect the scale and angle. Samples of lines, triangles and hexagons (size-to-pitch ratio and color) and the checkerboard (color only) are schematic. Samples of dots reflect every setting except the offset and overflow.
- Library samples are made in Illustrator the first time you choose the library and kept in `~/Library/Application Support/IdPatternFill/samples`, so they appear at once from then on.
- With several objects selected, the preview shows the first one, before rotation and flipping.
- When the pattern is too fine to see as a whole, the preview enlarges the center. Exact dot positions (or the arrangement, for random) may then differ from the result.
- For patterns from libraries and documents, the preview scales an image made when the source was loaded. It ignores the angle, and the pattern may start at a different position. Click Update to render the preview in Illustrator exactly as it will be placed (the dialog closes and reopens).
- When shapes cut by the edge are removed, the rest are arranged around the object's center so that as many as possible fit (above 10,000 shapes, one is simply placed at the center).
- The limit is about 50,000 dots, checkerboard squares, triangles or hexagons per object (10,000 for random).
- Corner options such as rounded corners are taken into account for rectangles only. On other shapes, dots may be cut off at such corners.
- Changing the object's shape or size after placing does not rearrange the dots. Run the script again.
- When the color is RGB, the .ai of a basic pattern is an RGB document.
- Nothing proceeds while a dialog is open in Illustrator. Close it before running the script.
- Expand Pattern merges the art into regular paths without clipping masks (with a Margin, one clipping mask crops the margin). In patterns with gradients, the gradient areas become 300 ppi images.
- Samples are made for up to 300 patterns. For the rest, hover over or click a cell to see the name.
- When Margin is 0, the artwork extends 3 mm beyond the object on each side, so the pattern still covers it if you enlarge the object a little (except when shapes cut by the edge are removed).
- Undo does not delete the .ai files. Delete them yourself if you do not need them.
- Text frames, lines and locked objects are skipped.
- When a group is selected, each object inside it is filled.
- The script does not create new patterns. Make them in Illustrator with Object > Pattern > Make.
- Tested with InDesign 2027 and Illustrator 2027.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/frame/IdPatternFill.jsx` |
| Version | v1.8.0 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-12-31 |
| Last updated | 2026-12-31 |

### Update History

- v1.8.0 (2026-12-31) Added Remove Shapes Cut by the Edge, which also works for the checkerboard, triangles and hexagons (it replaces Keep Overflowing Dots). Added a Reset button
- v1.7.0 (2026-12-31) Added triangles and hexagons to the basic patterns
- v1.6.0 (2026-12-31) Margin is now the space inside the object's edge. The former extra artwork around the object is now 3 mm, added automatically when Margin is 0
- v1.5.0 (2026-12-31) Added previews for library and document patterns. Added horizontal lines, vertical lines and checkerboard to the basic patterns
- v1.4.0 (2026-12-31) Added a preview for dots and diagonal lines
- v1.3.1 (2026-12-31) When the size exceeds the pitch, the pitch now grows to match
- v1.3.0 (2026-12-31) Replaced the confirmation alert with a Replace Existing Content checkbox in the dialog
- v1.2.0 (2026-12-31) Added brick (row and column), hexagon and random layouts for dots, and placed only the dots that fit inside the object's shape. Added vertical pitch, size jitter, density and offset
- v1.1.0 (2026-12-31) Added Source, with basic patterns (dots and diagonal lines) and the pattern libraries bundled with Illustrator. Added Expand Pattern
- v1.0.0 (2026-12-31) First release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
