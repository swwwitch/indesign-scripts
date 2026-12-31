# Adobe InDesign Scripts

- After publication, we continue to fix bugs and make adjustments as we use the scripts in daily work.
- If you encounter any issues or have suggestions like “It didn’t work as expected” or “It would be better if it did this,” we’d appreciate your feedback. If possible, please include the relevant document so we can verify and reproduce the issue (any artwork you send will not be shared externally).

[DTP Transitで公開しているスクリプトについて｜DTP Transit 別館](https://note.com/dtp_tranist/n/n60092f59a341)

## Pages

### Insert pages using the current parent page

By default, InDesign’s “Insert Pages” dialog does not reference the master page of the currently selected page.

This script refers to the master (parent) page of the currently selected page and inserts the specified number of pages directly after the current page.

https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdAddPagesUsingCurrentMaster.jsx

<img alt="" src="png/ss-420-332-72-20250626-135739.png" width="50%" />

### Switch between master and document page

This script allows you to easily toggle between a document page and its applied master page in Adobe InDesign.

- If the active page is a document page, the script switches to its applied master page.
- If the active page is a master page, it switches back to the document page that was active before.

#### Usage Flow:

1. Detect the current active page.
2. If it's a document page, save the current page info and switch to the master page.
3. If it's a master page, return to the previously saved document page.

#### Notes:

- You must have an open document and an active page.
- The document property 'label' is temporarily used to store the original page name.
- Inspired by the idea from: https://creativepro.com/files/kahrel/indesign/go_to_master.html

https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdSwitchToMasterOrDocument.jsx

### Place a PDF one page per page

Places each page of the chosen PDF on its own page (or spread) of the frontmost or a new document. When the document runs out of pages, it adds pages with the same parent page as the last one.

https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdPlacePdfPages.jsx

Details: [README](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdPlacePdfPages.md)

### Delete blank pages

Lists the pages that have no objects other than their parent page items in a palette, and deletes the selected page after going to it. Pages that show only page numbers or running heads are included.

https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdDeleteBlankPagesPalette.jsx

Details: [README](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdDeleteBlankPagesPalette.md)


## Paragraph styles

When the same text is repeated with the same paragraph style, this script appends numbering at the end.

![](png/ss-860-722-72-20250630-045123.png)

https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdAppendParagraphNumbering.jsx

## Frames

### Align to the nearest guide, margin, page edge, or bleed in a direction

Moves the selected objects in the direction chosen with the 3×3 grid of buttons (plus two center buttons) on the palette, and aligns their edge to the nearest guide, margin guide, page edge, or bleed edge in that direction. The edge buttons move on to the next line when pressed again. The center buttons align to the center of the page or of the margins.

https://github.com/swwwitch/indesign-scripts/blob/main/jsx/frame/IdAlignToNearestEdgePalette.jsx

Details: [README](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdAlignToNearestEdgePalette.md)

### Change image scale and fit the frame

Changes the scale of the image in each selected frame, set from a palette by value, width, height, PPI, preset, margin width or parent column width, and fits the frame to the image. Changes are applied as you edit, and you can move on just by selecting the next image.

<img alt="" src="png/ss-630-1214-144-20260926-112121.png" width="40%" />

https://github.com/swwwitch/indesign-scripts/blob/main/jsx/frame/IdSetImageScale.jsx

Details: [README](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdSetImageScale.md) / [Article on note (Japanese)](https://note.com/dtp_tranist/n/n91c6a628b7ed)

### Fill the selected objects with an Illustrator pattern

Pick a pattern from the basic dots, lines, checkerboard, gingham, triangles, hexagons and octagons, Illustrator's bundled pattern libraries, or the swatches of documents open in Illustrator, and place it inside the selected objects as a linked .ai file. You can set the scale and angle, and expand the pattern to regular paths.

https://github.com/swwwitch/indesign-scripts/blob/main/jsx/frame/IdPatternFill.jsx

Details: [README](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdPatternFill.md) / [Article on note (Japanese)](https://note.com/dtp_tranist/n/n54b80dd07f97)

## Credits

- The script name, version and "DTP Transit" shown at the bottom of dialogs and palettes use glyphs from [Sigi pixel font](https://github.com/rsms/sigi-pixel-font) by Rasmus Andersson (Sigi 7px Regular, CC0), in the shared VersionFooter part. Lowercase letters, which Sigi does not have, were drawn to match
