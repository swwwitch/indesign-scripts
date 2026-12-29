# Delete blank pages

[![Direct](https://img.shields.io/badge/Direct%20Link-IdDeleteBlankPagesPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/page/IdDeleteBlankPagesPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdDeleteBlankPagesPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Lists the pages of the active document that have no objects other than their parent page items in a palette, and deletes the selected page after going to it. Pages that show only page numbers or running heads from the parent page are included.

### Features

- When such pages exist, lists them in a palette; otherwise only shows a message
- Include empty threaded text frames: also lists pages whose only objects are threaded text frames with no text (or only line breaks), fill or stroke. Switching it reloads the list. The last choice is kept until InDesign quits (on by default)
- Include empty text frames: also lists pages whose only objects are unthreaded text frames with no text (or only line breaks), fill or stroke. Switching and the initial value work as above
- Selecting a page in the list goes to it (the first page is shown when the palette opens)
- Delete: goes to the selected page, deletes it and goes to the next page
- Delete All: deletes every page in the list (No is the default button of the confirmation)
- Refresh: reloads the pages of the active document
- Each deletion (or one Delete All) can be undone in one step

### How to use

1. Open a document
2. Run the script
3. Select a page in the list to check it and click Delete (the next page is shown, so you can keep clicking Delete)
4. Click Close (or press Esc) when done

### Notes

- Parent page items are ignored, including overridden ones. A page is deleted even when an overridden text frame on it holds text.
- Objects on hidden or locked layers count too.
- The two options ignore only text frames that hold no text (or only paragraph returns and forced line breaks) and have no fill or stroke. Threaded frames follow "Include empty threaded text frames" and unthreaded ones follow "Include empty text frames". With an option off, such frames count as objects.
- Empty unthreaded text frames are deleted with the page.
- Empty threaded frames are deleted with the page, and the thread is relinked between the frames before and after. Line breaks in such frames are not deleted; they flow into the other frames (overset when it is the last frame).
- A spread with objects on its pasteboard is not listed even when all of its pages qualify (deleting the pages would remove the spread together with those objects).
- When every page qualifies, the first page is not listed.
- A page that received an object while the palette was open is checked right before deleting and kept.
- In a facing-pages document, the left and right sides of the remaining pages may change.

- The options' initial values can be changed with `DEFAULT_INCLUDE_EMPTY_THREADS` and `DEFAULT_INCLUDE_EMPTY_FRAMES` in the Settings block at the top of the script.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/page/IdDeleteBlankPagesPalette.jsx` |
| Version | v1.3.0 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-12-13 |
| Last updated | 2026-12-14 |

### Update History
- v1.3.1 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.3.0 (2026-12-14) Added "Include empty text frames"
- v1.2.1 (2026-12-13) "Include empty threaded text frames" now also covers frames holding only line breaks
- v1.2.0 (2026-12-13) Added "Include empty threaded text frames"
- v1.1.0 (2026-12-13) Lists the pages in a palette so you can go to a page and delete pages one by one, and ignores overridden parent page items too (file renamed to IdDeleteBlankPagesPalette.jsx)
- v1.0.0 (2026-12-13) First release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
