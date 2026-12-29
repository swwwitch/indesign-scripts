# Delete Markdown markers and apply styles

[![Direct](https://img.shields.io/badge/Direct%20Link-IdRemoveMarkerApplyStyle.jsx-ffcc00.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/jsx/style/IdRemoveMarkerApplyStyle.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/readme-ja/IdRemoveMarkerApplyStyle.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/indesign-scripts/blob/main/README-en.md)

---

Applies a paragraph style and a character style to paragraphs carrying a leading marker — Markdown headings, bullets, numbered lists and the like — then deletes the marker together with the spaces that follow it. Markers can be detected from the search target, and the number of matches is shown before the run.

### Features

- The search text comes either from a text field or from automatic detection
- Detection walks the paragraphs of the search target and lists every marker that repeats at least twice, most frequent first, with its count. Changing the search target runs the detection again
- Line-head symbols picked up: `#` `*` `-` `>` `+` `~` `=` `|` `_` `` ` `` plus the Japanese bullets `●` `○` `◎` `◆` `◇` `■` `□` `▲` `△` `▼` `▽` `★` `☆` `・` `※` and the full-width `＊` `＃` `－` `＋` `＞`
- Numbered lists cover `1.` `1)` `（一）` `一.` `一、` `一）`, searched with GREP because the number changes. Kanji numerals include 十, 百 and 千
- Bold `**text**` is treated as an enclosing marker, and both `**` are deleted
- Search with GREP passes the text entered by hand straight to the GREP query; while it is off the symbols are matched literally
- The styles are applied to each paragraph that carries the marker, and the marker itself is removed together with the spaces, full-width spaces and tabs that follow it
- The Matches row in the Find What panel shows how many matches the current settings find, recounted as you type or change the search target, with text on hidden or locked layers left out
- Match the heading level picks the style named `h3` / `heading 3` for the selected heading level (on by default)
- Apply every Markdown heading level processes `#` through `######` in one run, assigning `h1` to `h6` per level
- The search target can be the story, the document or all open documents, chosen with radio buttons
- Styles inside style groups are available and applied
- Every control carries a tooltip describing what it does
- The whole run is a single undo step (Cmd+Z)

### Usage

1. Place the cursor in text that contains the markers (opening the document is enough when the whole document is the target)
2. Run the script
3. Choose the search text, the styles and the options, then click OK

### Notes and limitations

- A marker chosen by automatic detection is searched at the line head (GREP `^`), so the same symbol in the middle of a paragraph is left alone. Bold `**` is the exception, since it encloses the text rather than starting the line.
- Text entered by hand is not anchored to the line head, but it never matches part of a longer run of the same character: `##` does not match `### Heading`.
- With Search with GREP on, the text entered by hand goes to the GREP query as it stands: no line-head anchor, no guard against a longer run of the same character, and no deletion of the separator that follows.
- While GREP is on the Markdown panel (Match the heading level / Apply every heading level) is unavailable, since a pattern is not the marker itself and no heading level can be inferred from it.
- Zero-length matches — the positions `#*`, `^` or `\b` land on — are skipped, so they cannot spread the paragraph style without deleting a marker.
- With text entered by hand, OK stays disabled while Matches is 0. This keeps a field holding nothing but a space from deleting every space in the search target.
- Patterns that ExtendScript cannot evaluate, or reads differently — a lookbehind `(?<! …)`, the paragraph mark `\r`, `[[:alpha:]]` and so on — make Matches disagree with the real search. The ones that cannot be counted show `—`.
- A GREP spanning a paragraph boundary (`.+\r` and the like) styles only the first paragraph and merges the two.
- When the pattern cannot be searched at all, the run stops with an error message and leaves no find query behind.
- Spaces, full-width spaces and tabs after the marker are deleted with it, however many there are. A line without any separator (`##Heading`) is handled too.
- The heading style is looked up as `h3`, then `H3`, then `heading 3`, then `Heading 3`, and the first match is used.
- While applying every heading level, the Find What and Styles to Apply panels are dimmed and their settings — the character style included — are not used.
- Heading levels without a matching paragraph style are skipped silently, so a document that defines only h1 to h3 raises no error.
- The story scope needs a text selection or the cursor placed in a story; without one there is no search target and the run stops.
- With all open documents the style lists come from the active document. Documents without a paragraph style of the same name are skipped and reported by name.
- Undo is per document. After a run over all open documents, undo in each document separately.
- Find options (width sensitive, kana sensitive, footnotes and master pages left out, and so on) are set by the script, so the last Find/Change settings are never inherited. Every search is a GREP search, which is always case sensitive.
- Hidden layers, locked layers and locked stories are outside the search, and the detection counts leave out the text on hidden and locked layers as well.
- Counts come in two kinds. The detection list, and Matches while a detected marker is selected, are paragraph counts: `##Heading` and `## Heading` are the same marker, and a paragraph with two bold spans still counts as one. Matches for text entered by hand, and the completion message, count the markers to delete, so each bold span adds two.
- The character style is applied to the whole paragraph that carries the marker, not to the enclosed text alone.

### Script info

| Item | Value |
| --- | --- |
| File | `jsx/style/IdRemoveMarkerApplyStyle.jsx` |
| Version | v1.1.7 |
| Author | Masahiro Takano (@swwwitch) |
| First release | 2026-09-09 |
| Last updated | 2026-11-20 |
| Article | https://note.com/dtp_tranist/n/n3a0d4c0dacdb |

### Update History
- v1.1.10 (2026-12-30) Fixed a possible error instead of the notice when running on the story with an image or shape selected
- v1.1.9 (2026-12-30) Shows an alert and quits when opened in an app other than InDesign (shared part added)
- v1.1.8 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.7 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.6 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.5 (2026-10-19) Added space below the button row, and raised the width up to which a Cancel/OK-only row is centered to 240px (shared part update)
- v1.1.4 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)

#### v1.1.3 (2026-10-01)

- A button row with only right-side buttons is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones

#### v1.1.2 (2026-09-30)

- Unified the button row, panel spacing and localization code with the shared parts and shared the search code with the Simple version. Buttons are now centered

#### v1.1.1 (2026-09-10)

Behaviour

- Footnotes and master pages are now left out of the search by default
- Text on master spreads is left out of the Matches count as well, to match the search
- A failed search now stops with an error message — carrying the partial result when there is one — and clears the find preferences
- Zero-length matches are skipped, so they can no longer spread the paragraph style

Dialog

- A Search with GREP checkbox was added to the Find What panel: with it on, the text entered by hand is passed to the GREP query unescaped (it does not apply to automatic detection)
- Matches now shows `—` for a pattern that cannot be counted
- OK stays disabled while Matches is 0 for text entered by hand
- The Markdown panel is unavailable while GREP is on

#### v1.1.0 (2026-09-10)

Behaviour

- Spaces, full-width spaces and tabs after the marker are now deleted with it
- Text entered by hand is searched with GREP too, so it no longer matches part of a longer run of the same character (`##` against `### Heading`)
- `##Heading` and `## Heading` are now counted as the same marker
- Text on hidden or locked layers is excluded from the detection counts

Dialog

- A Matches row was added to the Find What panel, showing how many matches the current settings find
- The search target moved into a panel of its own, as a column of radio buttons instead of a dropdown
- The Options panel is now named Markdown, and the Styles panel Styles to Apply
- The search scope carries a tooltip per option, and the style rows carry one on their labels too

Wording

- The dialog and the undo step are now named Delete Markers and Apply Styles, since a character style is applied too
- The heading checkbox is now Match the heading level, and the scope panel Search In
- The completion message reports the markers deleted

#### v1.0 (2026-09-09)

- First release

### License

MIT License — <http://opensource.org/licenses/mit-license.php>
