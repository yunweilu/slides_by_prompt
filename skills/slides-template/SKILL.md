---
name: slides-template
description: The user's house slide style (Institut quantique / Université de Sherbrooke "Basic template", converted from Keynote to PowerPoint). Use whenever the user asks for new slides, a new deck or a presentation, adds slides to a deck built from it, or asks to convert/restyle an existing deck into the template - start from assets/IQ_template.pptx (or scripts/convert_deck.py for an existing deck) and follow its fonts, sizes, colours and positions. Use with slides-equation (equations), slides-video (animations) and slides-guidance (decks open in PowerPoint).
---

# IQ / UdeS slide template

`<skill-dir>` below = this skill's own folder (the "Base directory for this skill" shown when it loads; quote it if it contains spaces).

Source: the IQ Keynote "Basic template" (Keynote, 1920×1080 pt). Converted on 2026-12-02 by
Keynote export → `scripts/scale_pptx.py` (every length and font size × ½) to **`assets/IQ_template.pptx`**:
standard PowerPoint 16:9, 13.333×7.5 in = **960×540 pt**, the same size as the user's other decks and as
slides-equation assumes. Work in PowerPoint (.pptx), not Keynote: .key is binary and can't be edited reliably.

## New deck
1. Write an outline JSON in the scratchpad (format in the `new_deck.py` docstring): cover (title + lines), content
   slides (title, `color` gray|blue, optional `body` paragraphs, `bullets`), optional end slide.
2. `uv run --no-project --with python-pptx python <skill-dir>/scripts/new_deck.py SPEC.json OUT.pptx`
   (puts the deck where the user wants it; ask if unclear).
3. Add figures (python-pptx `add_picture` inside the free area below), equations (slides-equation, `size` 20 for body
   math), animations (slides-video).
4. Check by rendering: PowerPoint AppleScript `save presentation "X.pptx" in POSIX file "/…/X.pdf" as save as PDF`, then
   PyMuPDF (`uv run --no-project --with pymupdf`) to PNG, and look at it. (pdftoppm may be missing. Match PowerPoint
   presentations by `name`: `full name` reports /tmp, not /private/tmp.)

## Convert an existing deck to the template
`uv run --no-project --with python-pptx python <skill-dir>/scripts/convert_deck.py SRC.pptx "OUT.pptx"`
(flags `--no-cover`, `--no-end`, `--no-shift`; details in its docstring). Write to a new file (e.g. `"<name> IQ.pptx"`)
next to the original, never over it; if SRC is open in PowerPoint (`~$` lock), slides-guidance `ppt.py close` first so
its latest edits are on disk.
- Title-layout first slide → template cover; last slide → end slide if its title is empty or Summary/Conclusion/Outlook.
- Every other slide is copied whole onto "Vierge": pictures, IguanaTeX displays + tag parts (stay editable), video +
  timing/bookmarks, groups, connectors, notes. Title placeholder → template title box (runs kept: italic, superscript);
  body placeholders → template body box at the same place (bullets kept, 12 pt between paragraphs); other shapes
  untouched (theme-font text becomes Helvetica Neue). Content is moved up so its top is at y ≈ 68 pt (≤ 80 pt shift).
- Then render (step 4 below) and check: text boxes with explicit sizes keep them; a cover whose source was empty keeps
  "A nice title" / "Authors list" for the user to fill.
- Checked on a 10-slide talk (2026-12-02): 10 slides, 15 IguanaTeX tags, the Husimi mp4 with bookmarks, notes;
  validator passed.

## Style (PowerPoint pt, 960×540 slide; Keynote value = 2×)
Theme font **Helvetica Neue** (major and minor). Text boxes are plain text boxes, not placeholders.

| element | font | size | colour | box (x, y, w, h) |
|---|---|---|---|---|
| cover title | Helvetica Neue **Bold** | 29 | `#656667` | 41.5, 91.6, 536, 51; left |
| cover lines (authors, "Institut quantique et Département de physique", "Université de Sherbrooke") | Helvetica Neue Light | 18 | `#636465` | 42.5, 154, auto; left |
| content title | Helvetica Neue **Bold** | 29 | `#4F5B5F` gray (default) or `#40428E` gray-blue | 64, 11, 832, 41; **centred**, top |
| content body | Helvetica Neue Light | 19.5 | `#000000` | from x 57; left |
| end-slide title ("Summary") | Helvetica Neue **Bold** | 29 | `#FFFFFF` | 300, 1, 208, 47 |
| end-slide bullets | Helvetica Neue Medium | 18 | `#FFFFFF` | 37, 104, 519, auto; "•" at 80 %, 23.5 pt before |

- **Free area on content slides**: x ≈ 40–920, y ≈ 60–520 (title ends at y ≈ 52). Give slides-equation these
  bounds, not the 145–490 it states for default layouts.
- Content slides: white background ("Vierge" layout, no logos). Cover ("Page couverture") has the green→teal IQ
  graphic at right, funding logos (UdeS, FRQNT, Économie et Innovation Québec, NSERC, CFREF, ARO, DOE, CIFAR) bottom
  left and USHERBROOKE.CA/IQ bottom right. End slide ("Page de fin - Conclusion") is the green→teal gradient with
  the white IQ graphic, UdeS logo (white) and web address.
- Body/figure text: black; use the title colours or the IQ green (`#00A15F` → teal `#00A6A3`, sampled from the gradient)
  sparingly for emphasis.
- Master layouts available (French names from the IQ Keynote theme): Titre, Titre et photo, Titre et puces, Puces,
  Section, Titre uniquement, Agenda, Déclaration, Fait important, Citation, 3 photos, Photo, Vierge, Page couverture,
  Page de fin - Conclusion. new_deck.py uses only Page couverture, Vierge and Page de fin.

## Scripts
- `scripts/new_deck.py` – outline JSON → deck (cover / content / end), cloning the template's own text boxes.
- `scripts/convert_deck.py` – existing deck → template (see above).
- `scripts/scale_pptx.py IN OUT [factor]` – rescale any Keynote-exported .pptx (default ½). To reconvert the .key:
  `tell application "Keynote" to export (open POSIX file "…key") to POSIX file "…pptx" as Microsoft PowerPoint`,
  then scale. (PowerPoint's AppleScript page setup can't set the height, so don't resize there.)
