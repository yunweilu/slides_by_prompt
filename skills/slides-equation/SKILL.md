---
name: slides-equation
description: Put equations or an equation diagram (boxes, arrows, labels + LaTeX) on a slide of an existing .pptx so that the user's IguanaTeX add-in renders the math. Use when the user asks to add LaTeX/equations/a derivation tree to a PowerPoint slide "with IguanaTeX", or to put pasted math or an ASCII equation diagram onto a slide.
---

# Slide diagrams with IguanaTeX equations

`<skill-dir>` below = this skill's own folder (the "Base directory for this skill" shown when it loads; quote it if it contains spaces).

Native PowerPoint shapes for structure (boxes, arrows, text, in the deck's font) + one IguanaTeX **placeholder per
equation**. IguanaTeX (best with the auto-regenerate build shipped with this plugin, see `<skill-dir>/../../IguanaTex/AI_EDITING.md`) compiles a placeholder when the
user selects it or runs the ribbon "regenerate changed displays". **Never render or insert equation pictures yourself.**

## Steps
1. If `~$<deck>.pptx` exists next to the deck, PowerPoint has it open and will overwrite edits. Do not ask the user
   to close it: follow the **slides-guidance** skill (`scripts/ppt.py close DECK`, edit, `ppt.py reopen DECK N`).
   The script refuses to write in place while the lock exists. To change one already-compiled equation, edit its tag
   (`LATEXADDIN`, `IGUANATEXSTATUS=pending`) as slides-guidance describes instead of re-running with --replace-latex.
2. Write a spec JSON in the scratchpad (format below; copy `examples/redfield_tree.json` and edit — it is a worked
   Bloch–Redfield → Davies/ULME tree). Points on a 960×540 slide (16:9); the title placeholder ends near y = 133,
   use y ≈ 145–490, x ≈ 60–900.
3. Preview without touching the deck, look at the PNG, adjust the spec, repeat:
   `uv run --no-project --with pillow python <skill-dir>/scripts/iguana_slide.py SPEC.json DECK.pptx --slide N --out /scratch/test.pptx --preview /scratch/p.png`
   (preview = shapes drawn with Arial + local latex renders of the equations; only for checking layout. Pillow is
   needed only for `--preview`, hence uv.)
4. Write in place (drop `--out`); backup goes to `$TMPDIR/iguana_slide_backups/`.
5. Tell the user: open the deck, slide N, click each dashed box or run IguanaTeX "regenerate changed displays", save.

Re-running replaces every shape named `ig:*` on that slide (and removes empty content placeholders). After the user
has rendered, the equations are IguanaTeX pictures no longer named `ig:*`: add `--replace-latex` to delete all
IguanaTeX displays on the slide before re-adding, otherwise they duplicate.

## Spec
`{"shapes": [ ... ]}`, drawn in order (later on top). Colors are hex without `#`.
- `box`: `x y w h`, `line`, `fill`, `lw` (pt), `round` (0–0.5), text options below; default text centred.
- `text`: text box `x y w h`, no border; default anchor top.
- text options: `text` = `"str"` or runs `["plain", ["bold", {"b": true}], ["ω", {"i": true, "color": "C4541A"}]]`;
  `lines` = list of those for several paragraphs; `size` (pt), `color`, `bold`, `align` l|c|r, `anchor` t|c|b,
  `inset` [l, t, r, b] pt. No font names: the theme font is used.
- `arrow` / `line`: `from [x, y]`, `to [x, y]`, `color`, `lw`, `dash` (e.g. "dash").
- `eq`: `latex` (body only, e.g. `"$\\mathcal{D}[L]$"`, wrapped in IguanaTeX's default template: article + amsmath),
  `size` (IGUANATEXSIZE, pt; 20 for body math, 16–18 for labels), `color` (via xcolor), `x y` + `anchor`
  (two letters: t/m/b then l/c/r, e.g. `tc` = x is the centre, y the top). The script measures the compiled size,
  so anchors place it exactly. Optional `engine` (LATEXENGINEID: 0 latex-DVI = user default, 1 pdflatex).

## Rules
- One equation per `eq`; plain math only. No TikZ inside equations: the user's default engine is latex (DVI) +
  dvipng, which drops TikZ positioning (everything piles up). If TikZ is unavoidable, set `"engine": 1`.
- Keep structure (boxes, arrows, words) native so the user can restyle it in PowerPoint.
- Keep the user's physics notation verbatim; flag inconsistencies instead of fixing them.
- Validate if the change is large: pptx skill `scripts/office/validate.py OUT.pptx --original DECK.pptx`.
