---
name: slides-guidance
description: How to edit a PowerPoint deck (.pptx) that the user may have open in Microsoft PowerPoint on macOS without asking them to close it - save and close it via AppleScript, edit the file on disk, reopen it at the edited slide - plus how to change an IguanaTeX equation that is already compiled. Use before writing to any .pptx on macOS, together with pptx-iguanatex or slides-video.
---

# Editing a deck the user has open

`<skill-dir>` below = this skill's own folder (the "Base directory for this skill" shown when it loads; quote it if it contains spaces).

PowerPoint keeps an open deck in memory and writes it back on save, so an edit made to the .pptx on disk while it is
open is lost (a `~$<name>.pptx` lock file next to the deck means it is open). The user does **not** want to be asked
to close it: do the close and reopen yourself.

## Steps
1. `python3 <skill-dir>/scripts/ppt.py close DECK`
   saves and closes **only** that presentation (other open decks stay open), waits for the lock file to go, and backs
   the file up to `$TMPDIR/iguana_slide_backups/`. It prints `OPEN-WAS-YES|NO`.
2. Edit the file on disk, on top of the version just saved: it may contain the user's own new changes (moved shapes,
   compiled equations, new text). Never restore an older backup over it without checking (`cmp` against the backup,
   or list the slide's shapes) that the user changed nothing you would lose.
3. Validate when the change is structural: pptx skill `scripts/office/validate.py OUT.pptx --original BACKUP.pptx`
   (`uv run --no-project --with defusedxml --with lxml python …`).
4. `python3 <skill-dir>/scripts/ppt.py reopen DECK SLIDE` (if it was open, or the user wants to
   see it), then tell the user what changed and what they still have to do (e.g. compile IguanaTeX placeholders).

Keep the deck's file mode 644 after a rewrite (a mkstemp rewrite leaves 600).

## Changing an IguanaTeX equation that is already compiled
Compiled displays are pictures (no longer named `ig:*`) with a tag part (`ppt/tags/tagN.xml`, linked from the slide's
rels) holding `LATEXADDIN` (full document) and `IGUANATEXSTATUS`. To change one equation without touching the others:
edit the math inside `LATEXADDIN` and set `IGUANATEXSTATUS` to `pending` (needs the auto-regenerate IguanaTeX build shipped with this plugin,
`<skill-dir>/../../IguanaTex-auto-regenerate/AI_EDITING.md`). The user then clicks it or runs "regenerate changed displays". Only
re-run pptx-iguanatex with `--replace-latex` when all of the slide's equations should be redone.

## AppleScript notes (PowerPoint for Mac)
- List decks: `full name of presentation i` is the POSIX path. Match on it, not on `name` (two decks can share a name).
- Go to a slide: `go to slide (view of document window 1) number N` (`tell active window …` fails, -1728).
- Do not call an AppleScript variable `out` (reserved, "Access not allowed" -10003).
- Automation permission (terminal/VS Code → PowerPoint): macOS asks once; the user must click Allow.
