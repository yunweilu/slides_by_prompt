# slides_by_prompt: slide skills for Claude Code (PowerPoint + IguanaTeX, macOS)

Four Claude Code skills for making and editing PowerPoint decks in the Institut quantique / UdeS style.

| skill | what it does |
|---|---|
| `slides-template` | IQ / UdeS template (from the Keynote "Basic template", converted to a 13.33×7.5 in .pptx). Builds a new deck from an outline (`new_deck.py`) or converts an existing deck into the template (`convert_deck.py`), keeping figures, IguanaTeX equations, videos and notes. |
| `pptx-iguanatex` | Puts equations or an equation diagram (boxes, arrows, LaTeX) on a slide as IguanaTeX placeholders, which your IguanaTeX add-in then compiles. |
| `slides-video` | Puts an animation or parameter sweep (folder of PNG frames) into a deck as a scrubbable MP4 with seek-bar bookmarks, or as frame slides with a clickable slider. |
| `slides-guidance` | Edits a deck that is open in PowerPoint for Mac without asking you to close it (save, close, edit, reopen via AppleScript), and edits an already-compiled IguanaTeX equation. |

![How the slide skills work together](flowchart.png)

## Install (Claude Code plugin)

In Claude Code:

```
/plugin install slides-by-prompt --marketplace yunweilu/slides_by_prompt
```

On older Claude Code versions, add the marketplace first, then install:

```
/plugin marketplace add yunweilu/slides_by_prompt
/plugin install slides-by-prompt@slides-by-prompt
```

Start a new session and ask, e.g. "make slides from this outline", "convert talk.pptx to the IQ template", "put this
equation tree on slide 4 with IguanaTeX", "put the frames in figs/husimi/ on slide 6 as a video".
Update later with `/plugin marketplace update slides-by-prompt`.

The plugin installs the skills only. For the equation skills, also install the IguanaTeX add-in (below).

## IguanaTeX add-in

`IguanaTex-auto-regenerate/` holds the IguanaTeX add-in build these skills were made with (v1.62.1 + automatic
recompilation of displays whose LaTeX tag was changed by an assistant). Clone this repo and run

```bash
./install.sh --dry-run   # show what it would do, change nothing
./install.sh             # also copies the skills into ~/.claude/skills (skip that if you use the plugin)
```

or follow `IguanaTex-auto-regenerate/README.md` by hand. With it, the "edit a compiled equation" route in
slides-guidance (set `IGUANATEXSTATUS=pending`, then select the shape or run "Update changed displays") works, and
pptx-iguanatex placeholders compile automatically when selected. With stock IguanaTeX, re-run pptx-iguanatex with
`--replace-latex` instead.

## Install without the plugin system

```bash
./install.sh                 # skills into ~/.claude/skills + the IguanaTeX auto-regenerate add-in
./install.sh --no-iguanatex  # skills only
./install.sh --project DIR   # skills into DIR/.claude/skills (one project) instead of all projects
```

It checks PowerPoint, uv and LaTeX; copies the four skills from `skills/` (older copies that differ go to
`~/.claude/skills/.backup-<date>/`); installs stock IguanaTeX through Homebrew if it is missing (asks first); and
replaces the IguanaTeX add-in with the build in `IguanaTex-auto-regenerate/` (old add-in backed up). It will not touch
PowerPoint while presentations are open: close them and re-run. Running it again is safe.
Manual alternative: `cp -R skills/* ~/.claude/skills/`.

Don't install both ways at once, or each skill shows up twice.

## Requirements
- macOS with Microsoft PowerPoint (rendering checks and open-deck editing use AppleScript; allow your terminal / VS Code
  to control PowerPoint when macOS asks).
- `uv` (scripts run with `uv run --no-project --with python-pptx ...`), Python 3.
- IguanaTeX add-in + a LaTeX installation for the equation skills (pptx-iguanatex also uses a local `latex` for its
  layout preview). slides-video needs no system ffmpeg: it uses the `imageio-ffmpeg` wheel via uv.
- Helvetica Neue (built into macOS) for the template fonts.
- Converted / generated decks are written as new files; originals are never overwritten.

## License
Skills and scripts: MIT (`LICENSE`). `IguanaTex-auto-regenerate/` is a modified build of
[IguanaTeX](https://github.com/Jonathan-LeRoux/IguanaTex) by Jonathan Le Roux and Zvika Ben-Haim, distributed under
CC BY 3.0 (`IguanaTex-auto-regenerate/LICENSE.txt`); source of the changes: https://github.com/yunweilu/IguanaTex
(`auto-regenerate` branch). The slide template in `skills/slides-template/assets/` carries Institut quantique /
Université de Sherbrooke branding.
