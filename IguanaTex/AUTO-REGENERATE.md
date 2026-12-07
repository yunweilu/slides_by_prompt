# IguanaTeX 1.62.1 + auto-regenerate

This folder is IguanaTeX (https://github.com/Jonathan-LeRoux/IguanaTex, v1.62.1, CC BY 3.0, see `LICENSE.txt`)
with one addition. It lets an AI assistant (Claude Code via the `slides-equation` /
`slides-guidance` skills, or Claude in PowerPoint) write LaTeX into a slide and have IguanaTeX compile it:

- A shape whose `LATEXADDIN` tag changed (with `IGUANATEXSTATUS` = `pending`) is recompiled automatically when you
  select it or change slide ("Auto-update" toggle in the ribbon, on by default).
- Ribbon command **"Update changed displays"** recompiles every changed display in the deck at once.
- A plain shape carrying only a `LATEXADDIN` tag becomes a new display at its position (this is how slides-equation
  placeholders work).
- `IGUANATEXSTATUS` (ok / error) and `IGUANATEXERROR` report compilation results back to the assistant.

Details: top of `change.log`, `AI_EDITING.md` (tag protocol, Office.js example).

## Install (Mac)
1. Install stock IguanaTeX for Mac first, for its helper and AppleScript files and LaTeX setup:
   `brew install --cask iguanatexmac latexit-metadata` (or the manual steps in the IguanaTeX README), and check it
   works (Insert LaTeX display).
2. Quit PowerPoint. Replace the add-in with this build:
   `cp dist/IguanaTex_v1_62_1.ppam ~/Library/Group\ Containers/UBF8T346G9.Office/User\ Content.localized/Add-Ins.localized/`
   (if your installed file has a different name, remove it from PowerPoint > Tools > PowerPoint Add-ins and add this one).
3. Start PowerPoint, enable macros for the add-in when asked. The IguanaTeX ribbon now has "Auto-update" and
   "Update changed displays".

Windows: load the same .ppam via File > Options > Add-ins > PowerPoint Add-ins (not tested here).

## Source and rebuilding
The VBA sources in this folder are the upstream v1.62.1 files plus the auto-regenerate changes (`AppEventHandler.cls`,
`LatexForm.frm`, `Utils.bas`, `change.log`, new `AutoRegenerate.bas`, `customUI/` ribbon); `git log -- IguanaTex/`
shows them. `tools/addin_build/build.sh` rebuilds `dist/IguanaTex_v1_62_1.ppam` from these sources without the VBA
editor (it needs the official v1.62.1 .ppam as `dist/IguanaTex_v1_62_1_ORIGINAL_backup.ppam`; `--install` also
installs it). The repo root's `install.sh` installs `dist/IguanaTex_v1_62_1.ppam` for you.
