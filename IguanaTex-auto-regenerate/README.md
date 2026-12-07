# IguanaTeX 1.62.1 + auto-regenerate (Yunwei's branch)

Build of IguanaTeX (https://github.com/Jonathan-LeRoux/IguanaTex, v1.62.1) from the `auto-regenerate` branch of
https://github.com/yunweilu/IguanaTex. It lets an AI assistant (Claude Code via the `pptx-iguanatex` /
`slides-guidance` skills, or Claude in PowerPoint) write LaTeX into a slide and have IguanaTeX compile it:

- A shape whose `LATEXADDIN` tag changed (with `IGUANATEXSTATUS` = `pending`) is recompiled automatically when you
  select it or change slide ("Auto-update" toggle in the ribbon, on by default).
- Ribbon command **"Update changed displays"** recompiles every changed display in the deck at once.
- A plain shape carrying only a `LATEXADDIN` tag becomes a new display at its position (this is how pptx-iguanatex
  placeholders work).
- `IGUANATEXSTATUS` (ok / error) and `IGUANATEXERROR` report compilation results back to the assistant.

Details: `CHANGES.txt`, `AI_EDITING.md` (tag protocol, Office.js example).

## Install (Mac)
1. Install stock IguanaTeX for Mac first, for its helper and AppleScript files and LaTeX setup:
   `brew install --cask iguanatexmac latexit-metadata` (or the manual steps in the IguanaTeX README), and check it
   works (Insert LaTeX display).
2. Quit PowerPoint. Replace the add-in with this build:
   `cp IguanaTex_v1_62_1.ppam ~/Library/Group\ Containers/UBF8T346G9.Office/User\ Content.localized/Add-Ins.localized/`
   (if your installed file has a different name, remove it from PowerPoint > Tools > PowerPoint Add-ins and add this one).
3. Start PowerPoint, enable macros for the add-in when asked. The IguanaTeX ribbon now has "Auto-update" and
   "Update changed displays".

Windows: load the same .ppam via File > Options > Add-ins > PowerPoint Add-ins (not tested here).

## Source
`source/auto-regenerate.patch` (changes to tracked files vs upstream v1.62.1: AppEventHandler.cls, LatexForm.frm,
Utils.bas, change.log, .gitignore) plus the new files `AutoRegenerate.bas`, `customUI/` (ribbon) and
`tools/addin_build/` (scripts that rebuild the .ppam from the VBA sources).
