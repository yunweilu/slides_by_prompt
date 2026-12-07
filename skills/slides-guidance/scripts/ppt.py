#!/usr/bin/env python3
"""Close / reopen a deck that Microsoft PowerPoint (macOS) has open, so it can be edited on disk.

PowerPoint keeps the deck in memory and writes it back on save: an edit made to the .pptx on disk while it is open is
lost. So: close (save first) -> edit the file -> reopen at the edited slide.

  ppt.py status DECK          is DECK open in PowerPoint? (lock file ~$<name>, and the presentation list)
  ppt.py close  DECK          save + close only that presentation (other decks stay open), back the file up;
                              prints OPEN-WAS-YES / OPEN-WAS-NO so the caller knows whether to reopen
  ppt.py reopen DECK [SLIDE]  open DECK in PowerPoint and go to SLIDE (1-based)

Backups: $TMPDIR/iguana_slide_backups/<YYYYmmdd-HHMMSS>-closed-<name> (same folder as the slides-equation skill).
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

BACKUPS = Path(os.environ.get("TMPDIR", "/tmp")) / "iguana_slide_backups"


def osa(script: str) -> str:
    r = subprocess.run(["osascript", "-"], input=script, capture_output=True, text=True)
    if r.returncode:
        raise SystemExit(f"osascript failed: {r.stderr.strip()}")
    return r.stdout.strip()


def ppt_running() -> bool:
    return osa('tell application "System Events" to (name of processes) contains "Microsoft PowerPoint"') == "true"


def lock(deck: Path) -> Path:
    return deck.with_name("~$" + deck.name)


def is_open(deck: Path) -> bool:
    if not ppt_running():
        return False
    # note: do not name an AppleScript variable `out` (reserved in PowerPoint's dictionary, error -10003)
    names = osa('tell application "Microsoft PowerPoint"\nset res to ""\nrepeat with i from 1 to count of presentations\n'
                'set res to res & (full name of presentation i) & linefeed\nend repeat\nreturn res\nend tell')
    # PowerPoint reports /tmp/... where Python resolves /private/tmp/... (macOS symlinks): compare real paths
    return any(os.path.realpath(n) == os.path.realpath(deck) for n in names.splitlines() if n)


def ppt_name(deck: Path) -> str:
    """The deck's path as PowerPoint reports it (full name), e.g. /tmp/... rather than /private/tmp/..."""
    names = osa('tell application "Microsoft PowerPoint"\nset res to ""\nrepeat with i from 1 to count of presentations\n'
                'set res to res & (full name of presentation i) & linefeed\nend repeat\nreturn res\nend tell')
    return next(n for n in names.splitlines() if n and os.path.realpath(n) == os.path.realpath(deck))


def close(deck: Path) -> None:
    was = is_open(deck)
    if was:
        osa('tell application "Microsoft PowerPoint"\nrepeat with i from 1 to count of presentations\n'
            'set p to presentation i\n'
            f'if full name of p is "{ppt_name(deck)}" then\nsave p\nclose p\nreturn "closed"\nend if\nend repeat\nend tell')
        for _ in range(20):                       # lock file disappears once PowerPoint has let go
            if not lock(deck).exists():
                break
            time.sleep(0.25)
    elif lock(deck).exists():
        print(f"warning: {lock(deck).name} exists but PowerPoint does not list the deck (stale lock?)")
    BACKUPS.mkdir(parents=True, exist_ok=True)
    b = BACKUPS / f"{time.strftime('%Y%m%d-%H%M%S')}-closed-{deck.name}"
    shutil.copy2(deck, b)
    print(f"OPEN-WAS-{'YES' if was else 'NO'}; backup {b}")


def reopen(deck: Path, slide: int | None) -> None:
    subprocess.run(["open", "-a", "Microsoft PowerPoint", str(deck)], check=True)
    if slide:
        for _ in range(20):
            time.sleep(0.5)
            if is_open(deck):
                break
        # the deck just opened is the front document window
        osa(f'tell application "Microsoft PowerPoint" to go to slide (view of document window 1) number {slide}')
    print(f"reopened {deck.name}" + (f" at slide {slide}" if slide else ""))


def main() -> None:
    if len(sys.argv) < 3 or sys.argv[1] not in ("status", "close", "reopen"):
        raise SystemExit(__doc__)
    deck = Path(sys.argv[2]).expanduser().resolve()
    if sys.argv[1] == "status":
        print(f"lock file: {lock(deck).exists()}; open in PowerPoint: {is_open(deck)}")
    elif sys.argv[1] == "close":
        close(deck)
    else:
        reopen(deck, int(sys.argv[3]) if len(sys.argv) > 3 else None)


if __name__ == "__main__":
    main()
