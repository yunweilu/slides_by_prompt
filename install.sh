#!/bin/bash
# Install the slide skills for Claude Code and (optionally) the IguanaTeX auto-regenerate add-in. macOS only.
#
#   ./install.sh                     skills into ~/.claude/skills + IguanaTeX add-in
#   ./install.sh --project DIR       skills into DIR/.claude/skills instead (paths in SKILL.md rewritten)
#   ./install.sh --no-iguanatex      skills only
#   ./install.sh --dry-run           show what would happen, change nothing
#   ./install.sh --yes               answer yes to prompts (Homebrew install, quitting PowerPoint)
#
# Existing copies that differ are moved to <skills dir>/.backup-<date>/ (and the old add-in to
# ~/Library/Group Containers/UBF8T346G9.Office/IguanaTex-backup-<date>/) before anything is replaced.
set -euo pipefail

HERE="$(cd "$(dirname "$0")" && pwd)"; SKILLSRC="$HERE/skills"
SKILLS="slides-template slides-guidance slides-video pptx-iguanatex"
STAMP="$(date +%Y%m%d-%H%M%S)"
DEST="$HOME/.claude/skills"; PROJECT=""; IGUANA=1; DRY=0; YES=0

while [ $# -gt 0 ]; do
    case "$1" in
        --project) PROJECT="$(cd "$2" && pwd)"; DEST="$PROJECT/.claude/skills"; shift 2 ;;
        --no-iguanatex) IGUANA=0; shift ;;
        --dry-run) DRY=1; shift ;;
        --yes|-y) YES=1; shift ;;
        -h|--help) sed -n '2,12p' "$0" | sed 's/^# \{0,1\}//'; exit 0 ;;
        *) echo "Unknown option: $1 (see --help)"; exit 1 ;;
    esac
done

say()  { printf '%s\n' "$*"; }
ok()   { printf '  \033[32m✓\033[0m %s\n' "$*"; }
warn() { printf '  \033[33m!\033[0m %s\n' "$*"; }
run()  { if [ "$DRY" = 1 ]; then printf '  [dry-run] %s\n' "$*"; else "$@"; fi; }
ask()  {  # ask "question" -> 0 for yes
    [ "$YES" = 1 ] && return 0
    [ "$DRY" = 1 ] && { printf '  [dry-run] would ask: %s\n' "$1"; return 1; }
    printf '  %s [y/N] ' "$1"; read -r a </dev/tty || a=""; case "$a" in y|Y|yes|YES) return 0 ;; *) return 1 ;; esac
}

[ "$(uname)" = Darwin ] || { echo "These skills drive PowerPoint for Mac; macOS only."; exit 1; }
[ "$DRY" = 1 ] && say "Dry run: nothing will be changed."

# ---------------------------------------------------------------- requirements
say ""; say "Checking requirements"
[ -d "/Applications/Microsoft PowerPoint.app" ] && ok "Microsoft PowerPoint" || warn "Microsoft PowerPoint not found in /Applications (needed by all four skills)"
if command -v uv >/dev/null 2>&1; then ok "uv"; else warn "uv not found: install with  curl -LsSf https://astral.sh/uv/install.sh | sh  (the skills' scripts run through uv)"; fi
if command -v latex >/dev/null 2>&1 || [ -x /Library/TeX/texbin/latex ]; then ok "LaTeX"; else warn "LaTeX not found: install MacTeX (https://tug.org/mactex/) for IguanaTeX and equation previews"; fi
command -v python3 >/dev/null 2>&1 && ok "python3" || warn "python3 not found"

# ---------------------------------------------------------------- skills
say ""; say "Installing skills into $DEST"
run mkdir -p "$DEST"
STAGE="$(mktemp -d)"; trap 'rm -rf "$STAGE"' EXIT
# SKILL.md files call their scripts as ~/.claude/skills/<skill>/...; for a project install point them at the project
# (quoted when the path has spaces, so the documented commands still run)
case "$DEST" in *" "*) REPL="\"$DEST/\"" ;; *) REPL="$DEST/" ;; esac
for s in $SKILLS; do
    src="$SKILLSRC/$s"
    [ -f "$src/SKILL.md" ] || { warn "$s missing from skills/, skipped"; continue; }
    rsync -a --exclude .DS_Store --exclude __pycache__ "$src/" "$STAGE/$s/"
    [ -n "$PROJECT" ] && sed -i '' "s|~/.claude/skills/|$REPL|g" "$STAGE/$s/SKILL.md"
    if [ -d "$DEST/$s" ]; then
        if diff -rq -x .DS_Store -x __pycache__ "$STAGE/$s" "$DEST/$s" >/dev/null 2>&1; then
            ok "$s already up to date"; continue
        fi
        run mkdir -p "$DEST/.backup-$STAMP"
        run mv "$DEST/$s" "$DEST/.backup-$STAMP/$s"
        warn "previous $s moved to $DEST/.backup-$STAMP/$s"
    fi
    run rsync -a "$STAGE/$s/" "$DEST/$s/"
    ok "$s"
done

# ---------------------------------------------------------------- IguanaTeX
if [ "$IGUANA" = 1 ]; then
    say ""; say "IguanaTeX (auto-regenerate build)"
    PPAM="$HERE/IguanaTex-auto-regenerate/IguanaTex_v1_62_1.ppam"
    ADDINS="$HOME/Library/Group Containers/UBF8T346G9.Office/User Content.localized/Add-Ins.localized"
    HELPER="/Library/Application Support/Microsoft/Office365/User Content.localized/Add-Ins.localized/libIguanaTexHelper.dylib"
    SCPT="$HOME/Library/Application Scripts/com.microsoft.Powerpoint/IguanaTex.scpt"
    [ -f "$PPAM" ] || { warn "add-in not found at $PPAM, skipped"; IGUANA=0; }
fi
if [ "$IGUANA" = 1 ]; then
    # 1. stock IguanaTeX for Mac provides the helper library and AppleScript the add-in needs
    if [ -f "$HELPER" ] && [ -f "$SCPT" ]; then
        ok "stock IguanaTeX helper files present"
    elif command -v brew >/dev/null 2>&1 && ask "Stock IguanaTeX for Mac is not installed. Install it with Homebrew (brew install --cask iguanatexmac latexit-metadata; asks for your password)?"; then
        run brew install --cask iguanatexmac latexit-metadata
    else
        warn "stock IguanaTeX not installed; install it first (brew install --cask iguanatexmac latexit-metadata, or the manual"
        warn "steps at https://github.com/Jonathan-LeRoux/IguanaTex#mac), then run this script again."
        IGUANA=0
    fi
fi
if [ "$IGUANA" = 1 ]; then
    # 2. PowerPoint must not be running while the add-in file is replaced
    if pgrep -xq "Microsoft PowerPoint"; then
        n="$(osascript -e 'tell application "Microsoft PowerPoint" to count of presentations' 2>/dev/null || echo "?")"
        if [ "$n" != "0" ]; then
            warn "PowerPoint has $n presentation(s) open. Save and close them, quit PowerPoint, and run this script again"
            warn "(or use --no-iguanatex). The skills are already installed."
            IGUANA=0
        elif ask "PowerPoint is running with no presentations open. Quit it to install the add-in?"; then
            run osascript -e 'tell application "Microsoft PowerPoint" to quit'
            [ "$DRY" = 1 ] || { for _ in 1 2 3 4 5 6 7 8 9 10; do pgrep -xq "Microsoft PowerPoint" || break; sleep 1; done; }
        else
            warn "PowerPoint left running; add-in not installed."; IGUANA=0
        fi
    fi
fi
if [ "$IGUANA" = 1 ]; then
    # 3. back up the current add-in(s) and copy this build in
    run mkdir -p "$ADDINS"
    if [ -f "$ADDINS/IguanaTex_v1_62_1.ppam" ] && cmp -s "$PPAM" "$ADDINS/IguanaTex_v1_62_1.ppam"; then
        ok "auto-regenerate add-in already installed"
    else
        BK="$HOME/Library/Group Containers/UBF8T346G9.Office/IguanaTex-backup-$STAMP"
        for f in "$ADDINS"/IguanaTex*.ppam; do
            [ -e "$f" ] || continue
            run mkdir -p "$BK"; run mv "$f" "$BK/"; warn "previous $(basename "$f") moved to $BK"
        done
        run cp "$PPAM" "$ADDINS/IguanaTex_v1_62_1.ppam"
        ok "installed $ADDINS/IguanaTex_v1_62_1.ppam"
        say "     Next time PowerPoint starts, enable macros for IguanaTeX when asked. If the IguanaTeX tab is missing,"
        say "     add the file under Tools > PowerPoint Add-ins (+). Note: 'brew upgrade' of iguanatexmac would put the"
        say "     stock add-in back; re-run this script afterwards."
    fi
fi

say ""
say "Done. Skills: $(echo $SKILLS | sed 's/ /, /g'). Start a new Claude Code session so it picks them up,"
say "then ask e.g. \"convert talk.pptx to the IQ template\" or \"put this equation on slide 3 with IguanaTeX\"."
