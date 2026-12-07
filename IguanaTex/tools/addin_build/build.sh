#!/bin/bash
# Rebuild the IguanaTex add-in (.ppam) from the VBA sources in this repo, without the VBA editor.
#
#   tools/addin_build/build.sh            build dist/IguanaTex_v1_62_1.ppam
#   tools/addin_build/build.sh --install  also quit PowerPoint and install it (Mac)
#
# Base file: the official v1.62.1 release .ppam (dist/IguanaTex_v1_62_1_ORIGINAL_backup.ppam).
# Module code is replaced by the repo's .bas/.cls/.frm code (form layouts are kept from the base),
# the compiled cache is dropped so PowerPoint recompiles from source, and customUI/ is used for the ribbon.
set -e
HERE="$(cd "$(dirname "$0")" && pwd)"; REPO="$(cd "$HERE/../.." && pwd)"
BASE="$REPO/dist/IguanaTex_v1_62_1_ORIGINAL_backup.ppam"; OUT="$REPO/dist/IguanaTex_v1_62_1.ppam"
ADDINS="$HOME/Library/Group Containers/UBF8T346G9.Office/User Content.localized/Add-Ins.localized"
[ -f "$BASE" ] || { echo "Missing $BASE (download IguanaTex_v1_62_1.ppam from the v1.62.1 release)"; exit 1; }
[ -x "$HERE/.venv/bin/python" ] || { python3 -m venv "$HERE/.venv" && "$HERE/.venv/bin/pip" -q install olefile; }
PY="$HERE/.venv/bin/python"; WORK="$(mktemp -d)"; trap 'rm -rf "$WORK"' EXIT
unzip -q -o "$BASE" ppt/vbaProject.bin -d "$WORK"
"$PY" -I "$HERE/build_vba.py" "$HERE" "$WORK/ppt/vbaProject.bin" "$REPO" "$WORK/vbaProject.new.bin"
"$PY" -I "$HERE/verify.py" "$HERE" "$WORK/ppt/vbaProject.bin" "$WORK/vbaProject.new.bin" "$REPO" | grep -E "identical|match|problems|MISMATCH"
"$PY" -I - "$BASE" "$OUT" "$WORK/vbaProject.new.bin" "$REPO" <<'PY'
import sys, zipfile
base, out, vba, repo = sys.argv[1:5]
repl = {'ppt/vbaProject.bin': vba, 'customUI/customUI.xml': repo + '/customUI/customUI.xml', 'customUI/customUI14.xml': repo + '/customUI/customUI14.xml'}
with zipfile.ZipFile(base) as zi, zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
    for info in zi.infolist():
        zo.writestr(info, open(repl[info.filename], 'rb').read() if info.filename in repl else zi.read(info.filename))
print('built', out)
PY
if [ "$1" = "--install" ]; then
    osascript -e 'tell application "Microsoft PowerPoint"' -e 'if (count of presentations) > 0 then error "Close your presentations first."' -e 'quit' -e 'end tell' 2>/dev/null || { pgrep -q -f "MacOS/Microsoft PowerPoint" && { echo "Close your presentations in PowerPoint, then run again."; exit 1; }; }
    for i in $(seq 1 20); do pgrep -q -f "MacOS/Microsoft PowerPoint" || break; /bin/sleep 1; done
    cp "$OUT" "$ADDINS/IguanaTex_v1_62_1.ppam" && echo "installed to $ADDINS (restart PowerPoint)"
fi
