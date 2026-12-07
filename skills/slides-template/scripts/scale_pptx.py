#!/usr/bin/env python3
"""Scale every length and font size in a .pptx by a factor (default 0.5): Keynote's 1920x1080-pt export -> PowerPoint's
standard 13.333x7.5 in (960x540 pt). Percentages, colours, crop rects and custom-geometry path units are left alone.
Notes pages keep their own size.  usage: scale_pptx.py IN.pptx OUT.pptx [factor]"""
import re, sys, zipfile
src, dst = sys.argv[1], sys.argv[2]
f = float(sys.argv[3]) if len(sys.argv) > 3 else 0.5
def sc(v): return str(int(round(int(v) * f)))
def attrs(tag, names):
    return re.sub(r'\b(%s)="(-?\d+)"' % "|".join(names), lambda m: f'{m.group(1)}="{sc(m.group(2))}"', tag)
RULES = [  # (element regex, attributes to scale)
    (r'<(?:a|p):(?:off|chOff)\b[^>]*>', ["x", "y"]),
    (r'<(?:a|p):(?:ext|chExt)\b[^>]*>', ["cx", "cy"]),
    (r'<p:sldSz\b[^>]*>', ["cx", "cy"]),
    (r'<a:ln\b[^>]*>', ["w"]),
    (r'<a:(?:rPr|defRPr|endParaRPr)\b[^>]*>', ["sz", "spc", "kern"]),
    (r'<a:(?:spcPts|buSzPts)\b[^>]*>', ["val"]),
    (r'<a:(?:lvl\dpPr|pPr|defPPr)\b[^>]*>', ["marL", "marR", "indent", "defTabSz"]),
    (r'<a:tab\b[^>]*>', ["pos"]),
    (r'<a:bodyPr\b[^>]*>', ["lIns", "tIns", "rIns", "bIns", "spcCol"]),
    (r'<a:(?:outerShdw|innerShdw|prstShdw|reflection|glow|softEdge)\b[^>]*>', ["dist", "blurRad", "rad"]),
]
zin = zipfile.ZipFile(src)
with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
    for it in zin.infolist():
        data = zin.read(it.filename)
        n = it.filename
        if n.endswith(".xml") and n.startswith("ppt/") and "notes" not in n:
            s = data.decode("utf-8")
            for rx, names in RULES:
                s = re.sub(rx, lambda m: attrs(m.group(0), names), s)
            data = s.encode("utf-8")
        zout.writestr(it, data)
