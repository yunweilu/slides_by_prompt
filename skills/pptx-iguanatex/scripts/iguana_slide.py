#!/usr/bin/env python3
"""Put a diagram on one slide of an existing .pptx: native PowerPoint shapes (boxes, arrows, text) plus
IguanaTeX equation placeholders that IguanaTeX renders when the user selects them (or via its ribbon
"regenerate changed displays"). Nothing is rendered into the deck by this script.

  python3 iguana_slide.py SPEC.json DECK.pptx --slide 4 [--out OUT.pptx] [--preview PREVIEW.png]

Without --out the deck is overwritten in place (refused while PowerPoint holds the `~$` lock file; a backup goes to
$TMPDIR/iguana_slide_backups/). Every shape it makes is named "ig:<name>"; re-running replaces them, so iterate by
editing SPEC and re-running. Empty content placeholders on the slide are removed. Spec format: see SKILL.md.
Equation sizes are measured with latex + dvips + gs (IguanaTeX's default template), so x/y anchors can centre them.
"""
import argparse, hashlib, json, os, re, shutil, subprocess, sys, tempfile, time, zipfile
from xml.sax.saxutils import escape, quoteattr

E = 12700  # EMU per point
NOTE = ("IguanaTex equation. To edit: change the math in LATEXADDIN, set IGUANATEXSTATUS=pending, select this shape. "
        "IguanaTex recompiles it; don't render it yourself.")
PRE = "\\documentclass{article}\n\\usepackage{amsmath}\n%s\\pagestyle{empty}\n\\begin{document}\n\n"
POST = "\n\n\\end{document}"
CACHE = os.path.join(tempfile.gettempdir(), "iguana_slide_cache")


def attr(v):
    return quoteattr(v).replace("\n", "&#xA;")


def eq_doc(latex, color=None):
    body = latex if not color else "{\\color[HTML]{%s}%s}" % (color, latex)
    return PRE % ("\\usepackage{xcolor}\n" if color else "") + body + POST


def measure(doc):
    """Natural size (pt, at 10 pt font) of the compiled equation, plus a PNG for the preview."""
    os.makedirs(CACHE, exist_ok=True)
    k = hashlib.sha1(doc.encode()).hexdigest()[:16]
    base = os.path.join(CACHE, k)
    if not os.path.exists(base + ".json"):
        open(base + ".tex", "w").write(doc)
        r = subprocess.run(["latex", "-interaction=nonstopmode", "-halt-on-error", "-output-directory", CACHE, base + ".tex"],
                           capture_output=True, text=True)
        if r.returncode:
            err = [l for l in r.stdout.splitlines() if l.startswith("!")]
            sys.exit(f"LaTeX error in equation:\n{doc}\n{err}")
        subprocess.run(["dvips", "-q", "-E", base + ".dvi", "-o", base + ".eps"], capture_output=True)
        g = subprocess.run(["gs", "-q", "-dBATCH", "-dNOPAUSE", "-sDEVICE=bbox", base + ".eps"], capture_output=True, text=True).stderr
        x0, y0, x1, y1 = map(float, [l for l in g.splitlines() if "HiRes" in l][0].split()[1:])
        subprocess.run(["gs", "-q", "-dBATCH", "-dNOPAUSE", "-dEPSCrop", "-sDEVICE=pngalpha", "-r288",
                        "-sOutputFile=" + base + ".png", base + ".eps"], capture_output=True)
        json.dump([x1 - x0, y1 - y0], open(base + ".json", "w"))
    return json.load(open(base + ".json")), base + ".png"


# ---------- shape XML ----------
def runs_xml(text, size, color=None, bold=False):
    """text: str or list of str / [str, {b,i,color,size}]"""
    items = [text] if isinstance(text, str) else text
    out = []
    for it in items:
        t, o = (it, {}) if isinstance(it, str) else (it[0], it[1])
        c = o.get("color", color)
        fill = f'<a:solidFill><a:srgbClr val="{c}"/></a:solidFill>' if c else ""
        b = ' b="1"' if o.get("b", bold) else ""
        i = ' i="1"' if o.get("i") else ""
        out.append(f'<a:r><a:rPr lang="en-US" sz="{int(o.get("size", size) * 100)}"{b}{i} dirty="0">{fill}</a:rPr><a:t>{escape(t)}</a:t></a:r>')
    return "".join(out)


def body(s, default_anchor="ctr"):
    algn = {"l": "l", "c": "ctr", "r": "r"}[s.get("align", "c")]
    anchor = {"t": "t", "c": "ctr", "b": "b"}[s.get("anchor", default_anchor)]
    l, t, r, b = [int(v * E) for v in s.get("inset", [4, 4, 4, 4])]
    lines = s["lines"] if "lines" in s else [s.get("text", "")]
    paras = "".join(f'<a:p><a:pPr algn="{algn}"/>{runs_xml(ln, s.get("size", 18), s.get("color"), s.get("bold", False))}</a:p>' for ln in lines)
    return (f'<p:txBody><a:bodyPr wrap="square" lIns="{l}" tIns="{t}" rIns="{r}" bIns="{b}" anchor="{anchor}"><a:noAutofit/></a:bodyPr>'
            f'<a:lstStyle/>{paras}</p:txBody>')


def xfrm(x, y, w, h, flipH=False, flipV=False):
    f = (' flipH="1"' if flipH else "") + (' flipV="1"' if flipV else "")
    return f'<a:xfrm{f}><a:off x="{int(x * E)}" y="{int(y * E)}"/><a:ext cx="{int(w * E)}" cy="{int(h * E)}"/></a:xfrm>'


def build_shapes(spec):
    shapes, tags, preview = [], [], []
    nid = [900]

    def newid():
        nid[0] += 1
        return nid[0]

    for k, s in enumerate(spec["shapes"]):
        t = s["type"]
        name = "ig:" + s.get("name", f"{t}{k}")
        if t in ("box", "text"):
            x, y, w, h = s["x"], s["y"], s["w"], s["h"]
            if t == "box":
                geom = '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val %d"/></a:avLst></a:prstGeom>' % int(s.get("round", 0.08) * 100000)
                fill = f'<a:solidFill><a:srgbClr val="{s["fill"]}"/></a:solidFill>' if s.get("fill") else "<a:noFill/>"
                ln = f'<a:ln w="{int(s.get("lw", 1.5) * E)}"><a:solidFill><a:srgbClr val="{s.get("line", "595959")}"/></a:solidFill></a:ln>'
                nv = f'<p:cNvPr id="{newid()}" name="{escape(name)}"/><p:cNvSpPr/><p:nvPr/>'
                txt = body(s, "c")
            else:
                geom, fill, ln = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', "<a:noFill/>", ""
                nv = f'<p:cNvPr id="{newid()}" name="{escape(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/>'
                txt = body(dict({"inset": [0, 0, 0, 0]}, **s), "t")
            shapes.append(f'<p:sp><p:nvSpPr>{nv}</p:nvSpPr><p:spPr>{xfrm(x, y, w, h)}{geom}{fill}{ln}</p:spPr>{txt}</p:sp>')
            preview.append(dict(s, x=x, y=y, w=w, h=h))
        elif t in ("arrow", "line"):
            (x0, y0), (x1, y1) = s["from"], s["to"]
            head = '<a:tailEnd type="triangle" w="med" len="med"/>' if t == "arrow" else ""
            dash = f'<a:prstDash val="{s["dash"]}"/>' if s.get("dash") else ""
            shapes.append(f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{newid()}" name="{escape(name)}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>'
                          f'{xfrm(min(x0, x1), min(y0, y1), abs(x1 - x0), abs(y1 - y0), x1 < x0, y1 < y0)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
                          f'<a:ln w="{int(s.get("lw", 2) * E)}"><a:solidFill><a:srgbClr val="{s.get("color", "595959")}"/></a:solidFill>{dash}{head}</a:ln></p:spPr></p:cxnSp>')
            preview.append(s)
        elif t == "eq":
            size = s.get("size", 20)
            doc = eq_doc(s["latex"], s.get("color"))
            (nw, nh), png = measure(doc)
            w, h = nw * size / 10, nh * size / 10
            ax = s.get("anchor", "tl")  # t/m/b + l/c/r : which point of the equation sits at (x, y)
            x = s["x"] - {"l": 0, "c": w / 2, "r": w}[ax[1]]
            y = s["y"] - {"t": 0, "m": h / 2, "b": h}[ax[0]]
            tag = [("IGUANATEXSIZE", str(size)), ("IGUANATEXSTATUS", "pending"), ("LATEXADDIN", doc)]
            if "engine" in s:
                tag.append(("LATEXENGINEID", str(s["engine"])))
            rid = f"rIdIg{len(tags) + 1}"
            tags.append((rid, tag))
            shapes.append(f'<p:sp><p:nvSpPr><p:cNvPr id="{newid()}" name="{escape(name)}" descr={attr(NOTE)}/><p:cNvSpPr/>'
                          f'<p:nvPr><p:custDataLst><p:tags r:id="{rid}"/></p:custDataLst></p:nvPr></p:nvSpPr><p:spPr>{xfrm(x, y, w, h)}'
                          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="6350"><a:solidFill><a:srgbClr val="A6A6A6"/></a:solidFill>'
                          '<a:prstDash val="dash"/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>')
            preview.append(dict(s, x=x, y=y, w=w, h=h, png=png))
        else:
            sys.exit(f"unknown shape type {t}")
    return shapes, tags, preview


# ---------- package edit ----------
def slide_part(U, n):
    p = open(f"{U}/ppt/presentation.xml").read()
    rels = open(f"{U}/ppt/_rels/presentation.xml.rels").read()
    rid = re.findall(r'<p:sldId [^>]*r:id="(rId\d+)"', p)[n - 1]
    tgt = re.search(rf'<Relationship [^>]*Id="{rid}"[^>]*/>', rels).group(0)
    return re.search(r'Target="([^"]+)"', tgt).group(1).split("/")[-1]


def top_children(s):
    """Top-level child elements of <p:spTree> as raw strings (handles nested groups)."""
    start = s.index("<p:spTree>") + len("<p:spTree>"); end = s.rindex("</p:spTree>")
    tree, out, i = s[start:end], [], 0
    while i < len(tree):
        m = re.compile(r"<(p:\w+)[\s>/]").search(tree, i)
        if not m:
            break
        tag, depth, j = m.group(1), 0, m.start()
        while True:
            n = re.compile(rf"<{tag}[\s>/]|</{tag}>").search(tree, j)
            if tree[n.start():n.start() + 2] == "</":
                depth -= 1
            elif not tree[n.start():tree.index(">", n.start()) + 1].endswith("/>"):
                depth += 1
            j = n.end()
            if depth == 0:
                break
        out.append(tree[m.start():j])
        i = j
    return out


def edit(deck, out, slide_no, spec, replace_latex=False):
    U = tempfile.mkdtemp(prefix="iguana_slide_")
    zipfile.ZipFile(deck).extractall(U)
    sname = slide_part(U, slide_no)
    sp, rp = f"{U}/ppt/slides/{sname}", f"{U}/ppt/slides/_rels/{sname}.rels"
    s, r = open(sp).read(), open(rp).read()
    # remove our earlier shapes (and their tag parts) and empty content placeholders
    def is_latex(b):
        for rid in re.findall(r'<p:tags r:id="(rId\w+)"/>', b):
            m = re.search(rf'<Relationship Id="{rid}"[^>]*Target="([^"]+)"/>', r)
            if m and "LATEXADDIN" in open(os.path.normpath(os.path.join(f"{U}/ppt/slides", m.group(1)))).read():
                return True
        return False

    for b in top_children(s):
        head = b[:600]
        mine = re.search(r'<p:cNvPr id="\d+" name="(ig:[^"]*|IguanaTex Placeholder[^"]*)"', head)
        ph = re.search(r"<p:ph\b([^>]*)>", head)
        empty_ph = bool(ph) and "<a:t>" not in b and "<p:pic" not in b[:10] and not re.search(r'type="(title|ctrTitle|subTitle|dt|ftr|sldNum)"', ph.group(1))
        if mine or empty_ph or (replace_latex and is_latex(b)):
            for rid in re.findall(r'<p:tags r:id="(rId\w+)"/>', b):
                m = re.search(rf'<Relationship Id="{rid}"[^>]*Target="([^"]+)"/>', r)
                if m:
                    part = os.path.normpath(os.path.join(f"{U}/ppt/slides", m.group(1)))
                    if os.path.exists(part):
                        os.remove(part)
                    r = r.replace(m.group(0), "")
            s = s.replace(b, "", 1)
    shapes, tags, preview = build_shapes(spec)
    s = s.replace("</p:spTree>", "".join(shapes) + "</p:spTree>", 1)
    os.makedirs(f"{U}/ppt/tags", exist_ok=True)
    used = {int(x) for x in re.findall(r"tag(\d+)\.xml", " ".join(os.listdir(f"{U}/ppt/tags")))}
    n = 0
    for rid, tag in tags:
        n += 1
        while n in used:
            n += 1
        open(f"{U}/ppt/tags/tag{n}.xml", "w").write(
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:tagLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            + "".join(f'<p:tag name="{a}" val={attr(v)}/>' for a, v in tag) + "</p:tagLst>")
        r = r.replace("</Relationships>", f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags" Target="../tags/tag{n}.xml"/></Relationships>')
    ct = open(f"{U}/[Content_Types].xml").read()
    ct = re.sub(r'<Override PartName="/ppt/tags/tag\d+\.xml"[^>]*/>', "", ct)
    for f in sorted(os.listdir(f"{U}/ppt/tags")):
        ct = ct.replace("</Types>", f'<Override PartName="/ppt/tags/{f}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tags+xml"/></Types>')
    if not os.listdir(f"{U}/ppt/tags"):
        os.rmdir(f"{U}/ppt/tags")
    open(sp, "w").write(s); open(rp, "w").write(r); open(f"{U}/[Content_Types].xml", "w").write(ct)
    tmp = out + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(f"{U}/[Content_Types].xml", "[Content_Types].xml")
        for root, _, files in os.walk(U):
            for f in files:
                full = os.path.join(root, f); arc = os.path.relpath(full, U)
                if arc != "[Content_Types].xml":
                    z.write(full, arc)
    shutil.rmtree(U)
    return tmp, preview, len(tags)


def draw_preview(preview, title, path):
    from PIL import Image, ImageDraw, ImageFont
    K = 2
    im = Image.new("RGB", (960 * K, 540 * K), "white"); d = ImageDraw.Draw(im)
    font = lambda sz, b=False: ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial%s.ttf" % (" Bold" if b else ""), int(sz * K))
    hexc = lambda c, dflt=(0, 0, 0): tuple(int(c[i:i + 2], 16) for i in (0, 2, 4)) if c else dflt
    if title:
        d.text((66 * K, 60 * K), title, fill="black", font=font(40))
    for s in preview:
        t = s["type"]
        if t in ("arrow", "line"):
            (x0, y0), (x1, y1) = s["from"], s["to"]
            c = hexc(s.get("color"), (89, 89, 89))
            d.line([x0 * K, y0 * K, x1 * K, y1 * K], fill=c, width=int(s.get("lw", 2) * K))
            if t == "arrow":
                d.ellipse([x1 * K - 6, y1 * K - 6, x1 * K + 6, y1 * K + 6], fill=c)
            continue
        x, y, w, h = s["x"] * K, s["y"] * K, s["w"] * K, s["h"] * K
        if t == "eq":
            e = Image.open(s["png"]).convert("RGBA").resize((int(w), int(h))); im.paste(e, (int(x), int(y)), e); continue
        if t == "box":
            d.rounded_rectangle([x, y, x + w, y + h], radius=10, fill=hexc(s.get("fill"), (255, 255, 255)),
                                outline=hexc(s.get("line"), (89, 89, 89)), width=3)
        items = s.get("text", "")
        items = [items] if isinstance(items, str) else items
        segs = [(it, {}) if isinstance(it, str) else (it[0], it[1]) for it in items]
        sz = s.get("size", 18)
        widths = [d.textlength(tx, font=font(o.get("size", sz), o.get("b", s.get("bold", False)))) for tx, o in segs]
        tw = sum(widths)
        il, it_, ir, ib = [v * K for v in s.get("inset", [4, 4, 4, 4] if t == "box" else [0, 0, 0, 0])]
        al = s.get("align", "c")
        tx = x + il if al == "l" else (x + w - ir - tw if al == "r" else x + (w - tw) / 2)
        an = s.get("anchor", "c" if t == "box" else "t")
        ty = y + it_ if an == "t" else (y + h - ib - sz * K if an == "b" else y + (h - sz * K) / 2)
        for (txt, o), wd in zip(segs, widths):
            d.text((tx, ty), txt, fill=hexc(o.get("color", s.get("color"))), font=font(o.get("size", sz), o.get("b", s.get("bold", False))))
            tx += wd
    im.save(path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("spec"); ap.add_argument("deck"); ap.add_argument("--slide", type=int, required=True)
    ap.add_argument("--out"); ap.add_argument("--preview")
    ap.add_argument("--replace-latex", action="store_true", help="also delete every existing IguanaTeX display on the slide")
    a = ap.parse_args()
    spec = json.load(open(a.spec))
    deck = os.path.abspath(a.deck)
    lock = os.path.join(os.path.dirname(deck), "~$" + os.path.basename(deck))
    out = os.path.abspath(a.out) if a.out else deck
    if out == deck and os.path.exists(lock):
        sys.exit(f"REFUSED: {os.path.basename(deck)} is open in PowerPoint ({lock} exists). Ask the user to close it "
                 "(saving their changes) and re-run; the edit is rebuilt on the saved version.")
    before = os.path.getmtime(deck)
    tmp, preview, ntags = edit(deck, out, a.slide, spec, a.replace_latex)
    if a.preview:
        title = None
        try:
            z = zipfile.ZipFile(deck)
            p = z.read("ppt/presentation.xml").decode(); rels = z.read("ppt/_rels/presentation.xml.rels").decode()
            rid = re.findall(r'<p:sldId [^>]*r:id="(rId\d+)"', p)[a.slide - 1]
            tgt = re.search(r'Target="([^"]+)"', re.search(rf'<Relationship [^>]*Id="{rid}"[^>]*/>', rels).group(0)).group(1)
            x = z.read("ppt/" + tgt).decode()
            m = re.search(r'<p:ph type="(?:title|ctrTitle)"/>.*?</p:sp>', x, flags=re.S)
            title = "".join(re.findall(r"<a:t>([^<]*)</a:t>", m.group(0))) if m else None
        except Exception:
            pass
        draw_preview(preview, title, a.preview)
    if out == deck:
        if os.path.exists(lock) or os.path.getmtime(deck) != before:
            os.remove(tmp); sys.exit("REFUSED: the deck changed or was opened while building; re-run.")
        bdir = os.path.join(tempfile.gettempdir(), "iguana_slide_backups"); os.makedirs(bdir, exist_ok=True)
        bak = os.path.join(bdir, time.strftime("%Y%m%d-%H%M%S-") + os.path.basename(deck))
        shutil.copy2(deck, bak)
        print("backup:", bak)
    os.replace(tmp, out)
    print(f"wrote {out}: slide {a.slide}, {len(spec['shapes'])} shapes, {ntags} IguanaTeX placeholders"
          + (f"; preview {a.preview}" if a.preview else ""))


if __name__ == "__main__":
    main()
