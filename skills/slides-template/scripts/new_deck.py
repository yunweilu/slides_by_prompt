#!/usr/bin/env python3
"""Build a new deck from the IQ / UdeS template (assets/IQ_template.pptx, 13.333x7.5 in) and an outline JSON.

usage: uv run --no-project --with python-pptx python new_deck.py SPEC.json OUT.pptx

SPEC = {
  "cover":  {"title": "...", "lines": ["Authors", "Institut quantique et Département de physique",
                                       "Université de Sherbrooke"]},           # optional, default template text
  "slides": [{"title": "...", "color": "gray" | "blue",                         # title colour, default gray
              "body": ["paragraph", ...], "bullets": false}],                   # body optional (figure slides)
  "end":    {"title": "Summary", "bullets": ["...", ...]}                       # optional; omit = no end slide
}
Content slides copy the template's title box (Helvetica Neue Bold 29 pt, centred, top) and body style (Helvetica Neue
Light 19.5 pt, black); the body box is moved to the top of the free area (x 57 pt, y 75 pt, 846 x 440 pt).
"""
import copy, json, os, sys
from pptx import Presentation
from pptx.util import Pt
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "..", "assets", "IQ_template.pptx")
COLORS = {"gray": "4F5B5F", "blue": "40428E"}


def set_lines(shape, lines, bullets=None):
    """Replace the text of a shape by one paragraph per line, keeping the first paragraph's formatting."""
    tb = shape.text_frame._txBody
    ps = tb.findall(qn("a:p"))
    proto = ps[0]
    for p in ps:
        tb.remove(p)
    for line in lines:
        p = copy.deepcopy(proto)
        rs = p.findall(qn("a:r"))
        for r in rs[1:]:
            p.remove(r)
        rs[0].find(qn("a:t")).text = line
        if bullets is not None:
            ppr = p.find(qn("a:pPr"))
            if ppr is None:
                ppr = p.makeelement(qn("a:pPr"), {})
                p.insert(0, ppr)
            for el in list(ppr):
                if el.tag in (qn("a:buNone"), qn("a:buChar"), qn("a:buSzPct")):
                    ppr.remove(el)
            if bullets:
                ppr.set("marL", str(Pt(14))); ppr.set("indent", str(-Pt(14)))
                ppr.append(ppr.makeelement(qn("a:buSzPct"), {"val": "80000"}))
                ppr.append(ppr.makeelement(qn("a:buChar"), {"char": "•"}))
            else:
                ppr.append(ppr.makeelement(qn("a:buNone"), {}))
        tb.append(p)


def title_color(shape, hexcol):
    for clr in shape.text_frame._txBody.iter(qn("a:srgbClr")):
        clr.set("val", hexcol)
        return


def main(spec_path, out):
    spec = json.load(open(spec_path))
    prs = Presentation(TEMPLATE)
    cover, gray, blue, end = list(prs.slides)
    shp = lambda s, name: next(x for x in s.shapes if x.name == name)

    if "cover" in spec:
        c = spec["cover"]
        if "title" in c:
            set_lines(shp(cover, "A nice title"), [c["title"]])
        if "lines" in c:
            set_lines(shp(cover, "Authors list…"), c["lines"])

    t_proto = shp(gray, "My results")._element
    b_proto = shp(gray, "Gray title. Some great results and ideas.")._element
    for sd in spec.get("slides", []):
        s = prs.slides.add_slide(gray.slide_layout)
        for ph in list(s.placeholders):
            ph._element.getparent().remove(ph._element)
        t = copy.deepcopy(t_proto); s.shapes._spTree.append(t)
        title = s.shapes[-1]; title.name = "Title"
        set_lines(title, [sd.get("title", "")])
        title_color(title, COLORS.get(sd.get("color", "gray"), sd.get("color", "4F5B5F")))
        if sd.get("body"):
            b = copy.deepcopy(b_proto); s.shapes._spTree.append(b)
            body = s.shapes[-1]; body.name = "Body"
            body.left, body.top, body.width, body.height = Pt(57), Pt(75), Pt(846), Pt(440)
            bp = body.text_frame._txBody.find(qn("a:bodyPr"))
            bp.set("wrap", "square"); bp.set("anchor", "t")
            for el in list(bp):
                bp.remove(el)  # no autofit: keep the box where it is
            for sp in body.text_frame._txBody.iter(qn("a:spcPts")):
                sp.set("val", "1200")  # template box has 80 pt space-before (single line there); 12 pt between paras
            set_lines(body, sd["body"], bullets=bool(sd.get("bullets")))

    if "end" in spec:
        e = spec["end"]
        if "title" in e:
            set_lines(shp(end, "Summary"), [e["title"]])
        if e.get("bullets"):
            set_lines(shp(end, "What a great talk!"), e["bullets"])

    # drop the two example content slides (and the end slide if not wanted); move the end slide last
    lst = prs.slides._sldIdLst
    ids = list(lst)
    drop = [ids[1], ids[2]] + ([] if "end" in spec else [ids[3]])
    for sid in drop:
        prs.part.drop_rel(sid.get(qn("r:id")))
        lst.remove(sid)
    if "end" in spec:
        lst.remove(ids[3]); lst.append(ids[3])
    prs.save(out)
    os.chmod(out, 0o644)
    print(f"wrote {out}: {len(prs.slides)} slides")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
