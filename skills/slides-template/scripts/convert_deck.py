#!/usr/bin/env python3
"""Restyle an existing 16:9 deck into the IQ / UdeS template without losing its content.

usage: uv run --no-project --with python-pptx python convert_deck.py SRC.pptx OUT.pptx [--no-cover] [--no-end] [--no-shift]

- First slide with a (center) title layout -> template cover (its title / subtitle lines replace the template text
  when non-empty; otherwise the template's "A nice title" / "Authors list" text stays for the user to fill).
- Last slide -> template end slide when its title is empty or Summary / Conclusion(s) / Outlook; its body paragraphs
  become the white bullets (empty -> one empty bullet).
- Every other slide is copied whole onto the template's blank "Vierge" layout: pictures, IguanaTeX displays and their
  tag parts, video/audio + timing (seek bookmarks), connectors, groups, notes. Then
    title placeholder  -> template title box (Helvetica Neue Bold 29, gray #4F5B5F, centred, top), runs kept
                          (italic / bold / superscript survive; sizes and colours dropped),
    body placeholders  -> template body box (Helvetica Neue Light 19.5, black) at the same place, bullets kept,
    other shapes       -> untouched; theme-font text becomes Helvetica Neue automatically.
  Content is moved up into the space freed by the shorter title: top of the content goes to y = 68 pt
  (shift at most 80 pt, never down). --no-shift keeps original positions.
"""
import copy, os, posixpath, re, sys
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.oxml.ns import qn
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "..", "assets", "IQ_template.pptx")
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
KEEP_RPR = ("lang", "b", "i", "u", "strike", "baseline", "cap")
END_TITLES = re.compile(r"^\s*(summary|conclusions?|outlook|thank you|merci)\s*$", re.I)


def ph_type(sh):
    ph = sh.find(".//" + qn("p:ph"))
    if ph is None:
        return None
    return ph.get("type", "obj")


def clean_runs(src_p, dst_p):
    """Copy runs/line breaks of src paragraph into dst paragraph with only character-style attributes."""
    for child in src_p:
        tag = child.tag
        if tag in (qn("a:r"), qn("a:fld")):
            r = dst_p.makeelement(qn("a:r"), {})
            src_rpr = child.find(qn("a:rPr"))
            rpr = r.makeelement(qn("a:rPr"), {})
            if src_rpr is not None:
                for k in KEEP_RPR:
                    if src_rpr.get(k) is not None:
                        rpr.set(k, src_rpr.get(k))
            r.append(rpr)
            t = r.makeelement(qn("a:t"), {})
            t.text = (child.find(qn("a:t")).text or "") if child.find(qn("a:t")) is not None else ""
            r.append(t)
            dst_p.append(r)
        elif tag == qn("a:br"):
            dst_p.append(dst_p.makeelement(qn("a:br"), {}))


def fill_text(txbody, src_ps, bullets=None, spc_bef=None):
    """Replace txbody paragraphs by src paragraphs (cleaned runs). bullets: None keep, True/False force."""
    for p in txbody.findall(qn("a:p")):
        txbody.remove(p)
    for sp in src_ps:
        p = txbody.makeelement(qn("a:p"), {})
        ppr = p.makeelement(qn("a:pPr"), {})
        lvl = int(sp.find(qn("a:pPr")).get("lvl", "0")) if sp.find(qn("a:pPr")) is not None else 0
        has_text = "".join(t.text or "" for t in sp.iter(qn("a:t"))).strip() != ""
        if lvl:
            ppr.set("lvl", str(lvl))
        if bullets is not None:
            if bullets and has_text:
                ppr.set("marL", str(Pt(14 * (lvl + 1)))); ppr.set("indent", str(-Pt(14)))
                ppr.append(ppr.makeelement(qn("a:buSzPct"), {"val": "80000"}))
                ppr.append(ppr.makeelement(qn("a:buChar"), {"char": "•" if lvl == 0 else "–"}))
            else:
                ppr.set("marL", "0"); ppr.set("indent", "0")
                ppr.append(ppr.makeelement(qn("a:buNone"), {}))
        if spc_bef is not None:
            sb = ppr.makeelement(qn("a:spcBef"), {})
            sb.append(sb.makeelement(qn("a:spcPts"), {"val": str(spc_bef)}))
            ppr.insert(0, sb)
        p.append(ppr)
        clean_runs(sp, p)
        txbody.append(p)


def src_paragraphs(sh):
    tb = sh.find(qn("p:txBody"))
    return [] if tb is None else tb.findall(qn("a:p"))


def text_of(ps):
    return "".join(t.text or "" for p in ps for t in p.iter(qn("a:t"))).strip()


def xfrm_off(el):
    """a:off of a top-level shape (sp, pic, cxnSp, grpSp, graphicFrame), or None."""
    for path in (("p:spPr", "a:xfrm", "a:off"), ("p:grpSpPr", "a:xfrm", "a:off"), ("p:xfrm", "a:off")):
        off = el.find("/".join(qn(t) for t in path))
        if off is not None:
            return off
    return None


class Copier:
    """Copies related parts of source slides into the destination package (deduplicated, non-colliding names)."""

    def __init__(self, prs):
        self.prs = prs
        self.pkg = prs.part.package
        self.names = {str(p.partname) for p in self.pkg.iter_parts()}
        self.cache = {}

    def part_for(self, src_part):
        key = id(src_part)
        if key in self.cache:
            return self.cache[key]
        name = str(src_part.partname)
        if name in self.names:
            d, b = posixpath.split(name)
            stem, ext = posixpath.splitext(b)
            k = 1
            while f"{d}/{stem}_s{k}{ext}" in self.names:
                k += 1
            name = f"{d}/{stem}_s{k}{ext}"
        self.names.add(name)
        new = Part(PackURI(name), src_part.content_type, self.pkg, src_part.blob)
        self.cache[key] = new
        return new

    def copy_rels(self, src_slide_part, dst_slide_part):
        rmap = {}
        for rid, rel in src_slide_part.rels.items():
            if rel.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
                continue
            if rel.is_external:
                rmap[rid] = dst_slide_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            else:
                rmap[rid] = dst_slide_part.relate_to(self.part_for(rel.target_part), rel.reltype)
        return rmap


def remap_rids(el, rmap):
    for e in el.iter():
        for k, v in list(e.attrib.items()):
            if k.startswith("{%s}" % R_NS) and v in rmap:
                e.set(k, rmap[v])


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    flags = {a for a in sys.argv[1:] if a.startswith("--")}
    src_path, out = args
    src = Presentation(src_path)
    prs = Presentation(TEMPLATE)
    cover, gray, blue, end = list(prs.slides)
    shp = lambda s, name: next(x for x in s.shapes if x.name == name)
    t_proto = shp(gray, "My results")._element
    b_proto = shp(gray, "Gray title. Some great results and ideas.")._element
    copier = Copier(prs)

    sslides = list(src.slides)
    use_cover = use_end = False
    if "--no-cover" not in flags and sslides and any(
            ph_type(s._element) in ("ctrTitle", "subTitle") for s in sslides[0].shapes):
        use_cover = True
        s0 = sslides.pop(0)
        title = next((x for x in s0.shapes if ph_type(x._element) in ("ctrTitle", "title")), None)
        sub = next((x for x in s0.shapes if ph_type(x._element) in ("subTitle", "body", "obj")), None)
        if title is not None and text_of(src_paragraphs(title._element)):
            fill_text(shp(cover, "A nice title").text_frame._txBody, src_paragraphs(title._element))
        if sub is not None and text_of(src_paragraphs(sub._element)):
            fill_text(shp(cover, "Authors list…").text_frame._txBody, src_paragraphs(sub._element))
    if "--no-end" not in flags and sslides:
        sl = sslides[-1]
        title = next((x for x in sl.shapes if ph_type(x._element) in ("title", "ctrTitle")), None)
        ttext = text_of(src_paragraphs(title._element)) if title is not None else ""
        others = [x for x in sl.shapes if not (x.is_placeholder and ph_type(x._element) in ("title", "ctrTitle", "body", "obj"))]
        if (ttext == "" or END_TITLES.match(ttext)) and not others:
            use_end = True
            sslides.pop()
            if ttext:
                fill_text(shp(end, "Summary").text_frame._txBody, src_paragraphs(title._element))
            body = next((x for x in sl.shapes if ph_type(x._element) in ("body", "obj")), None)
            bps = src_paragraphs(body._element) if body is not None else []
            eb = shp(end, "What a great talk!").text_frame._txBody
            if text_of(bps):
                proto = copy.deepcopy(eb.find(qn("a:p")))
                for p in eb.findall(qn("a:p")):
                    eb.remove(p)
                for sp in bps:
                    p = copy.deepcopy(proto)
                    for r in p.findall(qn("a:r")):
                        p.remove(r)
                    clean_runs(sp, p)
                    eb.append(p)
            else:
                for r in eb.iter(qn("a:t")):
                    r.text = ""

    for s in sslides:
        new = prs.slides.add_slide(gray.slide_layout)
        tree = new.shapes._spTree
        for ph in list(new.placeholders):
            tree.remove(ph._element)
        rmap = copier.copy_rels(s.part, new.part)
        srctree = s.shapes._spTree
        max_id = max([int(e.get("id")) for e in srctree.iter(qn("p:cNvPr"))] + [1])
        title_el = None
        shifted = []
        for child in srctree:
            if child.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
                continue
            el = copy.deepcopy(child)
            remap_rids(el, rmap)
            pt = ph_type(child)
            if pt in ("title", "ctrTitle"):
                ps = src_paragraphs(child)
                if not text_of(ps):
                    continue
                t = copy.deepcopy(t_proto)
                max_id += 1
                t.find(".//" + qn("p:cNvPr")).set("id", str(max_id))
                t.find(".//" + qn("p:cNvPr")).set("name", "Title")
                fill_text(t.find(qn("p:txBody")), ps)
                tree.append(t)
                title_el = t
                continue
            if pt is not None:  # body / content / subtitle placeholder -> template body text box
                ps = src_paragraphs(child)
                if not text_of(ps):
                    continue
                srcshape = next(x for x in s.shapes if x._element is child)
                b = copy.deepcopy(b_proto)
                b.find(".//" + qn("p:cNvPr")).set("id", child.find(".//" + qn("p:cNvPr")).get("id"))
                b.find(".//" + qn("p:cNvPr")).set("name", "Body")
                off = b.find(".//" + qn("a:off")); ext = b.find(".//" + qn("a:ext"))
                off.set("x", str(srcshape.left)); off.set("y", str(srcshape.top))
                ext.set("cx", str(srcshape.width)); ext.set("cy", str(srcshape.height))
                bp = b.find(".//" + qn("a:bodyPr"))
                bp.set("wrap", "square"); bp.set("anchor", "t")
                for e in list(bp):
                    bp.remove(e)
                bullets = any(p.find(qn("a:pPr")) is None or p.find(qn("a:pPr")).find(qn("a:buNone")) is None for p in ps)
                fill_text(b.find(qn("p:txBody")), ps, bullets=bullets, spc_bef=1200)
                for sb in b.find(qn("p:txBody")).find(qn("a:lstStyle")).iter(qn("a:spcPts")):
                    sb.set("val", "1200")
                tree.append(b)
                shifted.append(b)
                continue
            tree.append(el)
            shifted.append(el)
        # move content up into the room freed by the template's short title
        if "--no-shift" not in flags:
            offs = [o for o in (xfrm_off(e) for e in shifted) if o is not None]
            if offs:
                top = min(int(o.get("y")) for o in offs)
                dy = max(0, min(int(Pt(80)), top - int(Pt(68))))
                for o in offs:
                    o.set("y", str(int(o.get("y")) - dy))
        # slide-level extras: transition, timing (video bookmarks), extLst
        sld = new._element
        for child in s._element:
            if child.tag in (qn("p:cSld"), qn("p:clrMapOvr")):
                continue
            el = copy.deepcopy(child)
            remap_rids(el, rmap)
            sld.append(el)
        if s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip():
            new.notes_slide.notes_text_frame.text = s.notes_slide.notes_text_frame.text

    lst = prs.slides._sldIdLst
    ids = list(lst)
    drop = [ids[1], ids[2]] + ([] if use_cover else [ids[0]]) + ([] if use_end else [ids[3]])
    for sid in drop:
        prs.part.drop_rel(sid.get(qn("r:id")))
        lst.remove(sid)
    if use_end:
        lst.remove(ids[3]); lst.append(ids[3])
    prs.save(out)
    os.chmod(out, 0o644)
    print(f"wrote {out}: {len(prs.slides)} slides (cover={use_cover}, end={use_end})")


if __name__ == "__main__":
    main()
