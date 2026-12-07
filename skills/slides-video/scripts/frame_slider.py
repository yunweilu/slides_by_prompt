#!/usr/bin/env python3
"""A sweep as frame slides with an always-visible slider (PowerPoint's own video bar auto-hides; no file setting keeps it).

Slide SLIDE becomes frame 0 and frames 1 .. N-1 are inserted right after it as copies of it (same title, text and other
shapes); each shows one PNG. Under the picture, on every frame slide:
  ◀ ▶      previous / next slide (triangles, hyperlink jumps "previousslide" / "nextslide")
  ticks    one per frame, each a hyperlink to its frame slide; current one tall and dark, earlier ones light
  readout  LABEL of the current frame above its tick; first / last value at the ends
In slide show ← → also step one frame. A video on the slide (shape NAME_VIDEO) is removed with its media and timing.
Re-running on the same slide replaces the earlier frame set (shapes named "slider_frame …", "slider:…").

  python3 frame_slider.py DECK OUT --frames "DIR/frame_*.png" [--every 2] [--slide 6]
      [--value-regex "frame_([0-9.]+)\\.png"] [--label "ε_d/2π = {v:.2f} GHz"] [--ends "{v:.2f} GHz"]
      [--img-y 184] [--img-h 284] [--video-name husimi_sweep]

Values come from the file names (first group of --value-regex). Keep frames <= ~60: every frame is a slide with N
hyperlinks. Picture is centred; tick row x 150-810 pt at y 492.
"""
from __future__ import annotations

import argparse
import glob
import re
import zipfile
from pathlib import Path

EMU = 12700
FILES: list[Path] = []
EPS: list[float] = []
N = 0
LABEL, ENDS = "{v}", "{v}"
IMG_Y, IMG_H, IMG_W, IMG_X = 184, 284, 0, 0
X0, X1 = 150, 810                     # tick row
PITCH = 0.0
TICK_Y, TICK_H, CUR_H = 492, 14, 22
C_CUR, C_PAST, C_FUT, C_TXT = "1F4E79", "9DB3D1", "D9D9D9", "595959"


def e(v: float) -> int:
    return int(round(v * EMU))


def rect(sid, name, x, y, w, h, fill, rid=None, action=None, text=None, size=12, color="FFFFFF", bold=False,
         round_=False, line=None, geom=None, rot=0):
    link = ""
    if action:
        link = f'<a:hlinkClick r:id="{rid or ""}" action="{action}"/>'
    geom = geom or ("roundRect" if round_ else "rect")
    ln = f'<a:ln w="9525"><a:solidFill><a:srgbClr val="{line}"/></a:solidFill></a:ln>' if line else "<a:ln><a:noFill/></a:ln>"
    fillx = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    body = ('<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/>'
            + (f'<a:r><a:rPr lang="en-US" sz="{size * 100}" b="{int(bold)}" dirty="0"><a:solidFill><a:srgbClr val="{color}"/>'
               f'</a:solidFill></a:rPr><a:t>{text}</a:t></a:r>' if text else "")
            + '</a:p></p:txBody>')
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{name}">{link}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm{f' rot="{rot}"' if rot else ''}><a:off x="{e(x)}" y="{e(y)}"/><a:ext cx="{e(w)}" cy="{e(h)}"/></a:xfrm>'
            f'<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>{fillx}{ln}</p:spPr>{body}</p:sp>')


def readout(sid, name, xc, y, w, h, runs, size, color, algn="ctr"):
    x = min(max(xc - w / 2, 66), 894 - w)
    r = "".join(f'<a:r><a:rPr lang="en-US" sz="{size * 100}" {extra} dirty="0"><a:solidFill><a:srgbClr val="{color}"/>'
                f'</a:solidFill></a:rPr><a:t>{t}</a:t></a:r>' for t, extra in runs)
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{e(x)}" y="{e(y)}"/><a:ext cx="{e(w)}" cy="{e(h)}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/>'
            f'<a:p><a:pPr algn="{algn}"/>{r}</a:p></p:txBody></p:sp>')


def frame_shapes(k: int, img_rid: str, tick_rids: list[str]) -> str:
    sid = 100
    out = [f'<p:pic><p:nvPicPr><p:cNvPr id="{sid}" name="slider_frame {k}"/><p:cNvPicPr>'
           f'<a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{img_rid}"/>'
           f'<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="{e(IMG_X)}" y="{e(IMG_Y)}"/>'
           f'<a:ext cx="{e(IMG_W)}" cy="{e(IMG_H)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>']
    yc = TICK_Y + TICK_H / 2
    for j in range(N):
        sid += 1
        h = CUR_H if j == k else TICK_H
        col = C_CUR if j == k else (C_PAST if j < k else C_FUT)
        out.append(rect(sid, f"slider:tick {j}", X0 + j * PITCH + 1, yc - h / 2, PITCH - 2, h, col,
                        rid=tick_rids[j], action="ppaction://hlinksldjump"))
    sid += 1
    out.append(rect(sid, "slider:prev", X0 - 32, yc - 10, 20, 20, C_CUR,                     # triangle pointing left
                    action="ppaction://hlinkshowjump?jump=previousslide", geom="triangle", rot=16200000))
    sid += 1
    out.append(rect(sid, "slider:next", X1 + 12, yc - 10, 20, 20, C_CUR,                     # triangle pointing right
                    action="ppaction://hlinkshowjump?jump=nextslide", geom="triangle", rot=5400000))
    sid += 1
    out.append(readout(sid, "slider:readout", X0 + (k + 0.5) * PITCH, TICK_Y - 21, 130, 14,
                       [(LABEL.format(v=EPS[k]), 'b="1"')], 12, C_CUR))
    for v, xa in ((EPS[0], X0 + PITCH / 2), (EPS[-1], X1 - PITCH / 2)):
        sid += 1
        out.append(readout(sid, f"slider:end {v}", xa, TICK_Y + 18, 70, 12, [(ENDS.format(v=v), "")], 9, C_TXT))
    return "".join(out)


def main() -> None:
    global FILES, EPS, N, LABEL, ENDS, IMG_Y, IMG_H, IMG_W, IMG_X, PITCH
    ap = argparse.ArgumentParser()
    ap.add_argument("deck"), ap.add_argument("out")
    ap.add_argument("--frames", required=True)
    ap.add_argument("--every", type=int, default=1)
    ap.add_argument("--slide", type=int, default=6)
    ap.add_argument("--value-regex", default=r"([-+]?[0-9]*\.?[0-9]+)(?!.*[0-9])")
    ap.add_argument("--label", default="{v}")
    ap.add_argument("--ends", default="{v}")
    ap.add_argument("--img-y", type=float, default=184)
    ap.add_argument("--img-h", type=float, default=284)
    ap.add_argument("--video-name", default="video")
    a = ap.parse_args()
    FILES = sorted(Path(p) for p in glob.glob(a.frames))[::a.every]
    if not FILES:
        raise SystemExit(f"no frames match {a.frames}")
    EPS = [float(re.search(a.value_regex, f.name).group(1)) for f in FILES]
    N, LABEL, ENDS, IMG_Y, IMG_H = len(FILES), a.label, a.ends, a.img_y, a.img_h
    from PIL import Image  # noqa: PLC0415
    pw, ph = Image.open(FILES[0]).size
    IMG_W = round(IMG_H * pw / ph)
    IMG_X = (960 - IMG_W) // 2
    PITCH = (X1 - X0) / N
    deck, out, slide_no = a.deck, a.out, a.slide
    zin = zipfile.ZipFile(deck)
    files = {i.filename: zin.read(i.filename) for i in zin.infolist()}
    infos = {i.filename: i for i in zin.infolist()}
    pres = files["ppt/presentation.xml"].decode()
    prels = files["ppt/_rels/presentation.xml.rels"].decode()
    ids = re.findall(r'<p:sldId id="(\d+)" r:id="(rId\d+)"/>', pres)
    target = {m[0]: m[1] for m in re.findall(r'Id="(rId\d+)" Type="[^"]*/slide" Target="slides/([^"]+)"', prels)}
    order = [target[r] for _, r in ids]
    base_name = order[slide_no - 1]
    base = files[f"ppt/slides/{base_name}"].decode()
    brels = files[f"ppt/slides/_rels/{base_name}.rels"].decode()
    # remove the video (and an earlier frame set: shapes named slider_frame / slider:*), its rels and timing
    old_sets = [n for n in order if f"ppt/slides/{n}" in files and 'name="slider_frame ' in files[f"ppt/slides/{n}"].decode()]
    base = re.sub(rf'<p:pic>(?:(?!</p:pic>).)*?name="(?:{re.escape(a.video_name)}|slider_frame [^"]*)".*?</p:pic>', "", base, flags=re.S)
    base = re.sub(r'<p:sp><p:nvSpPr><p:cNvPr id="\d+" name="slider:.*?</p:sp>', "", base, flags=re.S)
    base = re.sub(r"<p:timing>.*?</p:timing>", "", base, flags=re.S)
    # keep every relationship the remaining shapes still use (IguanaTeX pictures + tags, images, links) and the layout
    used = set(re.findall(r'r:(?:id|embed|link)="(rId\d+)"', base))
    allr = re.findall(r"<Relationship [^>]*/>", brels)
    keep = [r for r in allr if "/slideLayout" in r or re.search(r'Id="(rId\d+)"', r).group(1) in used]
    dropped_media = {re.search(r'Target="../media/([^"]+)"', r).group(1) for r in allr
                     if r not in keep and "../media/" in r}
    rid0 = max([int(x) for x in re.findall(r'Id="rId(\d+)"', "".join(keep))] + [1]) + 1
    # slides of an earlier run after the base slide are replaced
    later = [n for n in old_sets if n != base_name]
    for n in later:
        files.pop(f"ppt/slides/{n}"), files.pop(f"ppt/slides/_rels/{n}.rels")
        r = [rr for rr, t in target.items() if t == n][0]
        pres = re.sub(rf'<p:sldId id="\d+" r:id="{r}"/>', "", pres)
        prels = re.sub(rf'<Relationship Id="{r}"[^>]*/>', "", prels)
        files["[Content_Types].xml"] = re.sub(rf'<Override PartName="/ppt/slides/{n}"[^>]*/>', "",
                                              files["[Content_Types].xml"].decode()).encode()
    # new slide files
    nums = [int(m) for m in re.findall(r"^ppt/slides/slide(\d+)\.xml$", "\n".join(files), re.M)]
    nxt = max(nums) + 1
    names = [base_name] + [f"slide{nxt + i}.xml" for i in range(N - 1)]
    rid_max = max(int(x) for x in re.findall(r'Id="rId(\d+)"', prels))
    sid_max = max(int(x) for x in re.findall(r'<p:sldId id="(\d+)"', pres))
    base_rid = [r for r, t in target.items() if t == base_name][0]
    new_ids, ct = "", files["[Content_Types].xml"].decode()
    for i, n in enumerate(names[1:]):
        rid_max += 1
        sid_max += 1
        prels = prels.replace("</Relationships>", f'<Relationship Id="rId{rid_max}" Type="http://schemas.openxmlformats.org/'
                              f'officeDocument/2006/relationships/slide" Target="slides/{n}"/></Relationships>')
        new_ids += f'<p:sldId id="{sid_max}" r:id="rId{rid_max}"/>'
        ct = ct.replace("</Types>", f'<Override PartName="/ppt/slides/{n}" ContentType="application/vnd.openxmlformats-'
                        f'officedocument.presentationml.slide+xml"/></Types>')
    pres = re.sub(rf'(<p:sldId id="\d+" r:id="{base_rid}"/>)', lambda m: m.group(1) + new_ids, pres)
    tag_no = max([int(x) for x in re.findall(r"^ppt/tags/tag(\d+)\.xml$", "\n".join(files), re.M)] + [0])
    for k, n in enumerate(names):
        img = f"slider_frame_{k:03d}{FILES[k].suffix}"
        files[f"ppt/media/{img}"] = FILES[k].read_bytes()
        rels = []
        for r in keep:                       # copies get their own tag parts (IguanaTeX edits tags per shape)
            m = re.search(r'Target="../tags/(tag\d+\.xml)"', r)
            if m and k > 0:
                tag_no += 1
                files[f"ppt/tags/tag{tag_no}.xml"] = files[f"ppt/tags/{m.group(1)}"]
                ct = ct.replace("</Types>", f'<Override PartName="/ppt/tags/tag{tag_no}.xml" ContentType="application/'
                                f'vnd.openxmlformats-officedocument.presentationml.tags+xml"/></Types>')
                r = r.replace(m.group(1), f"tag{tag_no}.xml")
            rels.append(r)
        rels.append(f'<Relationship Id="rId{rid0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
                    f'image" Target="../media/{img}"/>')
        tick_rids = []
        for j in range(N):
            tick_rids.append(f"rId{rid0 + 1 + j}")
            rels.append(f'<Relationship Id="rId{rid0 + 1 + j}" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                        f'relationships/slide" Target="{names[j]}"/>')
        files[f"ppt/slides/_rels/{n}.rels"] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
                                               'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                               + "".join(rels) + "</Relationships>").encode()
        files[f"ppt/slides/{n}"] = base.replace("</p:spTree>", frame_shapes(k, f"rId{rid0}", tick_rids)
                                                + "</p:spTree>").encode()
    # parts no longer referenced: the video's media, frames and tag copies of an earlier run
    allrels = "".join(v.decode() for f, v in files.items() if f.endswith(".rels"))
    for f in list(files):
        m = re.match(r"ppt/(media|tags)/(.+)$", f)
        if m and f"../{m.group(1)}/{m.group(2)}" not in allrels and (
                m.group(1) == "tags" or m.group(2) in dropped_media or m.group(2).startswith("slider_frame_")):
            files.pop(f)
            if m.group(1) == "tags":
                ct = re.sub(rf'<Override PartName="/ppt/tags/{re.escape(m.group(2))}"[^>]*/>', "", ct)
    files["ppt/presentation.xml"] = pres.encode()
    files["ppt/_rels/presentation.xml.rels"] = prels.encode()
    files["[Content_Types].xml"] = ct.encode()
    app = files["docProps/app.xml"].decode()
    files["docProps/app.xml"] = re.sub(r"<Slides>\d+</Slides>", f"<Slides>{len(re.findall('<p:sldId ', pres))}</Slides>",
                                       app).encode()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(infos.get("[Content_Types].xml", "[Content_Types].xml"), files.pop("[Content_Types].xml"))
        for f, v in files.items():
            z.writestr(infos.get(f, zipfile.ZipInfo(f, date_time=(2026, 12, 1, 0, 0, 0))), v,
                       compress_type=zipfile.ZIP_STORED if f.endswith(".png") else zipfile.ZIP_DEFLATED)
    print(f"slide {slide_no} = {base_name} -> {N} frame slides ({names[0]} .. {names[-1]}), "
          f"{EPS[0]} .. {EPS[-1]}; removed the video's media {sorted(dropped_media)}")


if __name__ == "__main__":
    main()
