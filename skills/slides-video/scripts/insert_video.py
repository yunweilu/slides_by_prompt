#!/usr/bin/env python3
"""Put an MP4 on a slide of an existing deck (or replace the one already there), with seek-bar bookmarks and media
controls switched on for slide show.

  uv run --no-project --with python-pptx python insert_video.py DECK OUT VIDEO.mp4 POSTER.png --slide N
      --box X Y W H            points on the 960 x 540 slide; W or H = 0: from the other and the video's aspect
      [--name NAME]            shape name (default "video"); an existing picture/video shape of that name is replaced
                               (media + poster swapped, geometry kept unless --box is given)
      [--bookmarks "label=seconds,label=seconds,..."]

New video: python-pptx `add_movie` (writes media + video rels, mp4 content type and a play-on-click timing node).
Replacement and bookmarks are zip-level edits (python-pptx has no API for them):
  bookmarks  <p14:media r:embed=..><p14:bmkLst><p14:bmk name=".." time="ms"/></p14:bmkLst></p14:media>
             (dots on the seek bar; click to jump)
  controls   ppt/presProps.xml <p:showPr><p:extLst><p:ext uri="{2FDB2607-1784-4EEB-B798-7EB5836EED8A}">
             <p14:showMediaCtrls val="1"/>  (seek bar in slide show; it still auto-hides when the cursor leaves -
             no file setting keeps it visible: use frame_slider.py for an always-visible slider)
"""
from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import tempfile
import zipfile

EMU = 12700
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


def video_size(path: str) -> tuple[int, int]:
    import imageio_ffmpeg  # noqa: PLC0415
    r = subprocess.run([imageio_ffmpeg.get_ffmpeg_exe(), "-i", path], capture_output=True, text=True)
    w, h = re.search(r"Video:.*?(\d{2,5})x(\d{2,5})", r.stderr).groups()
    return int(w), int(h)


def slide_part(z: zipfile.ZipFile, n: int) -> str:
    pres, rels = z.read("ppt/presentation.xml").decode(), z.read("ppt/_rels/presentation.xml.rels").decode()
    t = dict(re.findall(r'Id="(rId\d+)" Type="[^"]*/slide" Target="slides/([^"]+)"', rels))
    return t[re.findall(r'<p:sldId id="\d+" r:id="(rId\d+)"', pres)[n - 1]]


def rewrite(path: str, changes: dict[str, bytes | None]) -> None:
    zin = zipfile.ZipFile(path)
    tmp = tempfile.mktemp(suffix=".pptx")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for it in zin.infolist():
            if it.filename in changes:
                if changes[it.filename] is not None:
                    z.writestr(it, changes[it.filename],
                               compress_type=zipfile.ZIP_STORED if it.filename.endswith(".mp4") else zipfile.ZIP_DEFLATED)
            else:
                z.writestr(it, zin.read(it.filename))
    shutil.move(tmp, path)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("deck"), ap.add_argument("out"), ap.add_argument("video"), ap.add_argument("poster")
    ap.add_argument("--slide", type=int, required=True)
    ap.add_argument("--box", type=float, nargs=4)
    ap.add_argument("--name", default="video")
    ap.add_argument("--bookmarks", default="")
    a = ap.parse_args()
    vw, vh = video_size(a.video)
    box = None
    if a.box:
        x, y, w, h = a.box
        w, h = (w or h * vw / vh), (h or w * vh / vw)
        box = [round(v * EMU) for v in (x, y, w, h)]
    shutil.copy(a.deck, a.out)
    z = zipfile.ZipFile(a.out)
    part = slide_part(z, a.slide)
    s = z.read(f"ppt/slides/{part}").decode()
    rels = z.read(f"ppt/slides/_rels/{part}.rels").decode()
    pic = re.search(rf'<p:pic>(?:(?!</p:pic>).)*?name="{re.escape(a.name)}".*?</p:pic>', s, re.S)
    changes: dict[str, bytes | None] = {}
    if pic and "videoFile" in pic.group(0):                      # replace media + poster in place
        p = pic.group(0)
        media = re.search(r'Type="http://schemas.microsoft.com/office/2007/relationships/media" Target="../media/([^"]+)"',
                          rels).group(1)
        poster_rid = re.search(r'<a:blip r:embed="(rId\d+)"', p).group(1)
        poster = re.search(rf'Id="{poster_rid}"[^>]*Target="../media/([^"]+)"', rels).group(1)
        changes[f"ppt/media/{media}"] = open(a.video, "rb").read()
        changes[f"ppt/media/{poster}"] = open(a.poster, "rb").read()
        new = p
        if box:
            new = re.sub(r'<a:off x="\d+" y="\d+"/><a:ext cx="\d+" cy="\d+"/>',
                         f'<a:off x="{box[0]}" y="{box[1]}"/><a:ext cx="{box[2]}" cy="{box[3]}"/>', new, count=1)
        else:                                                    # keep the position/height, fix the aspect
            m = re.search(r'<a:off x="(\d+)" y="(\d+)"/><a:ext cx="(\d+)" cy="(\d+)"/>', new)
            cy = int(m.group(4))
            new = new.replace(m.group(0), f'<a:off x="{m.group(1)}" y="{m.group(2)}"/><a:ext cx="{round(cy * vw / vh)}" '
                                          f'cy="{cy}"/>', 1)
        s = s.replace(p, new)
        z.close()
        print(f"replaced media {media} and poster {poster} of '{a.name}'")
    else:
        z.close()
        if not box:
            raise SystemExit("--box needed for a new video")
        from pptx import Presentation  # noqa: PLC0415
        prs = Presentation(a.out)
        mv = prs.slides[a.slide - 1].shapes.add_movie(a.video, *box, poster_frame_image=a.poster, mime_type="video/mp4")
        mv.name = a.name
        prs.save(a.out)
        z = zipfile.ZipFile(a.out)
        part = slide_part(z, a.slide)  # python-pptx renumbers slide parts on save (slide7.xml may become slide4.xml)
        s = z.read(f"ppt/slides/{part}").decode()
        z.close()
        print(f"added '{a.name}' on slide {a.slide}")
    # bookmarks
    if a.bookmarks:
        bm = "".join(f'<p14:bmk name="{lab}" time="{round(float(t) * 1000)}"/>'
                     for lab, t in (x.rsplit("=", 1) for x in a.bookmarks.split(",")))
        p = re.search(rf'<p:pic>(?:(?!</p:pic>).)*?name="{re.escape(a.name)}".*?</p:pic>', s, re.S).group(0)
        q = re.sub(r"<p14:bmkLst>.*?</p14:bmkLst>", "", p)
        q = re.sub(r'<p14:media ([^>]*?)/>', r'<p14:media \1></p14:media>', q)
        q = q.replace("</p14:media>", f"<p14:bmkLst>{bm}</p14:bmkLst></p14:media>", 1)
        s = s.replace(p, q)
    changes[f"ppt/slides/{part}"] = s.encode()
    pp = zipfile.ZipFile(a.out).read("ppt/presProps.xml").decode()
    if "showMediaCtrls" not in pp:
        ext = (f'<p:ext uri="{{2FDB2607-1784-4EEB-B798-7EB5836EED8A}}"><p14:showMediaCtrls xmlns:p14="{P14}" val="1"/>'
               '</p:ext>')
        if "<p:showPr" not in pp:                                # showPr goes before the presentation's extLst
            show = f'<p:showPr showNarration="1"><p:extLst>{ext}</p:extLst></p:showPr>'
            pp = (pp.replace("<p:extLst>", show + "<p:extLst>", 1) if "<p:extLst>" in pp
                  else pp.replace("</p:presentationPr>", show + "</p:presentationPr>"))
        else:
            pp = re.sub(r"<p:showPr([^>]*)/>", r"<p:showPr\1></p:showPr>", pp)
            sp = re.search(r"<p:showPr.*?</p:showPr>", pp, re.S).group(0)
            new = (sp.replace("</p:extLst></p:showPr>", ext + "</p:extLst></p:showPr>") if "<p:extLst>" in sp
                   else sp.replace("</p:showPr>", f"<p:extLst>{ext}</p:extLst></p:showPr>"))
            pp = pp.replace(sp, new)
        changes["ppt/presProps.xml"] = pp.encode()
    rewrite(a.out, changes)
    print(f"wrote {a.out}" + (f"; bookmarks: {a.bookmarks}" if a.bookmarks else ""))


if __name__ == "__main__":
    main()
