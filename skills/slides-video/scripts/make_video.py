#!/usr/bin/env python3
"""PNG frames -> H.264 MP4 that PowerPoint (Mac and Windows) plays and scrubs well, plus a poster PNG (first frame).

  uv run --no-project --with imageio-ffmpeg python make_video.py "FRAMES_GLOB" OUT.mp4 [--fps 4] [--crf 18] [--gop 1]

--gop 1 (default) makes every frame a keyframe: dragging PowerPoint's seek bar then lands on whole frames (with the
default GOP of 250 the picture smears or lags while scrubbing). Costs size (~100 kB per 1650 px frame).
Frames are sorted by name; the size is padded to even numbers with white (yuv420p needs even width and height).
No system ffmpeg needed: the binary of the imageio-ffmpeg wheel is used.
"""
from __future__ import annotations

import argparse
import glob
import shutil
import subprocess

import imageio_ffmpeg


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("frames")
    ap.add_argument("out")
    ap.add_argument("--fps", type=float, default=4)
    ap.add_argument("--crf", type=int, default=18)
    ap.add_argument("--gop", type=int, default=1)
    a = ap.parse_args()
    files = sorted(glob.glob(a.frames))
    if not files:
        raise SystemExit(f"no frames match {a.frames}")
    ff = imageio_ffmpeg.get_ffmpeg_exe()
    subprocess.run([ff, "-y", "-loglevel", "error", "-framerate", str(a.fps), "-pattern_type", "glob", "-i", a.frames,
                    "-vf", "pad=ceil(iw/2)*2:ceil(ih/2)*2:0:0:white,format=yuv420p", "-c:v", "libx264",
                    "-preset", "slow", "-crf", str(a.crf), "-g", str(a.gop), "-movflags", "+faststart",
                    "-tag:v", "avc1", a.out], check=True)
    poster = a.out.rsplit(".", 1)[0] + "_poster.png"
    shutil.copy(files[0], poster)
    print(f"{len(files)} frames at {a.fps:g} fps = {len(files) / a.fps:.1f} s -> {a.out}; poster {poster}")


if __name__ == "__main__":
    main()
