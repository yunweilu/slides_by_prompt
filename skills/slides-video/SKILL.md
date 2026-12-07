---
name: slides-video
description: Put an animation or parameter sweep (a folder of PNG frames, e.g. Husimi or Poincaré frames vs drive amplitude) into an existing PowerPoint deck - as an embedded MP4 that scrubs cleanly with seek-bar bookmarks, or as frame slides with an always-visible clickable slider. Use when the user asks to put a video/GIF/animation/frame sweep into a slide, make it slidable or scrubbable, or add a slider to slides.
---

# Animations in a deck

`<skill-dir>` below = this skill's own folder (the "Base directory for this skill" shown when it loads; quote it if it contains spaces).

Edit decks with **slides-guidance** (the user may have the deck open: close via AppleScript, edit, reopen).
Frames: make them for the slide, not the web page - drop tables and long captions (the user asked for that), keep the
parameter value in each frame's title, but add a readable label on the slide (a 10 pt figure title shrinks to ~4 pt).
Colour maps: one fixed scale for every frame and panel, with a colour bar (the user asked for it on 2026-12-02; per-panel
max-normalisation hides how weights change along the sweep). For Husimi Q = |<alpha|psi>|^2 use 0 .. 1.

## A. Video (one slide; PowerPoint's own seek bar)
1. `uv run --no-project --with imageio-ffmpeg python <skill-dir>/scripts/make_video.py "DIR/frame_*.png" OUT.mp4 --fps 4`
   - no system ffmpeg needed; the imageio-ffmpeg wheel has one.
   - `--gop 1` (default): every frame a keyframe, so dragging the seek bar lands on whole frames. ~100 kB per frame.
   - 4 fps for a talk (a narrow feature, e.g. an avoided crossing in one 0.02 GHz frame, is visible); 8 fps flashes by.
2. `uv run --no-project --with python-pptx --with imageio-ffmpeg python <skill-dir>/scripts/insert_video.py DECK OUT OUT.mp4 OUT_poster.png --slide N --box X Y W 0 --name NAME --bookmarks "6.2 GHz=2.625,6.4 GHz=5.125"`
   - new video: python-pptx `add_movie` (media + video rels, mp4 content type, play-on-click timing).
   - existing shape NAME: media and poster swapped in place, the user's position kept (they move videos).
   - bookmarks = dots on the seek bar (`p14:bmkLst`, time in ms; put them mid-frame: (i + 0.5) / fps).
   - switches on `p14:showMediaCtrls` in presProps.
3. Validate (pptx skill `validate.py`), write, reopen at the slide.

Limits (tell the user): PowerPoint auto-hides the seek bar when the cursor leaves the video, in edit and slide show
mode, and no file setting keeps it visible. Deck grows by the MP4 size (all-intra: ~10 MB for 100 frames of 1650 px).

## B. Frame slides with an always-visible slider
`uv run --no-project --with pillow python <skill-dir>/scripts/frame_slider.py DECK OUT --frames "DIR/frame_*.png" --every 2 --slide N --value-regex "frame_([0-9.]+)\.png" --label "ε_d/2π = {v:.2f} GHz" --ends "{v:.2f} GHz" --video-name NAME`
- slide N becomes frame 0, frames 1 .. are inserted after it as copies (title, text, equations kept; IguanaTeX tag
  parts copied per slide); a video NAME on it is removed with its media and timing.
- under the picture: ◀ ▶ triangles (previous/next slide), one hyperlinked tick per frame (current dark and tall,
  earlier light), readout of the current value; ← → step a frame in slide show. Always visible, robust.
- costs one slide per frame (keep <= ~50, use `--every`); edits to the text then have to be made on every copy - ask
  the user for the text and re-run (re-running on slide N replaces the earlier set).

Ask the user which they want when it is not clear: on 2026-12-01 they first chose B, then went back to A (one slide).

## Notes
- PowerPoint on the Mac plays H.264 yuv420p MP4 with even width/height (make_video pads).
- python-pptx re-serialises every XML part (formatting only); check with a canonical (c14n) diff if unsure.
- Preview without PowerPoint: there is no LibreOffice here; draw the slide geometry with PIL to check the layout.
- Linking frames to slides: `<a:hlinkClick r:id="rIdN" action="ppaction://hlinksldjump"/>` + a slide relationship;
  previous/next: `action="ppaction://hlinkshowjump?jump=previousslide"` (no relationship).
