# How it works, and what each construct is for

Contents: recorded data · from curves to keyframes · PowerPoint constructs · scenes that continue · clicks · text · fonts · template · slide size · report

## Recorded data (`work/deck.json`)

`capture.js` runs inside the page. On every animation frame it reads, for each element, the computed transform, opacity, clip-path, dash offset, colours and bounding box, and stores a row only when something changed. A slide counts as finished when nothing has changed for `--quiet-ms`, ignoring endless CSS animations and drift slower than 8 px/s. Then the settled layout is read.

Each slide has: `entry` (motion after arriving), `steps` (one recording per click), `items` (objects in paint order), `loops` (one sampled period per endless animation), `warn`, `notes`.
Item kinds: `text`, `box`, `edge`, `shape` (SVG), `img`, `raster`, `table`. Useful fields: `cid` (element id), `anc` (its ancestors), `sc` (belongs to the shared background, not to the slide), `gone` / `born` (click that removes / creates it).

Row order: time, transform, rotate, opacity, clip-path, dash offset, visibility, displayed, background colour, fill, x, y, w, h.

## From curves to keyframes (`motion.py`)

- `traj` adds up an element's own motion and that of its ancestors, giving one absolute path.
- `analyse` splits it into fade, keyframes, rotation, wipe and drift, all relative to the **final** position, so an object at rest is exactly where the layout says.
- `thin` drops frames a straight line would hit within 0.7 px. A spring needs about 10 to 25 keyframes.
- `rot_segments` turns rotation into a few eased turns, because PowerPoint cannot keyframe rotation.

## PowerPoint constructs

**Position and size.** `p:anim` with `calcmode="lin"` on `ppt_x`, `ppt_y`, `ppt_w`, `ppt_h`. Values are formulas around the object's own place: `#ppt_x-0.12000` (fraction of the slide), `#ppt_w*0.8`. Bounce and overshoot survive because the measured curve is written out, not a named easing.

**One effect per object.** Fade, position, size and rotation share one entrance effect. Separate effects drift apart when someone changes a delay in the Animation Pane.

**Rotation.** `p:animRot by=` with `accel`/`decel`. A start angle is reached by a 20 ms turn while the object is still hidden.

**Wipe.** Clip-path reveals, SVG line drawing and bars growing from an edge. Scaling a bar would distort rounded ends.

**Colour change.** An under-copy in the old colour lies below the object; the object fades in over it, then the copy vanishes. This works in every player, unlike `animClr`.

**Loops.** Motion path, spin, grow or fade with `repeatCount="indefinite"`, plus `autoRev` for alternating ones.

**Bookkeeping PowerPoint insists on:** every `cTn` id is unique; every effect on a shape has a `grpId` and a matching `p:bldP`; order in the slide is `cSld`, `clrMapOvr`, transition, `timing`.

## Embedded MP4 video

The browser supplies the active video source, duration, autoplay, looping, mute and volume. `video.py` accepts a local path from a local deck, a direct HTTP(S) response, a data URL or a readable file blob. It checks the MP4 container, saves the bytes under their SHA-256 digest and captures a separate still for the poster. It never transcodes the clip. Reusing the clip shares one media part in `ppt/media/`.

Each player has its own `a:videoFile` and `p14:media` relationships to that part. The media clock carries volume, mute and the loop repeat count. Autoplay adds `playFrom(0.0)` to the slide or reveal group. A separate `interactiveSeq` targets the video shape with `togglePause`, so it does not add a slide click. The report reads both relationships, compares the media digest and checks the saved timing. Run the show on the target computer to verify codec support.

## Scenes that continue

If something outside the slides (sky, horizon, a travelling icon) moves between slides, a normal export jumps. Instead:

1. The slide background is a picture of the previous slide's last frame, without its content.
2. After a hidden 150 ms, "Previous scene" appears: the same picture without the objects that are about to move.
3. The real objects take over from their old position and move to the new one.
4. "Backdrop" fades in if the background colour changes. In the editor it covers the old picture, so the slide looks normal.

So slides depend on their neighbour. Page numbers and progress bars alone do not count as a scene.

Morph is not used: older versions and other players ignore it, and its timing cannot follow a measured curve.

## Clicks

The layout is read before the first click and after each one. Objects missing from the last state are put back with an exit effect on the click that ends them. Objects that a click moves stand at their earlier position until that click, through offsets in the entrance effect. Text that changes becomes two text boxes, one leaving and one arriving. An element whose digits change without a key press keeps one box: only new words in it count.

One click is one group in the main sequence that waits for a click (`delay="indefinite"`). Its first effect is `clickEffect`, all others `withEffect`. So a slide with 12 effects can have 3 clicks; counting effects says nothing about clicks. In PowerPoint, `SlideShowView.GetClickCount()` gives the number a presenter meets.

## Text

Each box is placed by its measured **baseline**, not its top, with exact line spacing (`spcPts`), zero insets and no autofit. One-line text does not wrap. Paragraphs get the width of their longest line, so words break where the browser broke them. Inline padding becomes a 1 pt space with letter spacing.

## Fonts

`fonts.py` cuts one regular and one bold face at the weight and width the deck uses most, sets ascent .95 and descent .25 so line height is the same in every program, and embeds them as uncompressed EOT.

## Template (`theme.py`)

Read from the slide master: `clrScheme`, `clrMap`, the Latin heading and body font. The darkest text colour of the deck goes to the theme's text colour, the lightest area to its background, up to six saturated colours to accents by use. Tints of a mapped colour become the same theme field with `lumMod`/`lumOff`, so their brightness stays. Kept: objects that change colour, objects with a status or logo name in their class or label, red and green used side by side, greys.

## Slide size

The first slide is measured in two windows of different shape. What stays the same was meant by the author. Slides whose heights follow their content are ignored.

## Report (`report.py`, `timeline.py`, `textfit.py`)

Three independent readings are compared: `census()` lists what is visible in the page without the filters `extract()` uses, so a line that capture drops still shows up as lost; `deck.json` holds the state before and after every click (`states`); `timeline.py` reads the finished file and works out what is on screen at any click and time, without knowing how it was built. `build.json` links page elements to object ids.

Playback pictures count only if they carry the SHA-256 of the file under test. Each is held against all steps of its slide, in the area where the steps differ. `check.py` keeps its old output and exit codes.
