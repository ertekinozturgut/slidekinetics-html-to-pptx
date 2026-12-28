# Troubleshooting

| What you see | Cause and fix |
|---|---|
| "No slides found", or one slide | Give `--slides`. For nested slides the innermost match counts |
| Probe stops early | Wrong `--key`, or a slide waits for a mouse click or a timer. Bind a key in a copy of the HTML |
| Too many click steps | A class changes on key press without a visible effect. Harmless: the step is empty. If a control causes it, add it to `--ignore` |
| Slides are captured before they finish | Raise `--quiet-ms` (pauses longer than 1.1 s between two entrances) and `--max-ms` |
| Capture is very slow | Something never settles. The log names slides that hit `--max-ms`. Ignore the element, or use `--gif` |
| Nothing moves | The deck honours `prefers-reduced-motion`, or animates only on hover or scroll. Drive the scroll with `--key PageDown` |
| Content is missing | Cross-origin images or iframes blocked from here; the log says "did not load". Save the files next to the HTML |
| Text wraps differently | The font was not embedded (see the build notes). Pass `--fonts` |
| Text sits a few px high or low | Substituted font. Check that `work/fonts` holds the family |
| Whole areas became pictures | Read the capture notes. Often a decorative mask or filter on a large parent: remove it in a copy of the HTML, or put it on the decorative child only |
| Navigation buttons on slides | `--ignore` them |
| An object appears twice | It is outside the slide elements and also inside them. Ignore one |
| Background jumps between slides | The log should say slides continue the previous scene. If not, the background is probably inside each slide: that is a normal fade |
| Slide looks wrong after reordering | Continued scenes hold a picture of the old neighbour. Reorder the HTML and rebuild, or build with `--no-scene` |
| A video became a still frame | Check the capture warning. Supply a complete local MP4 or a direct MP4 URL in a visible HTML video element. Check for `--raster` or `--gif` on the video or its parent. |
| An embedded video shows a poster | Start Slide Show mode. Click the video itself unless it has autoplay. Check the MP4 on the target computer and review the video check in the report. |
| File too large | Each distinct MP4 keeps its full size. Reduce the source clip before capture if needed. Shrink huge PNGs and avoid `--gif` on large areas. |
| Loop is not smooth at the seam | The period differs from the CSS duration. Pass the exact one to `--gif` |
| Chrome not found | Set `CHROME` to its path (SKILL.md, Setup), or `python3 -m playwright install chromium` |
| Clicks are missing in `--probe` | The click changes only a canvas or something under `--ignore`. Those cannot be seen: stop ignoring the element, or add a class change in a copy of the HTML |
| `UnicodeDecodeError` or `charmap` | An older copy of the scripts. Every file is now read and written as UTF-8 |
| `play.py` cannot start | It needs LibreOffice, Xvfb, ffmpeg and python-uno. Linux only. Use `render.sh`, and ask the user to watch the show |

**Editing the result by hand.** Selection Pane (Alt+F10) lists objects by their text. Objects named "Backdrop" and "Previous scene" belong to a continued scene: leave them. Moving an object keeps its animation, because motion is relative to its place.
| The slide ratio is wrong | See the size line of `--probe`. Slides sized by their content say nothing about a ratio: give `--size` |
| A slide has empty bands | It has another ratio than the rest. PowerPoint has one page size, so it was scaled down whole and centred |
| A hairline is missing or too strong | Report, "Thin lines". Raise or lower `--min-line` (pt). Chrome itself draws a 0.5 px CSS border as 1 px |
| Report: "Browser used a fallback font" | The font of the CSS is not on this computer, so sizes were measured with another one. Install it and capture again, or name the replacement with `--font-map` |
| Report: "Font may be missing" | The font is neither embedded nor part of Office. Pass its `.ttf` with `--fonts`, or map it to an Office font |
| Report: exit code 2 | HTML, work folder and `.pptx` are from different runs. Capture and build again |
| Report: a click step "looks more like step N" | Watch that step in the player. Under heavy load LibreOffice can lag; run the report again before changing anything |
| A colour did not follow the template | The build log says why. `--theme-map "HEX=accent1"` overrules it. A status colour that did change: `"HEX=keep"` |
| "cannot read the template" or "protected" | Encrypted or labelled files cannot be read. Save an unprotected copy in PowerPoint |
| `powerpoint_test.py` times out | A PowerPoint dialog is waiting. Close it and run the command again |
