---
name: slidekinetics-html-to-pptx
description: "SlideKinetics converts HTML presentations to editable PowerPoint (.pptx). Capture CSS and JavaScript motion as native animation keyframes and click steps. Embed original MP4 video with autoplay, looping and click-to-play. Use for reveal.js, single-file HTML or web slide decks, lost animations, embedded video, editable text, shapes and tables, and conversion QA. Works for requests and decks in any language: 'HTML sunumu PowerPoint'e çevir', 'animasyonları koruyarak pptx yap', 'convertir HTML a PowerPoint con animaciones', 'HTML-Präsentation in PowerPoint umwandeln', 'convertir une présentation HTML en PowerPoint', 'converter HTML em PowerPoint', 'تحويل عرض HTML إلى PowerPoint', '把HTML演示文稿转成PPT并保留动画', 'HTMLスライドをPowerPointに変換', 'HTML 발표자료를 PPT로 변환'. Not for making a new deck from scratch or for .pptx to HTML."
---

# SlideKinetics | HTML to PPTX

**Play the deck and measure its motion.** Capture the positions, timing and click order in Chrome. Build the supported motion as native PowerPoint effects. For an accessible MP4, embed the original file and carry over its playback settings.

```
HTML deck -> capture.py (plays it, records every frame) -> work/deck.json + pictures -> build.py -> deck.pptx
                                                        report.py  <- compares page, capture and file
                                              check.py / render.sh / play.py / powerpoint_test.py  <- single checks
```

Paths below are relative to this skill's folder. Keep the work folder in the user's workspace, not in here.

**Language.** Answer in the language the user writes in, whatever language the deck or these instructions are in. Never translate the deck itself unless asked. Script output is in English: explain it, do not paste it.

## Setup

| Needed | For |
|---|---|
| Python 3.9+ with `playwright python-pptx fonttools lxml Pillow` | everything |
| Google Chrome, Chromium or Edge | playing the deck. Without one: `python3 -m playwright install chromium` |
| `brotli` (Python package) or node | reading `.woff2` fonts |
| LibreOffice and poppler | optional, stills with `render.sh` |
| LibreOffice with python-uno, Xvfb and ffmpeg | optional, films with `play.py` (Linux only) |

**Windows.** Use `python` or `py` where this page says `python3`. Chrome is found in its usual folders. If it is installed elsewhere, give the path before running, in the same window:

```powershell
$env:CHROME = "D:\Apps\Chrome\Application\chrome.exe"      # PowerShell
```
```bat
set CHROME=D:\Apps\Chrome\Application\chrome.exe
```

On macOS and Linux: `export CHROME=/path/to/chrome`. `render.sh` needs a bash shell, so on Windows skip it and compare the file in PowerPoint.

First time on a machine, or after changing a script, run `python3 scripts/selftest.py`. It converts three small decks from `assets/` and takes about a minute. After changing how something is captured, built or reported, run `python3 scripts/acceptance.py` too (about 6 minutes, or name one part: `clicks video report size fonts theme all rerun`).

## 1. Look before converting

```bash
python3 scripts/capture.py deck.html -o work --probe
```

This prints the slide size it found and why, the slide selector it chose, how many slides the key press reaches, and the click steps per slide. A click counts if it changes anything: classes, text, inline styles or attributes. Clocks and counters are watched first, so a running number is no click but new words beside it are. Counting stops after 60 clicks on one slide or 15 minutes (`--probe-max-s`) and says so. Check these against the deck, because everything later depends on them:

- **Wrong slide size:** it comes from the slide engine, fixed slide sizes, CSS `aspect-ratio`, or the stage, in that order. A fluid deck names no ratio and gets 1920x1080. If the user wants another one, `--size 1024x768` always wins.
- **Wrong or zero slides:** pass `--slides '.my-slide'`, a selector that matches one element per slide.
- **Fewer reached than exist:** the deck uses another key (`--key Space`, `--key PageDown`) or ends early.
- Open the HTML and note three things: controls that belong to the browser (prev/next buttons, note panels, edit bars), where speaker notes live, and which fonts it loads.

## 2. Capture

```bash
python3 scripts/capture.py deck.html -o work --ignore '.controls,#notes-panel'
```

| Flag | Use it when |
|---|---|
| `--ignore SEL` | Browser-only controls should not appear on slides. Hidden and screen-reader text is skipped by itself |
| `--notes f` | Notes are not in the HTML. Takes the original `.pptx`, or JSON (`["slide 1 notes", ...]` or `{"3": "..."}`). Notes in `aside.notes`, `.speaker-notes` or `data-notes` are read by themselves |
| `--raster SEL` | One element must stay a picture (see "Native or picture") |
| `--gif 'SEL=1200'` | A looping effect PowerPoint cannot do (moving gradient, canvas). The number is one period in ms. Becomes an animated GIF |
| `--max-ms 12000` | The log says motion was still running |
| `--size WxH` | The size found is not the one the user wants. PowerPoint has one page size, so a slide of another ratio is scaled down whole and centred, never stretched or cropped |
| `--only 3-5` | Trying something on a few slides |

Allow roughly 5 to 15 seconds per slide. For more than about 20 slides run it in the background, so a command time limit does not cut it off.

**Read the notes at the end of the log.** Each names an element that became a picture or was frozen, and why. Those are the places where the result can differ.

### Embed HTML video

Use normal capture for a visible `<video src="clip.mp4">` or a nested `<source>`. Keep the local file at the referenced path or provide a direct, accessible MP4 URL. Use trusted decks and include only media the user intends to share. The entire original file, including audio and metadata, travels with the presentation even when playback is muted.

- `autoplay` or `data-autoplay` starts playback when the slide or its reveal step opens. Otherwise click the video in Slide Show mode to start it.
- `loop` repeats independently of the start mode. A click on a video toggles playback without advancing the slide. Browser controls and custom scripts stay in the browser.
- Use `--raster` or `--gif` on the video only when a picture or GIF is explicitly wanted. A missing or unsupported source can leave a still frame. Check the capture warnings and the report.
- Run `python3 scripts/acceptance.py video` to exercise `assets/test-video.html`. The report checks the captured MP4 against the embedded bytes, poster, triggers, loop and audio settings. Verify actual playback in desktop PowerPoint separately.

## 3. Build

```bash
python3 scripts/build.py work -o "Deck.pptx" --fonts path/to/ttf-folder
python3 scripts/check.py "Deck.pptx"
```

`check.py` counts native objects and effects and fails on faults that make PowerPoint offer a repair. If a `pptx` skill with a schema validator is available, run that too.

**Fonts.** Browsers use weights and widths PowerPoint cannot reach by name. The builder cuts matching faces from the deck's fonts and embeds them under the name "<Family> Deck". It only does this for fonts whose file states a free licence (OFL, Apache). Web fonts are often cut down to a few characters, so if it reports missing characters, give it the full `.ttf` with `--fonts`. Use `--font-map "Name in CSS=Real name"` when the CSS renames a font, or to put another font in its place. Use `--licensed "Family"` only if the user says they may embed it: this is their decision, not yours.

**Languages.** Each text keeps the language set in the HTML (`lang`), and right-to-left text and lists stay right-to-left. If the deck's font lacks Chinese, Japanese, Korean, Arabic, Hebrew, Thai or Indic letters, the text uses the next fitting font in the CSS list, or else one that ships with Windows or Office. If capital letters come out wrong (Turkish i and İ), the HTML lacks `lang`: set it in a copy and rerun. Vertical text becomes a picture.

**Company template.** `--template company.pptx` takes the theme colours and the heading and body font from its slide master. Nothing else is copied: no slides, texts, notes, links, logos or layouts, and the file is not changed. Do not promise more than that.

```bash
python3 scripts/build.py work -o "Deck.pptx" --template company.pptx --theme-mode both     # or colors, or fonts
```

Colours become theme fields, so the user can restyle the deck in PowerPoint. Status lights, red-and-green data, logos, photos and anything that changes colour during the show keep their colours. The build log lists each colour, where it went or why it stayed: read it, and settle doubtful ones with `--theme-map "0B7285=accent2"` or `"0B7285=keep"`. With several masters the one most slides use is taken; `--template-master 2` picks another. A `--font-map` from the user beats the template font. `--notes` is separate: it only brings speaker notes. Fonts and overflow can change with a template, so always run the report afterwards.

**Thin lines.** Lines under 0.5 pt are raised to 0.5 pt, the thinnest that stays visible on a full-HD screen (`--min-line` changes this).

Other flags: `--no-embed`, `--no-scene` (plain slides, no carried-over scene), `--fade 250` (ms).

## 4. Check it with one report

Never deliver on the strength of "it built". One command compares what a viewer sees in the page, what was captured, and what is really in the file, and writes one page with pictures side by side:

```bash
python3 scripts/report.py "Deck.pptx" deck.html work --lang en            # Linux, macOS
```
```powershell
python scripts\report.py "Deck.pptx" deck.html work --lang en --powerpoint   # Windows with PowerPoint
```

Reports come in English or Turkish (`--lang tr`, the default). For another language use `en` and explain it in the user's language. The result is `work/report/report.html` (opens offline, one file) and `report.json`. Exit code 0: no failed test. 1: at least one failed, fix it. 2: file and work folder do not belong together.

Read the states literally: **passed**, **partial**, **failed**, **not verified** (the test could not run here, which is not a pass), **not applicable**. Tell the user which ones were not verified.

| Where you are | What is really tested |
|---|---|
| Anywhere (Python and Chrome) | Lost elements, every click state, positions, colours, paths, fonts, line counts with the font file, thin lines, ratio, XML |
| Linux with LibreOffice, Xvfb, ffmpeg | The same, plus the show played click by click and still pictures |
| Windows with desktop PowerPoint | The same as the first row, plus live playback, line counts and pictures from PowerPoint itself |

`--powerpoint` opens a **copy** in a windowed show for a minute or two and closes only what it opened. It takes over a window, so ask the user first. The same test alone: `python scripts\powerpoint_test.py "Deck.pptx" work`. If PowerPoint waits in a dialog (sensitivity label, sign-in), the test stops at its time limit and says so.

Then look at the pictures yourself, starting with the slides the report lists. To see motion, film a slide:

```bash
python3 scripts/play.py "Deck.pptx" deck.html work --slides 2,5,8.1       # top web, bottom file; 8.1 = first click on slide 8
bash scripts/render.sh "Deck.pptx" work                                   # quick stills of all slides
```

Look for text that wraps differently, objects that jump at the end of their motion, slides that do not begin where the last one ended, and a wrong order of arrival. Ignore three habits of LibreOffice: it starts an animation up to half a second late, flashes a blank frame, and plays a horizontal push the wrong way round. Stills show every click step at once, so text rewritten by a click appears overprinted there.

When something is wrong, find it in [references/troubleshooting.md](references/troubleshooting.md). Fix the capture or build and rerun; do not patch the finished file, or the next rebuild loses it. If the deck does something no flag covers, edit a copy of the scripts; [references/how-it-works.md](references/how-it-works.md) explains the recorded data and each PowerPoint construct.

If neither LibreOffice nor PowerPoint is available, the report still runs. Say that playback was not verified and ask the user to watch the show once.

## 5. Deliver

Send the `.pptx` and `report.html`, and `work/fonts/*.ttf` too if fonts were cut, because PowerPoint for the web and some Mac versions ignore embedded fonts. Tell the user briefly:

- how many videos were embedded, whether any became still frames, and whether playback was tested
- what became a picture instead of an editable object (from the capture notes)
- what the report could not verify. Unless PowerPoint itself played the file, ask them to run it once with F5
- if a template was used: which colours were kept and why, and that layouts and logos were not taken over
- that changing the slide order breaks the carried-over scenes, if the capture log said slides continue the previous scene

## Native or picture

The user wants a PowerPoint deck, not a slideshow of screenshots, so everything PowerPoint can express is built natively:

| In the web deck | In PowerPoint |
|---|---|
| Text, mixed styles, lists, code | Text boxes with exact line spacing; the first heading is the slide title |
| Boxes, borders, radii, gradients, shadows, inline tags | Shapes with theme colours |
| Data tables | Tables |
| Inline SVG icons, lines, charts | Freeform shapes |
| Direct MP4 in an HTML video element | Embedded PowerPoint video with a poster and per-player settings |
| Images, `object-fit`, crops | Pictures with a native crop |
| Entrances, springs, stagger, scale, rotation | One entrance effect per object with position, size and rotation keyframes |
| Clip reveals, line drawing, growing bars | Wipe |
| Clicks that show, move, recolour, rewrite or remove | Click steps in the same order |
| Endless float, spin, pulse, blink | Repeating effects |
| Slides that push or fade | Push or fade transition |
| A background that lives on between slides | Continued from the previous slide's last frame |

Pictures are only used for masks, blur and blend modes, gradient text, polygon clips over text, canvas, unavailable video sources, embedded pages and cut-off scroll boxes. Do not use `--raster` to hide a bug in text or a layout.

SVG or canvas charts become shapes or a picture, not PowerPoint charts. If the user wants an editable chart and the numbers are in the HTML, replace that one object with a native chart using python-pptx and say that you did.

## Known limits

- Numbers that count up show their final value. A running clock shows one fixed time.
- Going **back** in PowerPoint to the start of a slide hides objects that animate in or start elsewhere until the next click. PowerPoint does this with every entrance effect.
- Hover effects, custom JavaScript players, live streams and DRM playback are outside the conversion. MP4 codec support depends on the target PowerPoint installation.
- Very slow zooms (Ken Burns) may be frozen.
- Google Slides and Keynote drop some effects on import. This targets desktop PowerPoint.
