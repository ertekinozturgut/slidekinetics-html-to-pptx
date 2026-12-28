# SlideKinetics · HTML to editable PowerPoint with animations

Turn an animated HTML presentation into an **editable PowerPoint deck (.pptx)**. Change the wording, update a table or restyle a shape in PowerPoint. SlideKinetics captures supported CSS and JavaScript animations, preserves the click order and generates an offline comparison report.

[Download the Codex skill](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/slidekinetics-html-to-pptx.skill) · [Try the example](#try-the-example) · [Run from the command line](#run-from-the-command-line)

![An HTML deck in Chrome and its converted PowerPoint show side by side. Three clicks move a parcel and change the heading and time. An edit then changes the İzmir order count in the PowerPoint table.](examples/html-to-powerpoint.gif)

**Follow the yellow parcel.** Three clicks move it from *Received* to *Delivered*. The next advance opens a table. In the PowerPoint copy, the İzmir order count changes from **986 to 1,015**. The HTML still says 986.

[Source HTML](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.html) · [Editable PowerPoint](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.pptx) · [Offline comparison report](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch-report.html)

## What changes when you convert HTML to PPTX?

| In your HTML presentation | What you can do in PowerPoint |
| --- | --- |
| Headings, formatted text, lists and simple tables | Edit a title, change a font or update an individual cell. |
| CSS shapes, lines, gradients and supported SVG paths | Resize objects and adjust fills, outlines and theme colors. |
| CSS transitions and JavaScript motion | Play supported movements as native animations with position, size and rotation keyframes. |
| Clicks that reveal, move, replace or hide content | Advance related effects together, at your own pace. |
| Speaker notes | Read the notes for each slide in Presenter View. You can also import them from JSON or an earlier PPTX. |
| Embedded media | Play the original MP4 offline with autoplay, looping or click-to-play. |
| Canvas, masks, blur and complex effects | Keep a visual as a picture or capture a selected loop as an animated GIF. |

## How does HTML motion become a PowerPoint animation?

On the first click, the parcel moves **320 pixels**. It starts fast and slows as it reaches the next stop. SlideKinetics sampled its position **53 times** in Chrome and wrote **20 horizontal position keyframes** to PowerPoint. The dots show browser measurements and the diamonds show the keyframes read back from the PPTX.

![HTML animation to motion capture to PowerPoint. A 320-pixel move becomes a series of 53 browser samples and 20 native position keyframes.](examples/motion-en.svg)

Open the **Animation Pane** in the [example deck](examples/dispatch.pptx). Each click moves the parcel and updates its status together. [How motion capture works](references/how-it-works.md)

## Edit the table and apply your own theme

The [converted deck](examples/dispatch.pptx) contains **27 editable text entries, one native table and three click groups**. The table on the left uses the original styling. On the right, three company templates change the colors and fonts. You can edit the İzmir cell in every version.

![The original orders table beside three PowerPoint exports using the Mulberry, Forest and Iris color palettes and typefaces.](examples/powerpoint-themes.gif)

[Apply a company theme](#can-i-use-my-companys-powerpoint-theme)

## Check the result against the HTML

The offline report compares the web page, the captured objects and the finished PPTX. In a test copy, we removed a label, moved the title **160 pixels to the right** and changed its font from Arial to Georgia. The annotations show all three findings from `report.json` on the PowerPoint slides.

![Slide 2 before and after the test edits. The report found a missing label, a 12.5% shift to the right and a title font change.](examples/report-en.png)

<details>
<summary>How we verified the example and tested the converter</summary>

We matched separate recordings of Chrome and desktop PowerPoint at each advance. PowerPoint reported steps 0, 1, 2 and 3 on slide 1, then opened slide 2. For the last frame, we edited one cell in a copy with `python-pptx` and rendered it in PowerPoint.

The automated Windows test could not switch the read-only presentation to windowed mode. We recorded a temporary windowed copy with identical slide and animation XML. The downloadable report marks the automated player checks as **not verified**.

On Windows with Python 3.12, three bundled self-test decks and all 126 checks across eight [acceptance test groups](scripts/acceptance.py) passed. They cover click order, missing objects, font changes, slide sizes, themes, media and repeat conversions.

</details>

<details>
<summary>Video example · One embedded MP4 with different playback settings</summary>

SlideKinetics copies a directly accessible MP4 into the PPTX without re-encoding. In Slide Show mode the left player loops automatically. Click the right player to play the same clip once. Video clicks leave the slide on its current step.

![Desktop PowerPoint playing the same embedded MP4 twice. The left planet loops automatically. The right planet waits for a click and plays once.](examples/mp4-playback.gif)

[PowerPoint demo](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/video-demo.pptx) · [HTML source](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/test-video.html) · [Original clip](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/orbit.mp4)

Keep the HTML and clip together to run the source. The PowerPoint file works on its own. The GIF combines two desktop PowerPoint recordings with a pointer added to mark the click.

The full clip includes audio and metadata even when muted. The report flags still frames used for missing or unsupported sources. [Video settings and limitations](SKILL.md#embed-html-video)

</details>

## Try the example

Download the [parcel HTML](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.html) and [PPTX](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.pptx). Open the HTML in a desktop browser at 1280 × 720 or larger. Start the PPTX in Slide Show mode. Press **Right Arrow** in each window three times, then advance once more. In PowerPoint’s editing view, select the İzmir row and change its order count.

### Use the skill in Codex

Unpack the [`.skill` archive](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/slidekinetics-html-to-pptx.skill) as a ZIP into your project’s `.agents/skills/` directory. The entry point should be `.agents/skills/slidekinetics-html-to-pptx/SKILL.md`. Install the [Python dependencies](#run-from-the-command-line) in the environment Codex uses. [Codex skill locations](https://developers.openai.com/codex/skills/)

With `slides.html` in your project, try this request.

> Use $slidekinetics-html-to-pptx to convert slides.html to PowerPoint. Keep text, shapes and tables editable. Preserve the animations, click order, media and speaker notes. Give me the PPTX and a comparison report that flags anything that became a picture or needs review.

### Run from the command line

Use Python 3.9+ and Chrome, Chromium or Edge. The example below uses the repository’s `examples/` folder. Run it in a fresh virtual environment. The browser executes the presentation’s JavaScript, so use HTML you trust.

```bash
git clone https://github.com/ertekinozturgut/slidekinetics-html-to-pptx.git
cd slidekinetics-html-to-pptx
python -m pip install playwright python-pptx fonttools lxml Pillow brotli
```

If you need a browser, run `python -m playwright install chromium`. Use `python3` if that is your Python command.

```bash
python scripts/capture.py examples/dispatch.html -o work --probe
python scripts/capture.py examples/dispatch.html -o work
python scripts/build.py work -o dispatch.pptx
python scripts/check.py dispatch.pptx
python scripts/report.py dispatch.pptx examples/dispatch.html work
```

The probe should find **2 slides** and **3 click steps on slide 1**. Open `dispatch.pptx` and `work/report/report.html`. For automated checks, read `work/report/report.json`. Use a separate work directory for each deck.

## How do I check what survived the conversion?

Open `work/report/report.html` and review missing objects, substituted fonts, text overflow, layout shifts and lost click effects. Check playback on the computer you plan to present from.

- **Windows with desktop PowerPoint** — Add `--powerpoint` to the report command to play a copy in a window. If the player cannot start, check the slide show manually.
- **Linux** — LibreOffice and Poppler support still comparisons. Live checks also need Python UNO, Xvfb and FFmpeg.
- **Any platform** — Read the status of each check. An exit code of 0 means no required check failed. Player checks can still be *not verified*.

## Can I use my company’s PowerPoint theme?

Yes. Rebuild the same capture with a company presentation as the theme source.

```bash
python scripts/build.py work -o branded.pptx --template company.pptx --theme-mode both
python scripts/report.py branded.pptx examples/dispatch.html work
```

Choose `colors`, `fonts` or `both`. SlideKinetics reads the master’s color palette and heading and body fonts. The scope excludes company slides, layouts and logos. Review the report for changed line breaks after applying a new font.

## Which HTML presentations work best?

Start with keyboard-navigable HTML decks, including single-file presentations, reveal.js and Swiper. Check the probe before converting. For a custom deck, pass `--slides ".my-slide"` and the advance key, for example `--key Space`.

- **Slide size** · Automatic detection uses the presentation engine or slide geometry. Fluid pages default to 1920 × 1080. Override with `--size 1024x768`.
- **Fonts** · Use `--fonts` for local font files and `--font-map` to resolve aliases.
- **Limits** · Charts drawn on canvas can become images. SVG charts can become shapes. Live counters settle on a value, and hover interactions stay in the browser. Desktop PowerPoint is the playback target.

[All conversion options](SKILL.md) · [How motion is measured](references/how-it-works.md) · [Troubleshooting](references/troubleshooting.md)
