# SlideKinetics · HTML to PowerPoint with animations

Turn an animated HTML presentation into an **editable PowerPoint (.pptx)**. SlideKinetics plays your deck in Chrome, measures how objects move, and rebuilds supported motion as PowerPoint keyframes and click sequences. Run it locally as a Codex skill or from the command line.

[Download the skill](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/slidekinetics-html-to-pptx.skill) · [Try the example](#try-the-example)

![An HTML deck in Chrome and its converted PowerPoint show side by side. Three clicks move a parcel and change the heading and time. An edit then changes the İzmir order count in the PowerPoint table.](examples/html-to-powerpoint.gif)

**Follow the yellow parcel.** Three clicks move it from *Received* to *Delivered* in both recordings. The fourth advance opens a table. In the final frame, the İzmir count changes from **986 to 1,015** in a copy of the PPTX. The HTML still says 986.

[Download the HTML](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.html) · [Open the PPTX](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.pptx) · [Get the offline report](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch-report.html)

## What changes when you convert HTML to PPTX?

| In the HTML deck | In PowerPoint |
| --- | --- |
| A CSS transition or a JavaScript-driven move | Measured positions, sizes and rotations become animation keyframes. |
| A click that reveals, moves, replaces or hides content | Related effects run together in a click group. The presenter controls the pace. |
| Headings, styled text, lists and simple HTML tables | Edit the wording, change a cell or restyle a title directly in PowerPoint. |
| CSS boxes, lines, gradients and supported inline SVG paths | Resize shapes and change their fills, strokes or theme colors. |
| Speaker notes in HTML | Presenter notes follow the slide. You can also import notes from JSON or an earlier PPTX. |
| Canvas, blur, masks and complex visual effects | The affected element can become a picture. A selected loop can be captured as an animated GIF. |

### What the demo verifies

The [two-slide source](examples/dispatch.html) produced **three click groups, one native table and zero pictures**. The report found all 27 text entries editable, including the table cells. You can inspect the effects in PowerPoint’s Animation Pane.

The GIF pairs separate Chrome and desktop PowerPoint recordings at each advance. For the PowerPoint recording, a temporary copy opened in windowed mode. Its slide and animation XML matched the download. The last frame comes from a separate cell edit using `python-pptx`, rendered by PowerPoint.

<details>
<summary>How the demo was checked</summary>

PowerPoint reported click indices 0, 1, 2 and 3 on the first slide, then slide 2. The built-in Windows test could not switch the read-only presentation to windowed mode on this machine, so we recorded the show separately. The downloadable report covers the source, capture and PPTX structure. It marks automated player checks as **not verified**.

In a separate Windows run with Python 3.12, all three bundled self-test decks passed. The seven [acceptance test groups](scripts/acceptance.py) passed 120 checks across two runs. These include missing elements, changed fonts, a removed effect, a running counter beside a real click, and 4:3, 16:9 and portrait layouts.

</details>

## One table, three PowerPoint themes

The original table stays on the left. On the right, three example company templates supply the colors and fonts. The **986** in the İzmir row is an editable table cell in every version. [Apply your own theme](#can-i-use-my-companys-powerpoint-theme)

![The original orders table beside three PowerPoint exports using the Mulberry, Forest and Iris color palettes and typefaces.](examples/powerpoint-themes.gif)

## What can the report catch?

We edited a test copy of slide 2. We removed the label, moved the title **160 pixels to the right** and switched its font from Arial to Georgia. The annotations below show the three findings from `report.json` on the actual PowerPoint renders.

![Slide 2 before and after the test edits. The report found a missing label, a 12.5% shift to the right and a title font change.](examples/report-en.png)

## Try the example

Download the HTML and PPTX above. Open the HTML in a desktop browser at 1280 × 720 or larger. Start the PPTX in Slide Show mode. Press **Right Arrow** in each window three times, then advance once more. In PowerPoint’s editing view, select the İzmir row and change its order count.

### Use the skill in Codex

Unpack the [`.skill` archive](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/slidekinetics-html-to-pptx.skill) as a ZIP into your project’s `.agents/skills/` directory. The entry point should be `.agents/skills/slidekinetics-html-to-pptx/SKILL.md`. Install the [Python dependencies](#run-from-the-command-line) in the environment Codex uses. [Codex skill locations](https://developers.openai.com/codex/skills/)

With `slides.html` in your project, try this request.

> Use $slidekinetics-html-to-pptx to convert slides.html to an editable PowerPoint. Keep the click order and speaker notes. Give me the PPTX and a comparison report. Flag any elements that became pictures.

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

The offline report compares the visible web page, the recorded objects and the finished PowerPoint file. It flags missing objects, font substitutions, changes in line count, overflow, position differences and lost click effects.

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
