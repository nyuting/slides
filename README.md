# slides

Write slides as Markdown with Claude Code, watch them update live in VS Code, then export a PDF
to send or an editable PowerPoint to keep working on.

```text
radar.md ──Marp preview (VS Code)──▶ radar.pdf     to send or present
         ──tools/build_pptx.py────▶ radar.pptx    to edit: real text, tables, shapes, notes
tools/plain.css styles both
```

`radar.md` is a worked example, a talk called *AI in R&D: a researcher's view*. Its second half
is about how it was made.

![Six slides of the example deck](docs/preview.png)

## Set up (once)

1. Install [VS Code](https://code.visualstudio.com/) and its
   [Claude Code](https://marketplace.visualstudio.com/items?itemName=anthropic.claude-code)
   extension, and sign in.
2. Open this folder in VS Code and choose **Trust**. Install the recommended extensions when
   asked: [Marp for VS Code](https://marketplace.visualstudio.com/items?itemName=marp-team.marp-vscode)
   and Claude Code. Marp ignores the theme in an untrusted folder.
3. Install Python 3.10 or later, then either:
   - [uv](https://docs.astral.sh/uv/): nothing else to install, `uv run` fetches what each
     script needs; or
   - `pip install -r requirements.txt` (python-pptx, Pillow, lxml; pywin32 on Windows), and
     type `python` wherever this page says `uv run`.
4. Have Chrome or Edge installed: Marp uses it to export PDFs.

Check: `uv run tools/build_pptx.py radar.md` prints `Wrote radar.pptx (13 slides)`.

## Make a deck with Claude

### 1. Give it context

Claude fills every gap with something plausible: the average deck on your topic. A
context-rich prompt has five parts:

| Part | What to give | For example |
| --- | --- | --- |
| **Brain dump** | Your points in a logical order, plus references | bullets; old decks, papers, repos |
| **Audience** | Who they are and what they already know | radar engineers: no need to explain CFAR |
| **Format and pacing** | Length, tone, time to discuss, what it must answer | 1 hour, technical yet friendly, SO WHAT and WHY US |
| **Purpose** | Why this deck, why you, the one message, next steps | ask for a two-week trial on our data |
| **Tools** | What to write and build | Marp `.md`, built to `.pptx` and `.pdf` |

If your prompt misses one, Claude asks for it first: [CLAUDE.md](CLAUDE.md) tells it to. An
example, in the Claude Code panel:

```text
Make a deck, trial.md, in the style of radar.md.

Brain dump, in this order:
1. What our tracker does today, and where it loses targets (notes/tracker.md)
2. The learned motion model in the attached paper, and why it might help
3. A two-week trial on recorded data: what we'd measure, at the same false-track rate
References: notes/tracker.md, refs/smith2025.pdf, figs/track_loss.png

Audience: radar research engineers. They know Kalman filters and CFAR, not neural SDEs.
Format and pacing: 20 minutes, technical but friendly, 10 minutes of discussion.
  Answer SO WHAT and WHY US, in the notes unless they're strong enough for a slide.
Purpose: I want the team's view on whether the trial is worth two weeks.
Tools: Marp .md with the plain theme, built to .pptx; I'll export the PDF.

Start with an outline, one line per slide, and wait for my comments.
```

### 2. Work in rounds

1. Agree the outline before any slide is written.
2. Claude writes the `.md` and builds the `.pptx`.
3. Look at the preview. Say what you'd change, and ask Claude what it would improve.
4. Repeat. Edit small things yourself; it's only text.

### 3. Guardrails

[CLAUDE.md](CLAUDE.md) gives Claude a stance, so you don't repeat it in every prompt. Edit it to
your taste.

- **An honest engineer's voice**: plain and conversational, no buzzwords, says what isn't known.
- **White box**: block diagrams and a glossary; enough of the mechanics to build intuition.
- **Structure that flows**: one idea per slide, one story; asides go in the notes.
- **No forced symmetry**: a table only when the rows truly pair.
- **A conversation, not a pitch**: open questions, other ways to frame them, and what each part
  is about.
- **Vet pasted material**: cut the hype from anything an LLM wrote, and check what's left.

## Edit and preview

Open the `.md` and click **Open Preview to the Side** (top right, or `Ctrl+K V`). The preview
follows your typing. Change the text yourself, or ask Claude by slide title: *"in Hybrid
advantage, cut the last bullet"*.

A slide is a few lines:

```markdown
---

<!-- _class: cards -->

# Guardrails I give Claude

- **White box**
  Block diagrams, a glossary, enough of the mechanics to build intuition

> **Your view?** Which of these would you change?

<!-- Talking points: comments become the presenter notes. -->
```

## Export

```bash
uv run tools/build_pptx.py radar.md       # radar.pptx: editable; exit 1 if a slide overflows
uv run tools/diff_pptx.py radar.pptx      # text edited in PowerPoint since the last build
uv run tools/render_pptx.py radar.pptx    # renders/radar/*.png (Windows + PowerPoint only)
```

- **PDF**: click the Marp icon (top right of the editor) → **Export Slide Deck…** → PDF.
  Presenter notes are left out.
- **HTML**: the same, choosing HTML. Open it and press `P` for the presenter view with notes.
- **PowerPoint**: `build_pptx.py` above. Keep editing the `.md` for as long as you can, and do
  only the last touches in PowerPoint.
- **Slide images**: `render_pptx.py` drives PowerPoint so Claude can look at the built slides
  and catch what the overflow check can't.

The `.pptx` and the HTML carry your presenter notes; the PDF doesn't. Check before you send.

### Edited in PowerPoint?

The build goes one way, `.md` to `.pptx`. If the `.pptx` was saved in PowerPoint since its last
build, `build_pptx.py` stops instead of overwriting those edits. To bring them back:

1. `uv run tools/diff_pptx.py radar.pptx` builds the `.md` afresh and shows, slide by slide,
   every line of text that differs: wording, bullets, table cells, diagram labels, notes.
2. Carry the changes into `radar.md`, or ask Claude: *"bring the changes diff_pptx.py shows
   into radar.md"*. Check `git diff`.
3. `uv run tools/build_pptx.py radar.md --force` rebuilds.

Only text comes back. Positions, sizes and colours don't: the `.md` doesn't hold them, and the
build works them out each time. A picture added in PowerPoint shows as `[picture: name]`; save
it into `figs/` and add it to the `.md` by hand.

## Markdown that becomes PowerPoint

`build_pptx.py` reads a subset of what Marp shows. Its docstring explains how, and
[CLAUDE.md](CLAUDE.md#marp-formatting) lists everything it understands. In short:

| You write | You get in PowerPoint |
| --- | --- |
| `# Title`, `## Subheading` | title placeholder, grey subheading |
| bullets, numbers, `**bold**`, `*italic*`, `` `code` ``, links | the same, in theme colours |
| a table | a table with an accent header row |
| `> text` | a callout box at the bottom of the slide |
| `![w:1100](figs/x.svg)` | the figure as editable shapes (PNG and JPG as pictures) |
| `<!-- notes -->` | presenter notes |
| `<!-- _class: cards -->`, `cols`, `dense`, `title` | the same layout |
| `<!-- header: "1 · Part" -->` | a part label, and a PowerPoint section |

An SVG figure may use boxes, circles, lines, elbows (`<polyline>`), polygons, paths with
curves, arrowheads, and mixed bold and plain text on one line (`<tspan>`);
[CLAUDE.md](CLAUDE.md#figures) has the list, and the appendix of `radar.md` an example of each.

Maths, HTML, background images and footers show in the preview but not in the `.pptx`; the
build warns about each.

The look lives in one file, [tools/plain.css](tools/plain.css), like a LaTeX `.sty`. Change
`--accent` there and both the preview and the PowerPoint follow. The figures keep their own
colours; ask Claude to recolour them too.

## Why this way

- **The deck is text you own.** You can read every word, diff it, keep it in git and copy
  slides between talks. Claude edits the same text you read, so every change is visible.
- **The look is separate from the content.** One CSS file; Claude can't drift the style slide
  by slide.
- **It ends in a normal PowerPoint file.** Text boxes, tables, diagrams as shapes, notes:
  colleagues who live in PowerPoint can carry on.

Other ways, and where they're better:

- **Copilot in PowerPoint, or Gemini**: quick to a first draft from a prompt or a document. But
  the wording and the layout are theirs, later changes happen by chat or by hand inside the
  slides, and there is no text source to diff, review or reuse.
- **Claude with LaTeX Beamer**: also plain text, and still the better choice for a talk full of
  equations. But it ends as a PDF that colleagues without LaTeX can't edit, and every change
  is a compile.

What this way costs: a one-time setup; `build_pptx.py` reads only a subset of Markdown; text
edited in PowerPoint comes back through a diff and a merge, not by itself, and layout changes
don't come back at all; maths is plain text in the `.pptx`.

## Files

```text
radar.md, radar.pptx   the example deck and its PowerPoint build
CLAUDE.md              what Claude reads first: context to ask for, guardrails, formatting
CONTRIBUTING.md        how to change the template, and what to check first
figs/                  figures: SVG diagrams (editable in PowerPoint), PNG plots
tools/plain.css        the Marp theme: colours, fonts, layouts
tools/build_pptx.py    .md -> editable .pptx
tools/diff_pptx.py     .pptx edits -> a diff against the .md
tools/render_pptx.py   .pptx -> PNG per slide (Windows + PowerPoint)
docs/                  images for this README
.vscode/               registers the theme with Marp; recommends the extensions
```

Start a new talk by copying `radar.md`, or by asking Claude for one.

Improvements welcome: see [CONTRIBUTING.md](CONTRIBUTING.md).

## Licence

MIT. See [LICENSE](LICENSE).
