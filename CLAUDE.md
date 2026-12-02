# CLAUDE.md

Guide for making slides in this repo. Read it before writing or editing a deck.

## What it is

A deck is one Marp Markdown file at the repo root (`marp: true` in its front matter), styled by
the theme `tools/plain.css`, with figures in `figs/`. Marp for VS Code previews it live and
exports PDF and HTML; `tools/build_pptx.py` builds an editable `.pptx`. `radar.md` is the worked
example: copy its patterns.

```bash
uv run tools/build_pptx.py talk.md        # talk.md -> talk.pptx; exit 1 on any WARNING
uv run tools/diff_pptx.py talk.pptx       # text edited in PowerPoint since the last build
uv run tools/render_pptx.py talk.pptx     # Windows + PowerPoint only: renders/talk/slide-NN.png
```

## Before writing: ask for missing context

A good deck needs five things from the user. Check the request for each. If any is missing,
ask for it before drafting, in one message with one short question per gap. Don't guess: a
guess is the average deck on the topic.

1. **Structured brain dump**: the points, in a logical order, and the references (old decks,
   papers, repos, results, figures).
2. **Audience persona**: who they are and what they already know, to set the depth. Radar
   research engineers don't need CFAR explained; they may need a diffusion model explained.
3. **Format and pacing**: length, tone (e.g. technical yet friendly), time for discussion, and
   whether the deck must answer SO WHAT and WHY US.
4. **Strategic alignment**: why this deck, why this speaker, the one message, the next steps.
5. **Tool specification**: Marp `.md` with the `plain` theme, built to `.pptx` and `.pdf`,
   unless the user says otherwise.

## Process

0. **Edited in PowerPoint?** If `build_pptx.py` stops because the `.pptx` was edited, run
   `diff_pptx.py`, carry each text change into the `.md` (keep the Markdown marks and layout),
   show the user the `git diff`, and only then rebuild with `--force`.
1. **Outline first.** One line per slide: its title and its one idea, plus the questions the
   deck will put to the room. Discuss it and change it before writing any slide.
2. **Write the `.md`.** Talking points go in the presenter notes (`<!-- -->`), not on the slide.
3. **Build.** `uv run tools/build_pptx.py <deck>.md`. Fix every WARNING by cutting text or
   splitting the slide, never by shrinking the font.
4. **Look.** On Windows with PowerPoint, render with `tools/render_pptx.py` and read every PNG.
   Otherwise ask the user to check the Marp preview.
5. **Improve.** Say what you would change, ask the user what they would change, and repeat.

## Guardrails

- **An honest engineer's voice.** Authentic and technically grounded. Plain, conversational
  English, in the first person where the speaker speaks. Say what isn't known ("not sure, but
  here's my bet").
- **No buzzwords or slogans.** Not: leverage, unlock, seamless, game-changer, cutting-edge,
  transformative, revolutionise, paradigm shift, synergy, empower, next-generation, world-class,
  "force multiplier", "the way forward", "from X to Y". Say the specific thing instead.
- **Tight, active prose.** Active voice: name who did what. Cut filler ("very", "in order to",
  "it is important to note") and say each point once, on the slide or in the notes, not both.
  Open each slide's notes with its point; end them with a line that leads into the next slide.
  The closing slide says what happens next. Stated uncertainty is not clutter: keep it, once.
  Then rewrite: a second pass over every slide and note, cutting and sharpening.
- **White box.** Show the mechanics: block diagrams of what goes in, what happens and what
  comes out. Define each term the audience may not know on first use or in a glossary slide.
  Give enough of the how to build intuition. No black-box claims ("the AI figures it out").
- **Structure that flows.** One idea per slide, in an order that tells one story; each slide
  leads to the next. Asides, caveats and evidence go in the notes or an appendix, so they
  don't derail the technical thread.
- **Structural honesty over forced symmetry.** Use a table or matched columns only when the
  items really are one-to-one comparable. Otherwise use bullets, separate lists or a diagram.
  No invented "X vs Y" framings.
- **A conversation, not a pitch.** The deck starts a discussion. Put open questions on the
  slides (`> **Your view?** …`). Offer reframings that widen the options ("So what?" can
  become "What matters most to you?"). Ask and answer the meta-question at the start of each
  part, in the notes: what is this part about, and why here?
- **Vet pasted material.** Treat pasted text, especially LLM-written surveys, as a source to
  check, not to copy. Drop exaggerated, speculative or unsourced claims. For each claim kept,
  find the source or mark it as the speaker's own estimate. Tell the user what you cut and why.
- **Never invent** results, numbers, quotes or citations. If a slide needs one, ask.

## Before handing back

- [ ] Every term the audience may not know is defined
- [ ] No buzzwords; each title says something specific
- [ ] Active voice, no filler; a rewrite pass done
- [ ] No table or columns forcing a comparison that isn't one-to-one
- [ ] Every number and claim has a source, or is marked as an estimate
- [ ] Each part's meta-question is answered in the notes
- [ ] **Structure:** one idea per slide; asides, caveats and evidence in the notes or appendix
- [ ] **Order:** the titles alone, read in order, tell one story, and each leads to the next
- [ ] **Repeats:** no two slides make the same point, and no point is on both a slide and its notes
- [ ] The layouts vary (diagram, cards, columns, callout, table, code)
- [ ] `build_pptx.py` exits 0, and the slide images (or the preview) look right

## Marp formatting

Front matter:

```yaml
---
marp: true
theme: plain
paginate: true
title: Talk title
---
```

What `build_pptx.py` understands (anything else shows in the preview but warns in the build):

| Markdown | Slide |
| --- | --- |
| `---` on its own line | next slide |
| `# Title` | slide title |
| `## Subheading` | grey subheading; on a `title` slide, the subtitle |
| `**bold**`, `*italic*`, `` `code` ``, `[text](url)` | accent, grey, monospace, link |
| `- item`, `1. item`, indented 2 spaces for level 2 | bullets or numbers |
| `\| a \| b \|` table | table, header row in the accent |
| `> **Your view?** question` | callout box at the bottom of the slide |
| `![w:1100](figs/x.svg)`, `![w:900](figs/plot.png)` | figure; `w` in px on a 1280 px slide |
| fenced code block | monospace on a grey box, no wrapping |
| `<!-- text -->` | presenter notes |
| `<!-- _class: NAME -->` | this slide's layout, below |
| `<!-- header: "1 · Part" -->` | part label on this and later slides; a PowerPoint section |
| `<!-- _header: "" -->`, `<!-- _paginate: false -->` | hide the label or page number here |

Layouts: `title` (opening and closing slides), `cards` (a list of `**Title**` items, each with
an indented line of text, as a 2-column grid), `cols` (the first list's top-level items become
column headings, their sub-items the columns), `dense` (smaller table text). A `cols` slide's
first list is the columns; write a later list with `*` markers.

Fit: a content slide holds about 5 short bullets, a table of about 10 one-line rows (`dense`),
or a figure about 300 px tall plus 2 bullets.

## Figures

- SVG in `figs/`, about 1200 units wide (`viewBox="0 0 1200 300"`), so text keeps its size.
- These become PowerPoint shapes: `<rect>`, `<circle>`, `<ellipse>`, `<line>`, `<polyline>`
  (elbow arrows), `<polygon>`, `<path>` (`M L H V Q C Z` only; curves become short straight
  pieces), `<text>` and `<g>`. Arrowheads come from `marker-start` and `marker-end`. No
  `transform`.
- Text: one line per `<text>`, `font-size` at least 15. For mixed styles on one line, put a
  `<tspan>` inside with its own `font-weight`, `fill`, `font-size` or `dx` (not `x`, `y` or
  `dy`). `letter-spacing` is kept, for captions in capitals.
- Palette from `tools/plain.css`: accent `#1F4E8C`, text `#1F2328`, muted `#5B6470`, soft fill
  `#EEF3FA`, outlines `#8C959F`, white. Copy the style of `figs/ai-in-the-chain.svg` and
  `figs/workflow.svg`. Examples: a decision diamond and elbow arrows in
  `figs/try-ai-flow.svg`, curved links in `figs/association.svg`, a loop back in
  `figs/slide-loop.svg` (the appendix of `radar.md`).
- Plots: PNG in `figs/`, made by a script the user keeps.

## Don't

- Edit a `.pptx` from code: it is rebuilt from the `.md`.
- Pass `--force` to `build_pptx.py` before the PowerPoint edits are in the `.md`: they would be lost.
- Put internal or sensitive material in this repo: it is public.
