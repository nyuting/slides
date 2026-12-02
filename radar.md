---
marp: true
theme: plain
paginate: true
size: 16:9
title: AI in R&D
---

<!-- _class: title -->
<!-- _paginate: false -->

# AI in R&D

## A researcher's view

Yuting

23 Nov 2026

<!--
What this talk is about: two things. How I use AI as an engineer, and how I made these slides with it, so you can try it yourself. Questions any time.
-->

---

<!-- header: "1 · AI in R&D" -->

# AI as statistical and computational tools

*Function approximators · better fit to data · computation in high dimensions*

![w:1136](figs/ai-in-the-chain.svg)

Keep the physics and statistics; learn only what's hard to write down. **Not a full black box.**

<!--
What this part is about: where AI fits in an engineering chain we already understand.

Talking points
- I treat AI as statistical and computational tools: function approximators that fit the data better than a hand-written model, and that compute in high dimensions where classical methods struggle.
- The grey row is the classical chain, the same stages as the radar-forge user guide: sensor samples, signal processing into a range-Doppler map, scene model, detection, tracking.
- The blue boxes are two of the radar-forge intern tasks: each puts a learned piece next to the classical block it would replace, and asks one question: does it do better, on a problem we control, at the same false-alarm rate? Open questions, not results.
- Signal processing (task 6): deep unrolling turns a fixed number of iterations of a sparse solver into trainable layers. Does it separate two close targets better than a Taylor taper, at the same false-peak rate?
- Tracking (task 5): the tracker is already a hand-written world model, with a state, a motion model and an observation model. Where does a learned one, with learned dynamics, beat it?
- If asked, the other tasks: a learned score inside track-before-detect (4), extreme value theory for detection thresholds (8), a graph network (GNN) for data association (9), and conformal prediction to check the tracker's error bars (7). EVT and conformal prediction are statistics, not deep learning.

SO WHAT → Each piece targets a known weak spot in an algorithm we already use. If it wins, it upgrades a pipeline that already exists, so there's no new system that has to find its own way to the field. The tasks are set up to find out whether it wins, at the same false-alarm rate.

WHY US → Commercial AI doesn't have our sensor physics, our data, or our constraints (classification, size/weight/power, assurance). The value is in coupling domain models with AI, and that can't be bought.
-->

---

<!-- _class: dense -->

# Glossary

| Term | In one line |
|---|---|
| **Function approximator** | A model with many adjustable numbers, fitted to data; a neural network is one |
| **Deep unrolling** | An iterative algorithm turned into a trainable network: fast and still interpretable |
| **World model** | How a scene changes over time, to predict and plan; a tracker is a hand-written one |
| **EVT** (extreme value theory) | Fits the far tail of a distribution, to set thresholds for rare false alarms from fewer samples |
| **Conformal prediction** | Error bars set from held-out data that hold at a chosen rate, on average, with few assumptions |
| **GNN** (graph neural network) | Passes messages between linked items, e.g. tracks and measurements |
| **LLM** (large language model) | A network trained to predict the next token of text |
| **Token** | A word or part of a word: what a language model draws, one at a time |
| **Temperature** | How much randomness goes into each draw: low repeats the likeliest, high explores |
| **Prompt** | Everything the model is given before it draws: your question, files, earlier messages |

<!--
Reference only. Skip unless asked, or point back to it when a term comes up.
GNN here is the graph neural network, not the global nearest neighbour assignment our trackers use.
The radar terms (CFAR, TBD, Kalman filter) are left out on purpose: this audience uses them daily.
-->

---

# Hybrid advantage

- Domain + AI expertise → **niche algorithms** tuned to our data and speed limits
- AI helps most where the model is **mismatched or unknown**, or **compute** is the bottleneck
- Where the classical algorithm is already optimal, AI **may not** do better, so we skip it
- Knowing where not to use AI saves time and effort. Use it where it beats the classical optimum.

<!--
Talking points
- The value is in the combination. People who know both the domain and AI can build niche algorithms that generic models won't.
- Equally important: when the existing algorithm is already optimal for its assumptions, AI doesn't necessarily beat it.
- Example, from intern task 4: a steady target in Gaussian noise. There the likelihood ratio test is already the best detector at a fixed false-alarm rate (Neyman-Pearson), so if the model is right, a learned score can at best match it. Learning can only help where that model is wrong: clutter that isn't Gaussian, targets that fluctuate or manoeuvre.
- The task asks for that argument from detection theory before anything is trained. Predict first, then test.
-->

---

# Generative AI: a biased magic bag

![w:1000](figs/magic-bag.svg)

- Biased toward the patterns it has seen: the output is **plausible**, not necessarily **true**
- The prompt tilts the bag: **ask better, draw better**

<!--
Talking points
- How I think about LLMs, and generative models in general: a magic bag.
- Training fills the bag with patterns from the data, weighted by how often they appeared.
- The prompt tilts the bag toward some patterns. We jiggle it (the randomness, or "temperature"), draw one token (a word or part of a word), add it to the text, and draw again.
- So the output is what's likely given what it has seen, not what's true. It sounds fluent and confident either way.
- Image and video generators also draw from what they've seen, though most refine a whole picture step by step instead of one token at a time.
- Two consequences: rigor stays human, because checking is the job; and the prompt shapes the draw. The next slide applies that to people, and part 2 to making these slides.
-->

---

<!-- _class: dense -->

# "So what?" is a prompt

Asked straight after an idea, here is what it may draw out:

| Emotional response | Likelihood | What comes out |
|---|---|---|
| Defensive, frustrated: *"they don't even listen"* | ~35% | Pushback |
| Doubt, panic: *"did I miss the point?"* | ~30% | Stumble |
| Embarrassed, flustered: *"not ready, brain freeze"* | ~20% | Ramble |
| Focused: *"fair question, let me connect the dots"* | ~15% | Pivot to business impact, often not far enough |

**Explore first**, then align: *"What are your thoughts?"* · *"What matters most to you?"*

> **Your view?** When you ask "so what?", what are you hoping to hear?

<!--
Talking points
- Borrowing the magic bag: a question is a prompt, and it tilts what comes out.
- When "so what?" is the first response to an idea, this is roughly what it draws out of me. My own estimate, and it depends on my mood that day. Not a survey.
- About 85% of the time it draws out a defensive, stumbling or rambling answer. Even the best 15% tends to pivot to business impact too early, so the bigger version of the idea never gets said.
- I'm not against the question. Impact matters. It's the order: understand and explore the idea first, then ask.
- Better prompts: "What are your thoughts?" draws out the thinking. "What matters most to you?" lines it up with priorities. They work in both directions.

ASK → When you ask "so what?", what are you hoping to hear? And when you're asked it, what helps you answer?
-->

---

<!-- header: "2 · How these slides were made" -->

# How these slides were made

![w:1100](figs/workflow.svg)

- One Markdown file holds the slides and the notes; one CSS file holds the look
- Claude Code drafted from my notes; we agreed the outline, then I edited the text

<!--
What this part is about: what the first part physically is (a text file), and how you can make one.

Talking points
- The slides are radar.md: plain text, with the presenter notes as comments. Marp shows it live in VS Code and exports the PDF. A short Python script, build_pptx.py, writes the PowerPoint, with the diagrams as real shapes.
- Claude Code works on the same files I do. I don't ask it for "a deck"; I give it material and context, it drafts, I push back, it edits.
- Everything is on GitHub at github.com/nyuting/slides, this deck included.
-->

---

# A context-rich prompt

- **Brain dump, structured**: ordered bullets, plus references (old decks, papers, repos)
- **Audience**: e.g. radar research engineers, so no need to explain CFAR
- **Format and pacing**: technical but friendly, 1 hour with discussion, SO WHAT and WHY US
- **Purpose**: why this deck, why me, what I'm trying to say, what I'll do next
- **Tools**: Marp `.md`, built to `.pptx` and `.pdf`

> **Missing one?** The repo's `CLAUDE.md` tells Claude to ask for it before writing.

<!--
Talking points
- The magic bag again: the prompt tilts the bag. A one-line prompt draws the average deck on the topic, full of buzzwords. A context-rich prompt draws something closer to what I would say.
- For this deck: the brain dump was a keep/remove list against an older deck of mine, plus the radar-forge intern tasks. Audience: you. Format: an hour, with discussion. Purpose: share how I think about AI, and a way of making slides you can reuse. Tools: Marp, PowerPoint, PDF.
- Claude doesn't know your results, your audience or why you're presenting. If you don't say, it fills the gap with something plausible.
-->

---

<!-- _class: cards -->

# Guardrails I give Claude

- **An honest engineer's voice**
  Plain and conversational, no buzzwords; say what isn't known
- **White box**
  Block diagrams, a glossary, enough of the mechanics to build intuition
- **Structure that flows**
  One idea per slide, one story; no table unless the rows truly pair
- **A conversation, not a pitch**
  Open questions, other ways to frame it, and what each part is about

> **Pasted something an LLM wrote?** Cut the hype, then check what's left.

<!--
Talking points
- These live in CLAUDE.md, which Claude Code reads before it starts, so you don't repeat them in every prompt. Edit them to your taste.
- Voice: an engineer talking to engineers, not a brochure.
- White box: show how it works. A block diagram and a glossary do more than an adjective.
- Structure: don't force a neat comparison table when the two sides aren't one-to-one. Asides go to the notes, so they don't derail the technical thread.
- Conversation: a talk starts a conversation. Questions on the slides, and other ways to frame a question ("So what?" or "What matters most to you?").
- Vetting: LLM-written surveys overstate and invent. Keep only what you can check, and check it.
- Process: agree the outline first, then write the .md, build, look at the slides, and ask Claude how to improve them. A few rounds.
-->

---

# One slide in Markdown

The slide before this one, as written (shortened):

```markdown
<!-- _class: cards -->

# Guardrails I give Claude

- **An honest engineer's voice**
  Plain and conversational, no buzzwords; say what isn't known

> **Pasted something an LLM wrote?** Cut the hype, then check what's left.

<!-- Talking points: anything in a comment becomes the presenter notes -->
```

- `---` on a line of its own starts the next slide
- `<!-- _class: cards -->` picks the layout: `title`, `cards`, `cols` or `dense`

<!--
Talking points
- This is all there is to a slide. Claude writes it, you read it, and either of you can change one word without touching the layout.
- The full list of what the PowerPoint builder understands is in the README.
-->

---

<!-- _class: cols -->

# Edit and export

- **Edit**
  - Open the `.md` in VS Code
  - Open the preview to the side; it updates as you type
  - Or ask Claude to make the change
- **PDF**
  - Marp icon, top right of the editor
  - Export Slide Deck → PDF
  - The notes stay out
- **PowerPoint**
  - Run the command below
  - Edit `radar.pptx` as usual
  - A rebuild overwrites those edits

```bash
uv run tools/build_pptx.py radar.md      # writes radar.pptx
```

<!--
Talking points
- Edit in the .md for as long as you can: it is faster, and Claude can help. Move to PowerPoint only for the last touches.
- If someone edits the .pptx, the build stops rather than overwrite it. diff_pptx.py shows the text they changed, so it can go back into the .md. Layout changes don't come back.
- The README has the one-time setup: VS Code, the Claude Code and Marp extensions, Python.
-->

---

# Things to try

- **Edit a diagram in PowerPoint**: the figures are shapes, not pictures; ungroup, move, retype
- **Recolour**: `--accent` in `tools/plain.css`, or in PowerPoint, Design → Variants → Colors
- **Read the presenter notes**: the talking points sit under each slide, as `<!-- -->` comments
- **Ask Claude for a figure**: *"draw the processing chain as an SVG in figs/"*; it comes out editable
- **Present from HTML**: export to HTML, then press `P` for the presenter view with notes

<!--
Talking points
- Open radar.pptx and click a diagram: every box and arrow is a shape.
- The figures keep their own colours when you change --accent; ask Claude to recolour them too. In PowerPoint, Design → Variants → Colors recolours everything, figures included.
-->

---

<!-- _class: title -->
<!-- _header: "" -->
<!-- _paginate: false -->

# Is this useful?

## What other AI tool would you like to learn about?

Template and this deck: [github.com/nyuting/slides](https://github.com/nyuting/slides)

<!--
Stop presenting, start listening. Write down the tools people name: they are the next session.
-->

---

<!-- header: "Appendix · Figure patterns" -->

# When to try AI on a stage

![w:1100](figs/try-ai-flow.svg)

- The hybrid-advantage slide as a decision: predict first, then train

<!--
What this part is about: three figures that show what an SVG in figs/ can hold and still come out as shapes in PowerPoint. Each is a pattern to copy, with content from earlier in the talk.

Figure pattern: a decision. The diamond is a <polygon points="...">; the two answers start with a bold word, written as <tspan font-weight="600"> inside the <text>; the elbow arrows are <polyline points="..."> with marker-end.

Talking points
- Same point as the hybrid-advantage slide: if the classical algorithm is optimal for the data, a learned piece can at best match it, so we skip it.
- Where the model is mismatched or unknown, that is where a learned piece can win. Task 4 asks for the detection-theory argument before anything is trained.

Next: the same graph a GNN works on, drawn with curves.
-->

---

# Data association as a graph

![w:1100](figs/association.svg)

- A **GNN** passes messages along every candidate pair, both ways

<!--
Figure pattern: a graph with curved links. Each link is a <path d="M x,y Q cx,cy x,y"> with marker-start and marker-end; the build cuts each curve into short straight pieces. The captions use letter-spacing, and the note at the bottom right mixes a bold accent <tspan> with plain text.

Talking points
- The tracker has to decide which measurement belongs to which track. Most pairs are clear; m2 and m4 each fit two tracks.
- Intern task 9 asks whether a graph network, passing messages between tracks and measurements, resolves those better than the assignment our trackers use now. An open question, not a result.

Next: the loop that made these slides.
-->

---

# The loop behind each deck

![w:1100](figs/slide-loop.svg)

- The `CLAUDE.md` process, as a figure: build and look every round

<!--
Figure pattern: a pipeline with a loop back. The row is <rect>s joined by <line>s; the loop is one <polyline> with four points and a marker-end, so it stays a single shape you can drag in PowerPoint.

Talking points
- Outline first, then the .md, then build: every WARNING is fixed by cutting text, not shrinking the font.
- Look at every slide, then ask what to change, and go round again from the .md. A few rounds is normal.
-->
