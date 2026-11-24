# Contributing

Two kinds of contribution are welcome: a deck of your own (keep it in your fork or copy), and
changes to the template itself: the tools, the theme and the docs.

## The `.md` is the source

- Edit the `.md`; the `.pptx` is built from it. Commit the two together, so they match:
  `uv run tools/diff_pptx.py radar.pptx` should print no differences.
- If the `.pptx` was edited in PowerPoint (by you or a reviewer), `build_pptx.py` stops rather
  than overwrite it. Run `diff_pptx.py`, carry the text changes into the `.md`, check
  `git diff`, then rebuild with `--force`. Only text comes back: layout changes made in
  PowerPoint don't.
- This repo is public. Keep internal or sensitive material out of it, and remember the presenter
  notes ship inside the `.pptx` and the HTML.

## Changing the template

- Format and lint the scripts with ruff; its settings are in `tools/ruff.toml`.
- Keep `build_pptx.py` one file that runs with `uv run`, so it can be copied anywhere. A new
  dependency says in the pull request what it buys.
- Adding a layout takes four edits: its CSS in `tools/plain.css`, a `draw_NAME()` in
  `tools/build_pptx.py`, a row in the [CLAUDE.md](CLAUDE.md#marp-formatting) table, and a line in
  the README's cheat sheet.
- A change to how slides look is checked on the slides themselves, not only in the code.

## Before a pull request

```bash
uv run tools/build_pptx.py radar.md       # exit 0, no warnings
uv run tools/diff_pptx.py radar.pptx      # "No text differences"
uvx ruff format tools/                    # then: uvx ruff check tools/
uv run tools/render_pptx.py radar.pptx    # Windows + PowerPoint: look at renders/radar/
```

Without Windows and PowerPoint, check the Marp preview instead of the rendered slides.

## Pull requests and issues

- One change per pull request, with a title that says what changed, for example
  `feat(build): support PNG images` or `docs(readme): explain the theme file`.
- If some Markdown doesn't convert the way you expect, open an issue with the snippet, what you
  expected and what you got.
