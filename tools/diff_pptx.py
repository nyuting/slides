# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0", "Pillow>=10.1", "lxml>=5.0"]
# ///
"""Show the text edits made in a .pptx since it was built from its .md.

Usage, from the repo root:

    uv run tools/diff_pptx.py radar.pptx              # compares with a fresh build of radar.md
    uv run tools/diff_pptx.py radar.pptx talk.md      # when the names differ

build_pptx.py goes one way, .md -> .pptx. When someone edits the .pptx in PowerPoint, this shows
what they changed, so the changes can go into the .md before the next rebuild:

1. Build the .md again, into a temporary file.
2. Write out the text of both, slide by slide: titles, text, bullets, cards, callouts, table
   rows, diagram labels and presenter notes. Bold, italic, code and links get their Markdown
   marks back, so a changed line reads like the .md line it came from.
3. Print the differences: '-' lines are the .md's version, '+' lines the edited file's.
   Exit 0 if nothing changed, 1 if something did.

What comes back: wording, added or deleted lines, table cells, diagram labels, notes, and
slides added or removed. What can't: positions, sizes and colours (the .md doesn't hold them;
build_pptx.py works them out each time), and pictures added in PowerPoint, which show up as
[picture: name] for you to save into figs/ by hand.

Then edit the .md (or ask Claude: "bring the changes diff_pptx.py shows into radar.md"), check
`git diff`, and rebuild with `uv run tools/build_pptx.py radar.md --force`.
"""

from __future__ import annotations

import difflib
import sys
import tempfile
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

import build_pptx  # the script next to this one

SKIPPED_SHAPES = {"Slide number"}  # renumbers itself; not an edit
TITLES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}


def run_style(run: Any) -> tuple[bool, bool, bool, str | None]:
    """(bold, italic, code, link) of a run."""
    f = run.font
    link = run.hyperlink.address if run.hyperlink and run.hyperlink.address else None
    return bool(f.bold), bool(f.italic), f.name == build_pptx.CODE_FONT, link


def paragraph_md(paragraph: Any, marks: bool = True) -> str:
    """A paragraph as one Markdown line: runs of one style merged, then marked."""
    groups: list[tuple[tuple[bool, bool, bool, str | None], str]] = []
    for run in paragraph.runs:
        style = run_style(run)
        if groups and groups[-1][0] == style:
            groups[-1] = (style, groups[-1][1] + run.text)
        else:
            groups.append((style, run.text))
    text = ""
    for (bold, italic, code, link), chunk in groups:
        if not marks or not chunk.strip():
            text += chunk
        elif code:
            text += f"`{chunk}`"
        elif link:
            text += f"[{chunk}]({link})"
        elif bold:
            text += f"**{chunk}**"
        elif italic:
            text += f"*{chunk}*"
        else:
            text += chunk
    p_pr = paragraph._p.pPr
    if p_pr is not None and p_pr.find(build_pptx.qn("a:buAutoNum")) is not None:
        text = "1. " + text
    elif p_pr is not None and (char := p_pr.find(build_pptx.qn("a:buChar"))) is not None:
        text = ("  - " if char.get("char") == "\N{EN DASH}" else "- ") + text
    return text


def cell_md(cell: Any) -> str:
    """A table cell as one Markdown line."""
    return " ".join(paragraph_md(p) for p in cell.text_frame.paragraphs).strip()


def shape_lines(shape: Any) -> list[str]:
    """The text of one shape, as Markdown-like lines."""
    if shape.name in SKIPPED_SHAPES:
        return []
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:  # a diagram: one line per label
        return [line for child in shape.shapes for line in shape_lines(child)]
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        return [f"[picture: {shape.name}]"]
    if getattr(shape, "has_table", False) and shape.has_table:
        rows = shape.table.rows
        return ["| " + " | ".join(cell_md(c) for c in row.cells) + " |" for row in rows]
    if not shape.has_text_frame:
        return []
    is_title = shape.is_placeholder and shape.placeholder_format.type in TITLES
    marks = not (is_title or shape.name == "Part label")  # both are bold all through
    lines = [paragraph_md(p, marks=marks) for p in shape.text_frame.paragraphs]
    lines = [line for line in lines if line.strip()]
    if is_title:
        return ["# " + " ".join(lines)] if lines else []
    if shape.name == "Callout":
        return ["> " + line for line in lines]
    if shape.name == "Part label":
        return ["header: " + " ".join(lines)]
    return lines


def dump(path: Path) -> list[str]:
    """Every slide's text and notes, in order, one line per paragraph."""
    out = []
    for n, slide in enumerate(Presentation(str(path)).slides, 1):
        out.append(f"=== slide {n}")
        for shape in slide.shapes:
            out.extend(shape_lines(shape))
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.splitlines()
            out.extend("note: " + line for line in notes if line.strip())
    return out


def main(argv: list[str]) -> int:
    if len(argv) not in (2, 3) or argv[1] in ("-h", "--help"):
        print("usage: uv run tools/diff_pptx.py DECK.pptx [DECK.md]")
        return 2
    edited = Path(argv[1])
    source = Path(argv[2]) if len(argv) == 3 else edited.with_suffix(".md")
    for path in (edited, source):
        if not path.exists():
            print(f"error: {path} not found")
            return 2
    with tempfile.TemporaryDirectory() as tmp:
        fresh = Path(tmp) / "fresh.pptx"
        build_pptx.build(source, fresh)
        before, after = dump(fresh), dump(edited)
    diff = list(
        difflib.unified_diff(
            before, after, f"{source} (built fresh)", f"{edited}", n=2, lineterm=""
        )
    )
    if not diff:
        print(f"No text differences: {edited} matches {source}.")
        return 0
    print("\n".join(diff))
    print(
        f"\nCarry these into {source}, check `git diff`, then rebuild with:\n"
        f"  uv run tools/build_pptx.py {source} --force"
    )
    return 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
