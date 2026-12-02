# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0", "Pillow>=10.1", "lxml>=5.0"]
# ///
"""Build an editable PowerPoint file from a Marp Markdown deck.

Usage, from the repo root:

    uv run tools/build_pptx.py radar.md              # writes radar.pptx next to it
    uv run tools/build_pptx.py radar.md out.pptx
    uv run tools/build_pptx.py radar.md --force      # overwrite even if edited in PowerPoint

Why: Marp's own PowerPoint export puts each slide in as one picture. This script writes native
PowerPoint instead (titles, text boxes, tables, diagrams as shapes, presenter notes) in the
colours of the deck's theme, so the file can be edited like any other. It reads only the
Markdown listed below, not everything Marp can show. Exit code 1 means it printed a WARNING:
fix the .md and run it again.

It goes one way only. If the .pptx was saved in PowerPoint since its last build, it stops
rather than overwrite those edits: tools/diff_pptx.py shows them, you carry them into the .md,
then rebuild with --force.

How it works
------------
1. Read     the .md -> one SlideSpec per `---`, each a list of Blocks (title, list, table...).
2. Measure  PowerPoint does not lay out a slide for us, so each block's height is worked out
            here, by wrapping its words with the real font's character widths (Pillow).
3. Draw     blocks go top to bottom under the title; callouts are pinned to the bottom.
4. Finish   theme colours and font, 16:9 page, PowerPoint sections, document title.

What you write -> what you get
------------------------------
    # Title                     the slide title (a real title placeholder)
    ## Subheading               grey subheading
    Plain text                  a paragraph: **bold** in the accent, *italic* in grey,
                                `code` in monospace, [text](url) as a link
    - item  /  1. item          bullets or numbers, two levels (indent the second by 2 spaces)
    | a | b |                   a table; the first row is the header
    > text                      a callout: a box pinned to the bottom of the slide
    ![w:900](figs/x.svg)        an SVG becomes editable shapes; a PNG or JPG, a picture.
                                w: is the width in px on a 1280 px wide slide
    ``` ... ```                 a code block, in monospace on a grey box
    <!-- any text -->           presenter notes
    <!-- _class: cards -->      this slide's layout (below)
    <!-- header: "1 · Part" --> a small label top left on this and later slides, and a
                                PowerPoint section; <!-- _header: "" --> hides it on one slide

Layouts (the same names as in tools/plain.css)
----------------------------------------------
    title    opening or closing slide: centred, an accent bar on the left. A # title, a
             ## subtitle, then lines of grey text
    cards    the list becomes a 2-column grid of boxes. Each item is a **bold** first line
             (the card's title), then an indented line (the card's text)
    cols     the first list becomes columns: each top-level item is a column heading, its
             sub-items are that column's bullets
    dense    smaller table text, for a long table

Words used in this file
-----------------------
    SlideSpec  what the .md says about one slide: its blocks, notes, layout and header
    Block      one piece of a slide: title, paragraph, list, table, callout, image or code
    Run        a stretch of text in one style (bold, italic, code or link)
    callout    a "> quote": a box pinned to the bottom of the slide, for a question to the room
    header     the small part label top left; each new one starts a PowerPoint section
    PALETTE    the theme colours; shapes in them follow PowerPoint's Design > Variants > Colors

SVG figures may use <rect>, <circle>, <ellipse>, <line>, <polyline>, <polygon>, <path> (M L H V
Q C Z; curves become short straight pieces), <text> (one line each; a <tspan> inside it takes
its own font-weight, fill, font-size and dx, for mixed styles on one line; letter-spacing is
kept) and <g> (to share attributes). Lines, polylines and paths get arrowheads from
marker-start or marker-end. That is enough for block diagrams; anything else is skipped with a
warning.

Sections of this file
---------------------
    Settings ......... page size, margins, font sizes, the default colours
    Theme ............ read the colours from tools/<theme>.css
    Read ............. Markdown -> SlideSpec and Block
    Measure .......... text widths and line wraps, so blocks don't overlap
    Draw blocks ...... one draw_* function per kind of block
    Draw SVG ......... an SVG figure -> native shapes
    Build slides ..... the title slide and the content slide
    Finish ........... theme, page size, sections, save
    Main

To add a layout: style section.NAME in tools/plain.css, write draw_NAME() under Draw blocks,
and call it from build_content_slide() where the other classes are checked.
"""

from __future__ import annotations

import re
import sys
import uuid
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import datetime, timezone
from itertools import pairwise
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

TOOLS = Path(__file__).resolve().parent

# ============================================================================ Settings
# The slide is 13.333 x 7.5 in: Marp's 1280 x 720 px at 96 px per inch, so the numbers in
# plain.css carry over (px / 96 = inches, px x 0.75 = points).
SLIDE_W, SLIDE_H = 13.333, 7.5
PAD_L, PAD_R, PAD_T, PAD_B = 0.75, 0.75, 0.73, 0.58  # section padding: 72, 72, 70, 56 px
CONTENT_W = SLIDE_W - PAD_L - PAD_R
CONTENT_BOTTOM = SLIDE_H - PAD_B
TITLE_SLIDE_LEFT = 1.146  # section.title padding-left: 110 px
BLOCK_GAP = 0.22  # space between blocks, in inches

# Font sizes in pt: the em sizes in plain.css times the 26 px body text, times 0.75.
SIZE = {
    "body": 20, "h1": 28, "h2": 22, "title_h1": 44, "title_h2": 24, "card": 17, "card_title": 18,
    "table": 15, "dense": 14, "callout": 18, "code": 14, "label": 11,
}  # fmt: skip

FONT = "Segoe UI"  # as in plain.css; written into the PowerPoint theme
CODE_FONT = "Consolas"
FONT_FILES = {  # (bold, italic) -> file, used only to measure text
    (False, False): "segoeui.ttf",
    (True, False): "segoeuib.ttf",
    (False, True): "segoeuii.ttf",
    (True, True): "segoeuiz.ttf",
}
FONT_DIRS = [
    Path("C:/Windows/Fonts"),
    Path.home() / "AppData/Local/Microsoft/Windows/Fonts",
    Path("/Library/Fonts"),
    Path.home() / "Library/Fonts",
    Path("/usr/share/fonts/truetype"),
    Path.home() / ".fonts",
]
LINE = 1.33  # Segoe UI line height, in em
ASCENT = 1.08  # Segoe UI ascent, in em: from the top of a line to its baseline
CODE_ADVANCE = 0.55  # Consolas character width, in em (every character is the same)
CODE_LINE = 1.35  # code line height, in em (pre line-height in plain.css)

# Colours as hex without '#'. These match plain.css; read_theme() overwrites them with the
# deck's theme file, so the CSS stays the one place to change them.
PALETTE = {
    "accent": "1F4E8C",  # titles, bold text, table headers, bullets
    "text": "1F2328",  # body text
    "muted": "5B6470",  # subtitles, italic text, page numbers
    "soft": "EEF3FA",  # card and callout fill
    "line": "D0D7DE",  # table borders
    "row-alt": "F6F8FA",  # every other table row, code blocks
    "grey": "8C959F",  # figure outlines
}
WHITE = "FFFFFF"

WARNINGS: list[str] = []


def warn(message: str) -> None:
    """Remember a problem to print at the end; the same message is kept once."""
    if message not in WARNINGS:
        WARNINGS.append(message)


# ============================================================================ Theme
COLOUR_VAR = re.compile(r"--([\w-]+)\s*:\s*#([0-9A-Fa-f]{6})\b")
MARP_THEMES = {"default", "gaia", "uncover"}  # built into Marp, so no CSS file to read


def read_theme(name: str | None, deck_dir: Path, inline_css: str) -> dict[str, str]:
    """Colours from tools/<name>.css (or <deck folder>/<name>.css), then the deck's <style>."""
    css = ""
    if name and name not in MARP_THEMES:
        found = [p for p in (TOOLS / f"{name}.css", deck_dir / f"{name}.css") if p.exists()]
        if found:
            css = found[0].read_text(encoding="utf-8")
        else:
            warn(f"theme '{name}': no {name}.css in tools/ or next to the deck; default colours")
    colours = {k: v.upper() for k, v in COLOUR_VAR.findall(css + "\n" + inline_css)}
    return {k: v for k, v in colours.items() if k in PALETTE}


def theme_slots() -> dict[str, str]:
    """PowerPoint theme colour slot -> hex. Shapes in these colours follow Design > Variants."""
    p = PALETTE
    return {
        "dk1": p["text"], "lt1": WHITE, "dk2": p["muted"], "lt2": p["soft"],
        "accent1": p["accent"], "accent2": p["grey"], "hlink": p["accent"],
    }  # fmt: skip


SLOT_ENUM = {
    "dk1": MSO_THEME_COLOR.TEXT_1,
    "lt1": MSO_THEME_COLOR.BACKGROUND_1,
    "dk2": MSO_THEME_COLOR.TEXT_2,
    "lt2": MSO_THEME_COLOR.BACKGROUND_2,
    "accent1": MSO_THEME_COLOR.ACCENT_1,
    "accent2": MSO_THEME_COLOR.ACCENT_2,
}


# ============================================================================ Read
@dataclass
class Item:
    """One list item: level 0 or 1, numbered or not, its text, and lines indented under it."""

    level: int
    ordered: bool
    text: str
    cont: list[str] = field(default_factory=list)

    @property
    def full_text(self) -> str:
        return " ".join([self.text, *self.cont])


@dataclass
class Block:
    """One piece of a slide, in reading order.

    kind is h1, h2, para, list, table, callout, image or code; the other fields hold what
    that kind needs (text; list items; table rows; image path and width; code lines).
    """

    kind: str
    text: str = ""
    items: list[Item] = field(default_factory=list)
    rows: list[list[str]] = field(default_factory=list)
    lines: list[str] = field(default_factory=list)
    path: str = ""
    width_px: int = 0


@dataclass
class SlideSpec:
    """What the .md says about one slide: blocks, notes, layout class, header, page number."""

    blocks: list[Block]
    notes: str
    cls: str | None
    header: str | None
    paginate: bool


@dataclass
class Deck:
    """The whole .md: its slides and the front-matter settings this script uses."""

    slides: list[SlideSpec]
    title: str
    theme: str | None
    inline_css: str  # <style> blocks in the deck; their colours override the theme's


FRONT_MATTER = re.compile(r"\A---\n(.*?)\n---\n", re.S)
FENCE = re.compile(r"^[ \t]*(```|~~~)")
# Code blocks and `inline code`: comments inside them are text to show, not notes.
CODE_SPAN = re.compile(r"(^[ \t]*(?:```|~~~).*?^[ \t]*(?:```|~~~)[ \t]*$|`[^`\n]+`)", re.M | re.S)
COMMENT = re.compile(r"<!--(.*?)-->", re.S)
STYLE = re.compile(r"<style([^>]*)>(.*?)</style>", re.S)
DIRECTIVE = re.compile(r"^(_?)(class|header|paginate|footer)\s*:\s*(.*?)\s*$")
HEADING = re.compile(r"^(#{1,6})\s+(.*)$")
LIST_ITEM = re.compile(r"^(\s*)([-*+]|\d+\.)\s+(.*)$")
IMAGE = re.compile(r"^!\[(.*?)\]\((.*?)\)\s*$")


def split_slides(body: str) -> list[str]:
    """Split the deck at lines that are just '---', except inside code blocks."""
    slides: list[list[str]] = [[]]
    in_fence = False
    for line in body.split("\n"):
        if FENCE.match(line):
            in_fence = not in_fence
        if not in_fence and re.fullmatch(r"---\s*", line):
            slides.append([])
        else:
            slides[-1].append(line)
    return ["\n".join(lines) for lines in slides]


def split_comments(raw: str) -> tuple[str, list[str]]:
    """Take the <!-- --> comments out of a slide, leaving any inside code alone."""
    comments: list[str] = []

    def take(m: re.Match[str]) -> str:
        comments.append(m.group(1).strip())
        return ""

    parts = CODE_SPAN.split(raw)  # text, code, text, code, ...: odd parts are code
    text = "".join(part if k % 2 else COMMENT.sub(take, part) for k, part in enumerate(parts))
    return text, comments


def read_deck(md: str) -> Deck:
    """Read the whole .md: front matter, then each slide's directives, notes and blocks."""
    md = md.replace("\r\n", "\n")
    m = FRONT_MATTER.match(md)
    front = dict(re.findall(r"^(\w+)\s*:\s*(.*?)\s*$", m.group(1), re.M)) if m else {}
    body = md[m.end() :] if m else md
    inline_css = "\n".join(css for attrs, css in STYLE.findall(body) if "scoped" not in attrs)
    body = STYLE.sub("", body)

    # Marp directives without "_" carry on to later slides; with "_" they apply to one slide.
    header = front.get("header", "").strip("\"'") or None
    cls = front.get("class") or None
    paginate = front.get("paginate", "false").lower() == "true"
    slides = []
    for raw in split_slides(body):
        text, comments = split_comments(raw)
        directives, notes = {}, []
        for c in comments:
            d = DIRECTIVE.match(c) if "\n" not in c else None
            if d:
                local, key, value = d.groups()
                directives[local + key] = value.strip("\"'")
            else:
                notes.append(c)
        if "header" in directives:
            header = directives["header"] or None
        if "class" in directives:
            cls = directives["class"] or None
        if "paginate" in directives:
            paginate = directives["paginate"].lower() == "true"
        if "footer" in directives or "_footer" in directives:
            warn("footer: not supported; it is left out of the .pptx")
        blocks = parse_blocks(text)
        if not blocks:
            continue
        slides.append(
            SlideSpec(
                blocks=blocks,
                notes="\n\n".join(notes),
                cls=directives.get("_class", cls) or None,
                header=directives.get("_header", header) or None,
                paginate=directives.get("_paginate", str(paginate)).lower() == "true",
            )
        )
    return Deck(slides, front.get("title", "").strip("\"'"), front.get("theme"), inline_css)


def starts_block(line: str) -> bool:
    """True if this line starts a new block, which ends a paragraph or list above it."""
    s = line.strip()
    return bool(HEADING.match(s) or s.startswith(("|", ">")) or FENCE.match(line) or IMAGE.match(s))


def parse_blocks(text: str) -> list[Block]:
    """Turn one slide's Markdown into Blocks, top to bottom."""
    blocks: list[Block] = []
    lines = text.split("\n")
    i = 0
    while i < len(lines):
        line = lines[i]
        s = line.strip()
        heading = HEADING.match(s)
        fence = FENCE.match(line)
        image = IMAGE.match(s)
        if not s:
            i += 1
        elif fence:
            code, i = [], i + 1
            while i < len(lines) and not lines[i].strip().startswith(fence.group(1)):
                code.append(lines[i].rstrip())
                i += 1
            blocks.append(Block("code", lines=code))
            i += 1  # the closing fence
        elif heading:
            kind = "h1" if len(heading.group(1)) == 1 else "h2"
            blocks.append(Block(kind, text=heading.group(2).strip()))
            i += 1
        elif s.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r":?-+:?", c) for c in cells):  # skip the |---| row
                    rows.append(cells)
                i += 1
            blocks.append(Block("table", rows=rows))
        elif s.startswith(">"):
            parts = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                parts.append(lines[i].strip()[1:].strip())
                i += 1
            blocks.append(Block("callout", text=" ".join(parts)))
        elif image:
            alt, path = image.groups()
            width = re.search(r"w(?:idth)?:(\d+)", alt)
            if "bg" in alt.split():
                warn(f"background image {path}: not supported; left out")
            else:
                blocks.append(Block("image", path=path, width_px=int(width[1]) if width else 1000))
            i += 1
        elif LIST_ITEM.match(line):
            items: list[Item] = []
            while i < len(lines) and lines[i].strip() and not starts_block(lines[i]):
                item = LIST_ITEM.match(lines[i])
                if item:
                    indent, marker, body = item.groups()
                    level = 1 if len(indent) >= 2 else 0
                    items.append(Item(level, marker[0].isdigit(), body.strip()))
                elif items:
                    items[-1].cont.append(lines[i].strip())
                i += 1
            blocks.append(Block("list", items=items))
        else:
            if s.startswith("<"):
                warn(f"HTML is not converted; shown as text: {s[:50]}")
            parts, i = [s], i + 1
            while (
                i < len(lines)
                and lines[i].strip()
                and not starts_block(lines[i])
                and not LIST_ITEM.match(lines[i])
            ):
                parts.append(lines[i].strip())
                i += 1
            blocks.append(Block("para", text=" ".join(parts)))
    return blocks


# ============================================================================ Measure
@dataclass(frozen=True)
class Run:
    """A stretch of text in one style."""

    text: str
    bold: bool = False
    italic: bool = False
    code: bool = False
    link: str | None = None


INLINE = re.compile(r"(`[^`]+`|\*\*.+?\*\*|\*[^*\s][^*]*?\*|\[[^\]]+\]\([^)\s]+\))")


def inline(text: str) -> list[Run]:
    """'**bold**', '*italic*', '`code`' and '[text](url)' -> Runs."""
    runs = []
    for part in INLINE.split(text):
        if not part:
            continue
        link = re.fullmatch(r"\[([^\]]+)\]\(([^)\s]+)\)", part)
        if part.startswith("`") and part.endswith("`") and len(part) > 2:
            runs.append(Run(part[1:-1], code=True))
        elif part.startswith("**") and part.endswith("**") and len(part) > 4:
            runs.append(Run(part[2:-2], bold=True))
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            runs.append(Run(part[1:-1], italic=True))
        elif link:
            runs.append(Run(link[1], link=link[2]))
        else:
            runs.append(Run(part))
    return runs


def plain(text: str) -> str:
    """The text without its Markdown marks."""
    return "".join(r.text for r in inline(text))


MEASURE_PX = 200  # load fonts at this size, then scale: more precise than loading at 20 pt
_fonts: dict[tuple[bool, bool], Any] = {}


def _font(bold: bool, italic: bool) -> Any:
    """The measuring font for this style, loaded once."""
    key = (bold, italic)
    if key not in _fonts:
        name = FONT_FILES[key]
        path = next((d / name for d in FONT_DIRS if (d / name).exists()), None)
        if path:
            _fonts[key] = ImageFont.truetype(str(path), MEASURE_PX)
        else:
            warn(f"{name} not found: text widths are estimates, so check the slides for overflow")
            _fonts[key] = ImageFont.load_default(MEASURE_PX)
    return _fonts[key]


def width_pt(text: str, size: float, bold: bool = False, italic: bool = False) -> float:
    """Width of a string set in the body font, in points."""
    return float(_font(bold, italic).getlength(text)) * size / MEASURE_PX


Style = tuple[bool, bool, bool]  # bold, italic, code


def _words(runs: list[Run], base_bold: bool = False) -> list[list[tuple[str, Style]]]:
    """Split runs into words, each a list of (character, style)."""
    words: list[list[tuple[str, Style]]] = []
    cur: list[tuple[str, Style]] = []
    for run in runs:
        style = (run.bold or base_bold, run.italic, run.code)
        for ch in run.text:
            if ch.isspace():
                if cur:
                    words.append(cur)
                    cur = []
            else:
                cur.append((ch, style))
    if cur:
        words.append(cur)
    return words


def _word_width(word: list[tuple[str, Style]], size: float) -> float:
    total, seg, style = 0.0, "", None
    for ch, st in [*word, ("", None)]:  # the sentinel flushes the last segment
        if st != style:
            if seg and style is not None:
                bold, italic, code = style
                mono = len(seg) * CODE_ADVANCE * size
                total += mono if code else width_pt(seg, size, bold, italic)
            seg, style = ch, st
        else:
            seg += ch
    return total


def count_lines(runs: list[Run], size: float, width_in: float, base_bold: bool = False) -> int:
    """Number of lines after word wrap, the way PowerPoint wraps, with a 4 % safety margin."""
    max_w = width_in * 72 * 0.96
    space = width_pt(" ", size)
    lines, cur = 1, 0.0
    for word in _words(runs, base_bold):
        w = _word_width(word, size)
        if cur and cur + space + w > max_w:
            lines, cur = lines + 1, w
        else:
            cur = w if not cur else cur + space + w
    return lines


def natural_width_in(runs: list[Run], size: float, base_bold: bool = False) -> float:
    """Width of the text on one line, unwrapped, in inches."""
    words = _words(runs, base_bold)
    if not words:
        return 0.0
    gaps = width_pt(" ", size) * (len(words) - 1)
    return (sum(_word_width(w, size) for w in words) + gaps) / 72


def lines_h(lines: int, size: float) -> float:
    """Height of this many lines of text, in inches."""
    return lines * size * LINE / 72


def text_h(text: str, width_in: float, size: float, base_bold: bool = False) -> float:
    """Height of a wrapped piece of Markdown text, in inches."""
    return lines_h(count_lines(inline(text), size, width_in, base_bold), size)


# ============================================================================ Draw blocks
# Every draw_* function places one block at height y (inches from the top of the slide) and
# returns the height it used, so the caller can put the next block under it.


# ---------------------------------------------------------------- shared helpers
def set_color(color_format: Any, hex_: str) -> None:
    """Colour a font, fill or line. Palette colours use theme slots, so they restyle in PPT."""
    hex_ = hex_.lstrip("#").upper()
    slot = next((s for s, v in theme_slots().items() if v == hex_ and s in SLOT_ENUM), None)
    if slot:
        color_format.theme_color = SLOT_ENUM[slot]
    else:
        color_format.rgb = RGBColor.from_string(hex_)


def add_runs(
    paragraph: Any,
    runs: list[Run],
    size: float,
    color: str | None = None,
    bold: bool = False,
    bold_color: str | None = None,
) -> None:
    """Write runs into a paragraph: bold in the accent, italic muted, code in monospace."""
    for run in runs:
        r = paragraph.add_run()
        r.text = run.text
        f = r.font
        f.size = Pt(size)
        f.bold = bold or run.bold
        f.italic = run.italic
        if run.code:
            f.name = CODE_FONT
        if run.link:
            r.hyperlink.address = run.link
        if run.bold:
            hex_ = bold_color or PALETTE["accent"]
        elif run.italic:
            hex_ = PALETTE["muted"]
        elif run.link:
            hex_ = PALETTE["accent"]
        else:
            hex_ = color or PALETTE["text"]
        set_color(f.color, hex_)


def prep_frame(
    tf: Any,
    margins: tuple[float, float, float, float] = (0, 0, 0, 0),
    anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    wrap: bool = True,
) -> None:
    """Set a text frame's margins (left, top, right, bottom, in inches); never auto-fit."""
    tf.margin_left, tf.margin_top, tf.margin_right, tf.margin_bottom = (Inches(m) for m in margins)
    tf.word_wrap = wrap
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor


def textbox(
    shapes: Any, x: float, y: float, w: float, h: float, name: str, wrap: bool = True
) -> Any:
    """An empty text box with no margins; returns its text frame."""
    tb = shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = name
    prep_frame(tb.text_frame, wrap=wrap)
    return tb.text_frame


def rect(
    shapes: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    fill: str,
    radius_in: float = 0.0,
    name: str | None = None,
) -> Any:
    """A filled rectangle with no outline or shadow; rounded if radius_in > 0."""
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if radius_in else MSO_SHAPE.RECTANGLE
    sh = shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    if radius_in:
        sh.adjustments[0] = min(radius_in / min(w, h), 0.5)
    if name:
        sh.name = name
    sh.fill.solid()
    set_color(sh.fill.fore_color, fill)
    sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


# ---------------------------------------------------------------- text and lists
ITEM_GAP_PT = 6  # space between list items
INDENT_IN = {0: 0.32, 1: 0.62}  # left edge of an item's text, by level


def set_bullet(paragraph: Any, level: int, ordered: bool) -> None:
    """Give a paragraph a bullet (a dot, or a dash one level in) or a number, in the accent."""
    p_pr = paragraph._p.get_or_add_pPr()
    p_pr.set("marL", str(int(Inches(INDENT_IN[level]))))
    p_pr.set("indent", str(-int(Inches(0.32 if level == 0 else 0.28))))
    etree.SubElement(etree.SubElement(p_pr, qn("a:buClr")), qn("a:schemeClr")).set("val", "accent1")
    if ordered:
        etree.SubElement(p_pr, qn("a:buAutoNum")).set("type", "arabicPeriod")
    else:
        etree.SubElement(p_pr, qn("a:buFont")).set("typeface", "Arial")
        char = "\N{BULLET}" if level == 0 else "\N{EN DASH}"
        etree.SubElement(p_pr, qn("a:buChar")).set("char", char)


def list_height(items: list[Item], w: float, size: float) -> float:
    gaps = (len(items) - 1) * ITEM_GAP_PT / 72
    return sum(text_h(it.full_text, w - INDENT_IN[it.level], size) for it in items) + gaps


def draw_list(slide: Any, items: list[Item], x: float, y: float, w: float, size: float) -> float:
    """A bulleted or numbered list, in one text box."""
    h = list_height(items, w, size)
    tf = textbox(slide.shapes, x, y, w, h + 0.05, name="List")
    for n, it in enumerate(items):
        p = tf.paragraphs[0] if n == 0 else tf.add_paragraph()
        if n < len(items) - 1:
            p.space_after = Pt(ITEM_GAP_PT)
        set_bullet(p, it.level, it.ordered)
        add_runs(p, inline(it.full_text), size)
    return h


def draw_para(
    slide: Any,
    text: str,
    x: float,
    y: float,
    w: float,
    size: float,
    color: str | None = None,
    bold: bool = False,
) -> float:
    """A paragraph of text."""
    h = text_h(text, w, size, base_bold=bold)
    tf = textbox(slide.shapes, x, y, w, h + 0.05, name="Text")
    add_runs(tf.paragraphs[0], inline(text), size, color=color, bold=bold)
    return h


# ---------------------------------------------------------------- cards
CARD_GAP_X, CARD_GAP_Y, CARD_PAD_X, CARD_PAD_Y, CARD_RADIUS = 0.23, 0.19, 0.21, 0.17, 0.104


def draw_cards(slide: Any, items: list[Item], y: float) -> float:
    """'cards' layout: a 2-column grid of boxes, each a bold title over its text."""
    cw = (CONTENT_W - CARD_GAP_X) / 2
    inner = cw - 2 * CARD_PAD_X
    t_size, b_size = SIZE["card_title"], SIZE["card"]

    def content_h(it: Item) -> float:
        th = text_h(it.text, inner, t_size, base_bold=True)
        bh = text_h(" ".join(it.cont), inner, b_size) if it.cont else 0
        return th + 3 / 72 + bh

    card_h = max(content_h(it) for it in items) + 2 * CARD_PAD_Y  # one height for all cards
    for n, it in enumerate(items):
        col, row = n % 2, n // 2
        x = PAD_L + col * (cw + CARD_GAP_X)
        yy = y + row * (card_h + CARD_GAP_Y)
        sh = rect(slide.shapes, x, yy, cw, card_h, PALETTE["soft"], CARD_RADIUS, f"Card {n + 1}")
        tf = sh.text_frame
        prep_frame(tf, (CARD_PAD_X, CARD_PAD_Y, CARD_PAD_X, CARD_PAD_Y))
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(3)
        add_runs(p, [Run(plain(it.text), bold=True)], t_size)
        if it.cont:
            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.LEFT
            add_runs(p2, inline(" ".join(it.cont)), b_size)
    rows = (len(items) + 1) // 2
    return rows * card_h + (rows - 1) * CARD_GAP_Y


# ---------------------------------------------------------------- columns
COL_GAP = 0.417  # 40 px between columns
COL_HEAD_GAP = 0.2  # em, under a column heading


def draw_columns(slide: Any, items: list[Item], y: float) -> float:
    """'cols' layout: each top-level item is a column heading, its sub-items the bullets."""
    cols: list[tuple[Item, list[Item]]] = []
    for it in items:
        if it.level == 0:
            cols.append((it, []))
        elif cols:
            cols[-1][1].append(Item(0, it.ordered, it.text, it.cont))
    size = SIZE["body"]
    cw = (CONTENT_W - COL_GAP * (len(cols) - 1)) / len(cols)
    tallest = 0.0
    for k, (head, body) in enumerate(cols):
        x = PAD_L + k * (cw + COL_GAP)
        h = draw_para(slide, head.full_text, x, y, cw, size)
        if body:
            h += COL_HEAD_GAP * size / 72
            h += draw_list(slide, body, x, y + h, cw, size)
        tallest = max(tallest, h)
    return tallest


# ---------------------------------------------------------------- tables
NO_STYLE_TABLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # PowerPoint's "No Style, No Grid"


def _col_widths(rows: list[list[str]], w: float, size: float, mh: float) -> list[float]:
    """Share the width by each column's natural width; squeeze the widest columns first."""
    ncols = len(rows[0])
    natural = [
        max(natural_width_in(inline(r[j]), size, base_bold=(i == 0)) for i, r in enumerate(rows))
        + 2 * mh
        + 0.05
        for j in range(ncols)
    ]
    if sum(natural) <= w:
        return [n * w / sum(natural) for n in natural]
    widths = [min(n, w / ncols) for n in natural]
    spare = w - sum(widths)
    deficit = [n - wd for n, wd in zip(natural, widths, strict=True)]
    total = sum(deficit)
    return [wd + (spare * d / total if total else 0) for wd, d in zip(widths, deficit, strict=True)]


def _cell_borders(cell: Any, hex_: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        ln = etree.SubElement(tc_pr, qn(tag))
        ln.set("w", "9525")  # 0.75 pt
        etree.SubElement(etree.SubElement(ln, qn("a:solidFill")), qn("a:srgbClr")).set("val", hex_)


def draw_table(slide: Any, rows: list[list[str]], y: float, size: float) -> float:
    """A table: header row in the accent, every other row shaded, thin borders."""
    ncols = max(len(r) for r in rows)
    rows = [r + [""] * (ncols - len(r)) for r in rows]
    mh, mv = 0.75 * size / 72, 0.45 * size / 72  # cell padding, as in plain.css
    widths = _col_widths(rows, CONTENT_W, size, mh)
    heights = [
        max(text_h(c, widths[j] - 2 * mh, size, base_bold=(i == 0)) for j, c in enumerate(r))
        + 2 * mv
        for i, r in enumerate(rows)
    ]
    total = sum(heights)
    gf = slide.shapes.add_table(
        len(rows), ncols, Inches(PAD_L), Inches(y), Inches(CONTENT_W), Inches(total)
    )
    gf.name = "Table"
    tbl = gf.table
    tbl_pr = tbl._tbl.tblPr
    sid = tbl_pr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = etree.SubElement(tbl_pr, qn("a:tableStyleId"))
    sid.text = NO_STYLE_TABLE
    tbl.first_row, tbl.horz_banding = True, False
    for j, cw in enumerate(widths):
        tbl.columns[j].width = Inches(cw)
    for i, r in enumerate(rows):
        tbl.rows[i].height = Inches(heights[i])
        for j, text in enumerate(r):
            cell = tbl.cell(i, j)
            cell.margin_left = cell.margin_right = Inches(mh)
            cell.margin_top = cell.margin_bottom = Inches(mv)
            cell.vertical_anchor = MSO_ANCHOR.TOP
            _cell_borders(cell, PALETTE["line"])
            cell.fill.solid()
            fill = PALETTE["accent"] if i == 0 else PALETTE["row-alt"] if i % 2 == 0 else WHITE
            set_color(cell.fill.fore_color, fill)
            p = cell.text_frame.paragraphs[0]
            if i == 0:
                add_runs(p, inline(text), size, color=WHITE, bold=True, bold_color=WHITE)
            else:
                add_runs(p, inline(text), size)
    return total


# ---------------------------------------------------------------- callout
STRIPE = 0.0625  # 6 px accent edge


def callout_height(text: str, size: float) -> float:
    pv, ph = 0.5 * size / 72, 0.9 * size / 72
    return text_h(text, CONTENT_W - STRIPE - 2 * ph, size) + 2 * pv


def draw_callout(slide: Any, text: str, y: float, size: float) -> float:
    """A '> quote': a soft box with an accent edge, for the question you ask the room."""
    pv, ph = 0.5 * size / 72, 0.9 * size / 72
    h = callout_height(text, size)
    rect(slide.shapes, PAD_L, y, STRIPE, h, PALETTE["accent"], name="Callout edge")
    box_w = CONTENT_W - STRIPE
    box = rect(slide.shapes, PAD_L + STRIPE, y, box_w, h, PALETTE["soft"], name="Callout")
    prep_frame(box.text_frame, (ph, pv, ph, pv), anchor=MSO_ANCHOR.MIDDLE)
    p = box.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    add_runs(p, inline(text), size)
    return h


# ---------------------------------------------------------------- code
def draw_code(slide: Any, lines: list[str], y: float) -> float:
    """A code block: monospace on a grey box, lines kept as written (no wrapping)."""
    size = SIZE["code"]
    pv, ph = 0.6 * size / 72, 0.9 * size / 72  # pre padding in plain.css
    line_h = size * CODE_LINE / 72
    h = len(lines) * line_h + 2 * pv
    widest = max((len(s) for s in lines), default=0) * CODE_ADVANCE * size / 72
    if widest > CONTENT_W - 2 * ph:
        warn(f"code line too wide for the slide: {max(lines, key=len).strip()[:50]}")
    box = rect(slide.shapes, PAD_L, y, CONTENT_W, h, PALETTE["row-alt"], 0.083, name="Code")
    box.line.color.rgb = RGBColor.from_string(PALETTE["line"])
    box.line.width = Pt(0.75)
    tf = box.text_frame
    prep_frame(tf, (ph, pv, ph, pv), wrap=False)
    for n, line in enumerate(lines):
        p = tf.paragraphs[0] if n == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = Pt(size * CODE_LINE)
        add_runs(p, [Run(line, code=True)], size)
    return h


# ---------------------------------------------------------------- images
PICTURES = {".png", ".jpg", ".jpeg", ".gif", ".bmp"}


def draw_image(slide: Any, block: Block, y: float, base: Path) -> float:
    """An image, centred: SVG as editable shapes, PNG or JPG as a picture."""
    path = base / block.path
    w_in = block.width_px / 96
    x = (SLIDE_W - w_in) / 2
    if not path.exists():
        warn(f"image not found: {block.path}")
        return 0.0
    if path.suffix.lower() == ".svg":
        return draw_svg(slide, path, x, y, w_in)
    if path.suffix.lower() in PICTURES:
        with Image.open(path) as im:
            h_in = w_in * im.height / im.width
        pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(w_in), Inches(h_in))
        pic.name = f"Picture: {path.stem}"
        return h_in
    warn(f"image type {path.suffix} not supported: {block.path}")
    return 0.0


# ============================================================================ Draw SVG
SVG_NS = "{http://www.w3.org/2000/svg}"
INHERITED = (  # attributes a <g> passes down to its children
    "fill", "stroke", "stroke-width", "stroke-dasharray", "font-size", "font-weight",
    "text-anchor", "letter-spacing", "marker-start", "marker-end",
)  # fmt: skip
SKIPPED = {"defs", "title", "desc", "style", "metadata"}  # nothing to draw
NAMED_COLOURS = {"white": "FFFFFF", "black": "000000"}
CURVE_STEPS = 16  # a curve in a <path> becomes this many straight pieces
PATH_TOKEN = re.compile(r"[A-Za-z]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")

Point = tuple[float, float]


def _inherit(el: ET.Element, parent: dict[str, str]) -> dict[str, str]:
    """The parent's inherited attributes, overridden by this element's own."""
    a = dict(parent)
    for k in INHERITED:
        if el.get(k) is not None:
            a[k] = el.get(k, "")
    return a


def _bezier(points: list[Point], t: float) -> Point:
    """A point on a Bézier curve with these control points (de Casteljau)."""
    while len(points) > 1:
        points = [(p[0] + (q[0] - p[0]) * t, p[1] + (q[1] - p[1]) * t) for p, q in pairwise(points)]
    return points[0]


def parse_path(d: str, name: str) -> list[tuple[list[Point], bool]]:
    """An SVG path's d= -> subpaths, each (points, closed). Curves become straight pieces.

    Understands M L H V Q C Z, absolute (capital) and relative (small). Anything else stops
    the parse with a warning, and the path is drawn up to there.
    """
    tokens = PATH_TOKEN.findall(d)
    subpaths: list[tuple[list[Point], bool]] = []
    pts: list[Point] = []
    x = y = 0.0
    cmd, i = "", 0

    def nums(n: int) -> list[float]:
        nonlocal i
        vals = tokens[i : i + n]
        if len(vals) < n or any(v.isalpha() for v in vals):
            raise ValueError
        i += n
        return [float(v) for v in vals]

    while i < len(tokens):
        if tokens[i].isalpha():
            cmd = tokens[i]
            i += 1
            if cmd in "Zz":
                if pts:
                    subpaths.append((pts, True))
                    x, y = pts[0]
                pts = []
                continue
        if not cmd or cmd not in "MmLlHhVvQqCc":
            warn(f"{name}: path command '{cmd or tokens[i]}' is not supported; path cut short")
            break
        rel = cmd.islower()
        ox, oy = (x, y) if rel else (0.0, 0.0)
        c = cmd.upper()
        if c != "M" and not pts:  # drawing on after a Z starts from where Z left the pen
            pts = [(x, y)]
        try:
            v = nums({"M": 2, "L": 2, "H": 1, "V": 1, "Q": 4, "C": 6}[c])
        except ValueError:
            warn(f"{name}: path command '{cmd}' is missing numbers; path cut short")
            break
        if c == "M":
            if len(pts) > 1:
                subpaths.append((pts, False))
            x, y = v[0] + ox, v[1] + oy
            pts = [(x, y)]
            cmd = "l" if rel else "L"  # more pairs after a moveto are lines
        elif c == "L":
            x, y = v[0] + ox, v[1] + oy
            pts.append((x, y))
        elif c == "H":
            x = v[0] + ox
            pts.append((x, y))
        elif c == "V":
            y = v[0] + oy
            pts.append((x, y))
        else:  # Q or C: control points, then the end point
            ctrl = [(x, y)] + [(v[k] + ox, v[k + 1] + oy) for k in range(0, len(v), 2)]
            pts += [_bezier(ctrl, k / CURVE_STEPS) for k in range(1, CURVE_STEPS + 1)]
            x, y = ctrl[-1]
    if len(pts) > 1:
        subpaths.append((pts, False))
    return subpaths


def parse_points(points: str) -> list[Point]:
    """A polyline's or polygon's points= -> a list of (x, y)."""
    v = [float(n) for n in PATH_TOKEN.findall(points)]
    return list(zip(v[0::2], v[1::2], strict=False))  # an odd last number is dropped


def _hex(value: str | None) -> str | None:
    """An SVG colour as hex without '#', or None for 'none'."""
    if value in (None, "none", "transparent"):
        return None
    v = value.strip().lstrip("#").upper()
    if len(v) == 3:
        v = "".join(c * 2 for c in v)
    if re.fullmatch(r"[0-9A-F]{6}", v):
        return v
    if value.lower() in NAMED_COLOURS:
        return NAMED_COLOURS[value.lower()]
    warn(f"SVG colour '{value}' not understood; use #RRGGBB")
    return PALETTE["text"]


def draw_svg(slide: Any, path: Path, x0: float, y0: float, w_in: float) -> float:
    """Redraw an SVG figure as a group of native shapes, scaled to w_in inches wide."""
    root = ET.parse(path).getroot()
    vx, vy, vw, vh = (float(v) for v in root.get("viewBox", "0 0 100 100").split())
    s = w_in / vw  # inches per SVG unit
    group = slide.shapes.add_group_shape()
    group.name = f"Diagram: {path.stem}"
    shapes = group.shapes

    def to_x(v: str | float | None) -> float:
        return x0 + (float(v or 0) - vx) * s

    def to_y(v: str | float | None) -> float:
        return y0 + (float(v or 0) - vy) * s

    def style_line(line: Any, a: dict[str, str]) -> None:
        stroke = _hex(a.get("stroke"))
        if not stroke:
            line.fill.background()
            return
        set_color(line.color, stroke)
        line.width = Pt(float(a.get("stroke-width", 1)) * s * 72)
        if a.get("stroke-dasharray"):
            line.dash_style = MSO_LINE_DASH_STYLE.DASH

    def fill_and_line(sh: Any, a: dict[str, str]) -> None:
        fill = _hex(a.get("fill"))
        if fill:
            sh.fill.solid()
            set_color(sh.fill.fore_color, fill)
        else:
            sh.fill.background()
        style_line(sh.line, a)
        sh.shadow.inherit = False

    def add_arrows(line: Any, a: dict[str, str]) -> None:
        """Arrowheads from marker-start and marker-end (any marker becomes a triangle)."""
        ln = line._get_or_add_ln()
        if a.get("marker-start"):
            etree.SubElement(ln, qn("a:headEnd")).set("type", "triangle")
        if a.get("marker-end"):
            etree.SubElement(ln, qn("a:tailEnd")).set("type", "triangle")

    def freeform(subpaths: list[tuple[list[Point], bool]], a: dict[str, str], tag: str) -> None:
        """Polylines, polygons and paths: one freeform shape, editable point by point."""
        subpaths = [(pts, closed) for pts, closed in subpaths if len(pts) > 1]
        if not subpaths:
            return

        def emu(p: Point) -> tuple[int, int]:
            return int(Inches(to_x(p[0]))), int(Inches(to_y(p[1])))

        builder = shapes.build_freeform(*emu(subpaths[0][0][0]))
        for k, (pts, closed) in enumerate(subpaths):
            if k:
                builder.move_to(*emu(pts[0]))
            builder.add_line_segments([emu(p) for p in pts[1:]], close=closed)
        sh = builder.convert_to_shape()
        sh.name = f"{tag.capitalize()} {len(shapes)}"
        fill_and_line(sh, a)
        add_arrows(sh.line, a)

    def draw_text(el: ET.Element, a: dict[str, str]) -> None:
        """A <text>, its <tspan>s as runs of their own weight, colour and size."""
        spans: list[tuple[str, dict[str, str]]] = []  # (text, attributes)
        if el.text:
            spans.append((el.text, a))
        for child in el:
            if child.tag.replace(SVG_NS, "") != "tspan":
                continue
            if child.get("x") or child.get("y") or child.get("dy"):
                warn(f"{path.name}: <tspan> x=, y= or dy= is not supported; one <text> per line")
            ca = _inherit(child, a)
            txt = "".join(child.itertext())
            dx = float(child.get("dx", 0))
            if dx:  # a nudge to the right: as many spaces as fill it
                space = width_pt(" ", float(ca.get("font-size", 16)))  # in SVG units
                txt = " " * max(1, round(dx / space)) + txt.lstrip()
            spans.append((txt, ca))
            if child.tail:
                spans.append((child.tail, a))
        # SVG collapses runs of white space to one space, and trims both ends of the line
        spans = [(re.sub(r"\s+", " ", t), sa) for t, sa in spans]
        spans = [(t, sa) for t, sa in spans if t]
        if not spans:
            return
        spans[0] = (spans[0][0].lstrip(), spans[0][1])
        spans[-1] = (spans[-1][0].rstrip(), spans[-1][1])

        runs = []  # (text, size in pt, bold, colour, letter spacing in pt)
        for t, sa in spans:
            if not t:
                continue
            size = float(sa.get("font-size", 16)) * s * 72
            bold = sa.get("font-weight") in ("600", "700", "800", "900", "bold")
            colour = _hex(sa.get("fill")) or PALETTE["text"]
            spacing = float(sa.get("letter-spacing", 0) or 0) * s * 72
            runs.append((t, size, bold, colour, spacing))
        if not runs:
            return
        width = sum(width_pt(t, sz, b) + sp * len(t) for t, sz, b, _, sp in runs)
        tw = width / 72 * 1.06 + 0.06  # a little spare, so no wrap
        fs = max(sz for _, sz, *_ in runs) / 72 / s  # the tallest run sets the line
        anchor = a.get("text-anchor", "start")
        x = to_x(el.get("x"))
        left = x - tw / 2 if anchor == "middle" else x - tw if anchor == "end" else x
        top = to_y(el.get("y")) - ASCENT * fs * s  # SVG y is the baseline; PPT wants the top
        tb = shapes.add_textbox(Inches(left), Inches(top), Inches(tw), Inches(LINE * fs * s))
        prep_frame(tb.text_frame, wrap=False)
        p = tb.text_frame.paragraphs[0]
        p.alignment = {"middle": PP_ALIGN.CENTER, "end": PP_ALIGN.RIGHT}.get(anchor, PP_ALIGN.LEFT)
        for t, sz, b, colour, sp in runs:
            r = p.add_run()
            r.text = t
            r.font.size = Pt(sz)
            r.font.bold = b
            set_color(r.font.color, colour)
            if sp:
                r.font._rPr.set("spc", str(round(sp * 100)))  # hundredths of a point

    def walk(el: ET.Element, inherited: dict[str, str]) -> None:
        tag = el.tag.replace(SVG_NS, "")
        if tag in SKIPPED:
            return
        a = _inherit(el, inherited)
        if el.get("transform"):
            warn(f"{path.name}: transform= is not supported; that element may be misplaced")

        if tag == "rect":
            w, h = float(el.get("width", 0)), float(el.get("height", 0))
            rx = float(el.get("rx", 0))
            kind = MSO_SHAPE.ROUNDED_RECTANGLE if rx else MSO_SHAPE.RECTANGLE
            sh = shapes.add_shape(
                kind,
                Inches(to_x(el.get("x"))),
                Inches(to_y(el.get("y"))),
                Inches(w * s),
                Inches(h * s),
            )
            if rx:
                sh.adjustments[0] = min(rx / min(w, h), 0.5)
            fill_and_line(sh, a)

        elif tag in ("circle", "ellipse"):
            cx, cy = float(el.get("cx", 0)), float(el.get("cy", 0))
            rx = float(el.get("r") or el.get("rx", 0))
            ry = float(el.get("r") or el.get("ry", 0))
            left, top = Inches(to_x(cx - rx)), Inches(to_y(cy - ry))
            sh = shapes.add_shape(MSO_SHAPE.OVAL, left, top, Inches(2 * rx * s), Inches(2 * ry * s))
            fill_and_line(sh, a)

        elif tag == "text":
            draw_text(el, a)
            return  # its <tspan>s are drawn as runs

        elif tag == "line":
            cn = shapes.add_connector(
                MSO_CONNECTOR.STRAIGHT,
                Inches(to_x(el.get("x1"))), Inches(to_y(el.get("y1"))),
                Inches(to_x(el.get("x2"))), Inches(to_y(el.get("y2"))),
            )  # fmt: skip
            style_line(cn.line, a)
            add_arrows(cn.line, a)

        elif tag in ("polyline", "polygon"):
            freeform([(parse_points(el.get("points", "")), tag == "polygon")], a, tag)

        elif tag == "path":
            freeform(parse_path(el.get("d", ""), path.name), a, tag)

        elif tag not in ("svg", "g"):
            warn(f"{path.name}: <{tag}> is not supported; skipped")

        for child in el:
            walk(child, a)

    walk(root, {"fill": "#000000"})
    return w_in * vh / vw


# ============================================================================ Build slides
def add_header(slide: Any, header: str) -> None:
    """The small part label, top left, in capitals."""
    tf = textbox(slide.shapes, PAD_L, 0.29, 8, 0.25, name="Part label")
    r = tf.paragraphs[0].add_run()
    r.text = header.upper()
    r.font.size, r.font.bold = Pt(SIZE["label"]), True
    set_color(r.font.color, PALETTE["accent"])
    r.font._rPr.set("spc", "100")  # letter-spacing 0.08em


def add_slide_number(slide: Any, n: int) -> None:
    """A slide-number field, bottom right; PowerPoint renumbers it if slides move."""
    tf = textbox(slide.shapes, SLIDE_W - 0.31 - 0.8, SLIDE_H - 0.44, 0.8, 0.25, name="Slide number")
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    fld = etree.Element(qn("a:fld"))
    fld.set("id", "{" + str(uuid.uuid4()).upper() + "}")
    fld.set("type", "slidenum")
    r_pr = etree.SubElement(fld, qn("a:rPr"))
    r_pr.set("lang", "en-US")
    r_pr.set("sz", str(SIZE["label"] * 100))
    etree.SubElement(etree.SubElement(r_pr, qn("a:solidFill")), qn("a:schemeClr")).set("val", "tx2")
    etree.SubElement(fld, qn("a:t")).text = str(n)
    end = p._p.find(qn("a:endParaRPr"))
    if end is not None:
        end.addprevious(fld)
    else:
        p._p.append(fld)


def fill_title(
    ph: Any, text: str, size: float, x: float, y: float, w: float, h: float, color: str
) -> None:
    """Put text into a title or subtitle placeholder, moved to (x, y)."""
    ph.left, ph.top, ph.width, ph.height = Inches(x), Inches(y), Inches(w), Inches(h)
    tf = ph.text_frame
    tf.clear()
    prep_frame(tf)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    add_runs(p, inline(text), size, color=color, bold=True, bold_color=color)


def build_title_slide(prs: Any, layout: Any, spec: SlideSpec) -> Any:
    """'title' layout: the blocks stacked and centred vertically, an accent bar on the left."""
    slide = prs.slides.add_slide(layout)
    rect(slide.shapes, 0, 0, 0.208, SLIDE_H, PALETTE["accent"], name="Accent edge")
    x, w = TITLE_SLIDE_LEFT, SLIDE_W - TITLE_SLIDE_LEFT - PAD_R

    plan = []  # (block, height, gap after it), measured first so the stack can be centred
    for b in spec.blocks:
        if b.kind == "h1":
            plan.append((b, text_h(b.text, w, SIZE["title_h1"], base_bold=True), 0.08))
        elif b.kind == "h2":
            plan.append((b, text_h(b.text, w, SIZE["title_h2"]), 0.45))
        elif b.kind == "para":
            plan.append((b, text_h(b.text, w, SIZE["body"]), 0.06))
        elif b.kind == "list":
            plan.append((b, list_height(b.items, w, SIZE["body"]), 0.2))
        else:
            warn(f"title slide '{plain(b.text)[:30]}': a {b.kind} block is not drawn here")
    if len(plan) > 1 and plan[0][0].kind == "h1" and plan[1][0].kind == "list":
        plan[0] = (plan[0][0], plan[0][1], 0.35)
    total = sum(h for _, h, _ in plan) + sum(g for _, _, g in plan[:-1])
    y = (SLIDE_H - total) / 2

    subtitle = next((p for p in slide.placeholders if p.placeholder_format.idx == 1), None)
    used_subtitle = False
    for b, h, gap in plan:
        if b.kind == "h1":
            fill_title(slide.shapes.title, b.text, SIZE["title_h1"], x, y, w, h + 0.05,
                       PALETTE["accent"])  # fmt: skip
        elif b.kind == "h2" and subtitle is not None and not used_subtitle:
            fill_title(subtitle, b.text, SIZE["title_h2"], x, y, w, h + 0.05, PALETTE["muted"])
            for r in subtitle.text_frame.paragraphs[0].runs:
                r.font.bold = False
            used_subtitle = True
        elif b.kind in ("h2", "para"):
            draw_para(slide, b.text, x, y, w, SIZE["body"], color=PALETTE["muted"])
        elif b.kind == "list":
            draw_list(slide, b.items, x, y, w, SIZE["body"])
        y += h + gap
    if subtitle is not None and not used_subtitle:
        subtitle._element.getparent().remove(subtitle._element)
    return slide


def build_content_slide(prs: Any, layout: Any, spec: SlideSpec, n: int, base: Path) -> Any:
    """Every other slide: the title, then each block under the one before; callouts at the
    bottom. Shapes are added in reading order. Warns if the blocks run past the bottom margin."""
    slide = prs.slides.add_slide(layout)
    h1 = next((b for b in spec.blocks if b.kind == "h1"), None)
    if h1:
        th = text_h(h1.text, CONTENT_W, SIZE["h1"], base_bold=True)
        fill_title(slide.shapes.title, h1.text, SIZE["h1"], PAD_L, PAD_T, CONTENT_W, th + 0.05,
                   PALETTE["accent"])  # fmt: skip
        y = PAD_T + th + 0.19
    else:
        slide.shapes.title._element.getparent().remove(slide.shapes.title._element)
        y = PAD_T
    name = plain(h1.text) if h1 else "untitled"

    # Callouts sit at the bottom: place them first, so the content knows where to stop, but
    # draw them last, so the file's shape order is the reading order (diff_pptx.py relies on it).
    callouts: list[tuple[Block, float]] = []
    bottom = CONTENT_BOTTOM
    for b in reversed([b for b in spec.blocks if b.kind == "callout"]):
        bottom -= callout_height(b.text, SIZE["callout"])
        callouts.insert(0, (b, bottom))
        bottom -= 0.18

    columns_drawn = False
    for b in spec.blocks:
        if b is h1 or b.kind == "callout":
            continue
        if b.kind == "list" and spec.cls == "cards":
            h = draw_cards(slide, b.items, y)
        elif b.kind == "list" and spec.cls == "cols" and not columns_drawn:
            h = draw_columns(slide, b.items, y)
            columns_drawn = True
        elif b.kind == "list":
            h = draw_list(slide, b.items, PAD_L, y, CONTENT_W, SIZE["body"])
        elif b.kind == "table":
            h = draw_table(slide, b.rows, y, SIZE["dense" if spec.cls == "dense" else "table"])
        elif b.kind == "image":
            h = draw_image(slide, b, y, base)
        elif b.kind == "code":
            h = draw_code(slide, b.lines, y)
        elif b.kind in ("h1", "h2"):
            h = draw_para(slide, b.text, PAD_L, y, CONTENT_W, SIZE["h2"], color=PALETTE["muted"])
        else:
            h = draw_para(slide, b.text, PAD_L, y, CONTENT_W, SIZE["body"])
        y += h + BLOCK_GAP
    for b, top in callouts:
        draw_callout(slide, b.text, top, SIZE["callout"])

    if y - BLOCK_GAP > bottom + 0.02:
        overrun = y - BLOCK_GAP - bottom
        warn(f"slide {n} ({name}): content runs {overrun:.2f} in past the bottom; cut some text")
    return slide


# ============================================================================ Finish
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"


def restyle_theme(prs: Any, name: str) -> None:
    """Write the palette and font into the PowerPoint theme, and turn off theme shadows."""
    part = prs.slide_master.part.part_related_by(RT.THEME)
    has_element = hasattr(part, "_element")
    root = part._element if has_element else etree.fromstring(part.blob)
    a = f"{{{A_NS}}}"
    root.set("name", name)
    clr = root.find(f".//{a}clrScheme")
    clr.set("name", name)
    for slot_name, hex_ in theme_slots().items():
        slot = clr.find(f"{a}{slot_name}")
        for c in list(slot):
            slot.remove(c)
        etree.SubElement(slot, f"{a}srgbClr").set("val", hex_)
    fonts = root.find(f".//{a}fontScheme")
    fonts.set("name", name)
    for tag in ("majorFont", "minorFont"):
        fonts.find(f"{a}{tag}/{a}latin").set("typeface", FONT)
    for es in root.findall(f".//{a}effectStyleLst/{a}effectStyle"):
        for c in list(es):
            es.remove(c)
        etree.SubElement(es, f"{a}effectLst")
    if not has_element:
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def widen_master(prs: Any) -> None:
    """python-pptx's blank template is 4:3; stretch its master and layouts to 16:9."""
    sx = Inches(SLIDE_W) / prs.slide_width
    prs.slide_width, prs.slide_height = Inches(SLIDE_W), Inches(SLIDE_H)
    for container in [prs.slide_master, *prs.slide_layouts]:
        for sh in container.shapes:
            if sh.left is not None and sh.width is not None:
                sh.left, sh.width = int(sh.left * sx), int(sh.width * sx)


def add_sections(prs: Any, sections: list[tuple[str, list[int]]]) -> None:
    """PowerPoint sections (the groups in the slide sorter), one per header."""
    pres = prs.part._element
    ext_lst = pres.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(pres, qn("p:extLst"))
    ext = etree.SubElement(ext_lst, qn("p:ext"))
    ext.set("uri", "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}")
    p14 = f"{{{P14_NS}}}"
    lst = etree.SubElement(ext, f"{p14}sectionLst", nsmap={"p14": P14_NS})
    for name, ids in sections:
        sec = etree.SubElement(lst, f"{p14}section")
        sec.set("name", name)
        sec.set("id", "{" + str(uuid.uuid4()).upper() + "}")
        ids_el = etree.SubElement(sec, f"{p14}sldIdLst")
        for i in ids:
            etree.SubElement(ids_el, f"{p14}sldId").set("id", str(i))


def layout_named(prs: Any, name: str, fallback_index: int) -> Any:
    """A slide layout of the blank template, by name."""
    for layout in prs.slide_layouts:
        if layout.name == name:
            return layout
    return prs.slide_layouts[fallback_index]


def build(src: Path, out: Path) -> int:
    """Read src, write out; return the number of slides."""
    deck = read_deck(src.read_text(encoding="utf-8"))
    PALETTE.update(read_theme(deck.theme, src.parent, deck.inline_css))
    prs = Presentation()
    widen_master(prs)
    restyle_theme(prs, deck.theme or "plain")
    title_layout = layout_named(prs, "Title Slide", 0)
    content_layout = layout_named(prs, "Title Only", 5)

    sections: list[tuple[str, list[int]]] = []
    for n, spec in enumerate(deck.slides, 1):
        if spec.cls == "title":
            slide = build_title_slide(prs, title_layout, spec)
        else:
            slide = build_content_slide(prs, content_layout, spec, n, src.parent)
        if spec.header:
            add_header(slide, spec.header)
        if spec.paginate:
            add_slide_number(slide, n)
        if spec.notes:
            slide.notes_slide.notes_text_frame.text = spec.notes
        # A slide without a header stays in the section before it.
        section = spec.header or (sections[-1][0] if sections else "Opening")
        if not sections or sections[-1][0] != section:
            sections.append((section, []))
        sections[-1][1].append(slide.slide_id)

    add_sections(prs, sections)
    # The build stamp: PowerPoint raises the revision and fills in last_modified_by on every
    # save, which is how edited_in_powerpoint() can tell a hand-edited file from a build.
    cp = prs.core_properties
    cp.title, cp.author, cp.last_modified_by, cp.subject = deck.title, "", "", ""
    cp.revision = 1
    cp.created = cp.modified = datetime.now(timezone.utc).replace(tzinfo=None, microsecond=0)
    prs.save(out)
    return len(deck.slides)


def edited_in_powerpoint(path: Path) -> bool:
    """True if this .pptx was saved by PowerPoint (or another editor) after it was built."""
    try:
        cp = Presentation(str(path)).core_properties
    except Exception:  # not a readable .pptx, so nothing of ours to protect
        return False
    return (cp.revision or 1) > 1 or bool(cp.last_modified_by)


# ============================================================================ Main
def main(argv: list[str]) -> int:
    force = "--force" in argv
    args = [a for a in argv[1:] if a != "--force"]
    if len(args) not in (1, 2) or args[0] in ("-h", "--help"):
        print("usage: uv run tools/build_pptx.py DECK.md [OUT.pptx] [--force]")
        return 2
    src = Path(args[0])
    out = Path(args[1]) if len(args) == 2 else src.with_suffix(".pptx")
    if not src.exists():
        print(f"error: {src} not found")
        return 2
    if out.exists() and not force and edited_in_powerpoint(out):
        print(
            f"stopped: {out} was edited in PowerPoint after it was built, and a rebuild would "
            f"lose those edits.\n"
            f"  1. See them:   uv run tools/diff_pptx.py {out} {src}\n"
            f"  2. Carry them into {src} (or ask Claude to).\n"
            f"  3. Rebuild:    uv run tools/build_pptx.py {src} --force"
        )
        return 2
    try:
        count = build(src, out)
    except PermissionError:
        print(f"error: can't write {out}. Is it open in PowerPoint? Close it and run again.")
        return 2
    print(f"Wrote {out} ({count} slides)")
    for w in WARNINGS:
        print("WARNING:", w)
    return 1 if WARNINGS else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
