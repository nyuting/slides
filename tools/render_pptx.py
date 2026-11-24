# /// script
# requires-python = ">=3.10"
# dependencies = ["pywin32; sys_platform == 'win32'"]
# ///
"""Export every slide of a .pptx to PNG, through the installed PowerPoint.

Usage, from the repo root:

    uv run tools/render_pptx.py radar.pptx              # writes renders/radar/slide-01.png ...
    uv run tools/render_pptx.py radar.pptx some/folder

Windows with PowerPoint only: it drives PowerPoint over COM. It exists so Claude can look at the
slides as images after a build and catch what the overflow warnings can't (a crowded diagram,
a bad line break, a table that reads badly). PowerPoint opens the file read-only and without a
window; if PowerPoint was already running, it is left running.
"""

from __future__ import annotations

import sys
from pathlib import Path


def render(src: Path, out: Path) -> int:
    """Write out/slide-NN.png for every slide of src; return the number of slides."""
    import pythoncom  # pywin32 exists only on Windows, so import it after main() checks
    import win32com.client

    out.mkdir(parents=True, exist_ok=True)
    for old in out.glob("slide-*.png"):
        old.unlink()
    pythoncom.CoInitialize()
    app = win32com.client.Dispatch("PowerPoint.Application")
    already_open = app.Presentations.Count
    pres = app.Presentations.Open(str(src.resolve()), -1, 0, 0)  # read-only, no window
    try:
        for i in range(1, pres.Slides.Count + 1):
            pres.Slides(i).Export(str((out / f"slide-{i:02d}.png").resolve()), "PNG", 1600, 900)
        return int(pres.Slides.Count)
    finally:
        pres.Close()
        if already_open == 0:
            app.Quit()


def main(argv: list[str]) -> int:
    if len(argv) not in (2, 3) or argv[1] in ("-h", "--help"):
        print("usage: uv run tools/render_pptx.py DECK.pptx [OUT_FOLDER]")
        return 2
    if sys.platform != "win32":
        print("error: this needs Windows with PowerPoint installed")
        return 2
    src = Path(argv[1])
    out = Path(argv[2]) if len(argv) == 3 else Path("renders") / src.stem
    if not src.exists():
        print(f"error: {src} not found")
        return 2
    count = render(src, out)
    print(f"Exported {count} slides to {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
