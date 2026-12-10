#!/usr/bin/env python3
"""Usage: pptx_to_hype.py deck.pptx talk/presentation.md [--theme NAME]"""
import argparse, re, shutil, subprocess, sys
from pathlib import Path
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

SKIP = {PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.DATE}
TITLES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
BODIES = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}
HYPE = shutil.which("hype")

def walk(shapes):
    for s in sorted(shapes, key=lambda s: (s.top or 0, s.left or 0)):
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from walk(s.shapes)
        else:
            yield s

def ptype(s):
    return s.placeholder_format.type if s.is_placeholder else None

def text_lines(shape, bullets):
    lines = []
    for p in shape.text_frame.paragraphs:
        t = p.text.replace("\x0b", " ").strip()
        if t:
            lines.append(("  " * p.level + "- " + t) if (bullets or p.level) else t)
    return lines

def table_md(tbl):
    rows = [[c.text.strip().replace("|", "\\|").replace("\n", " ") for c in r.cells]
            for r in tbl.rows]
    head, *body = rows
    out = ["| " + " | ".join(head) + " |", "| " + " | ".join("---" for _ in head) + " |"]
    return "\n".join(out + ["| " + " | ".join(r) + " |" for r in body])

def convert_slide(slide, n, img_dir):
    pic, title, blocks = None, None, []
    for s in walk(slide.shapes):
        pt = ptype(s)
        if pt in SKIP:
            continue
        if s.shape_type == MSO_SHAPE_TYPE.PICTURE:
            if pic is None:
                ext = s.image.ext
                name = f"slide{n:02d}.{ext}"
                img_dir.mkdir(parents=True, exist_ok=True)
                (img_dir / name).write_bytes(s.image.blob)
                pic = name
                if ext.lower() not in {"png", "jpg", "jpeg", "gif", "webp", "svg"}:
                    print(f"slide {n}: {ext} image may not be supported by Hype", file=sys.stderr)
            else:
                print(f"slide {n}: extra picture skipped (Hype allows one per slide)", file=sys.stderr)
        elif s.has_text_frame and s.text_frame.text.strip():
            if pt in TITLES and title is None:
                title = "# " + s.text_frame.text.replace("\x0b", " ").strip()
            else:
                blocks.append("\n".join(text_lines(s, pt in BODIES)))
        elif getattr(s, "has_table", False) and s.has_table:
            blocks.append(table_md(s.table))
    parts = ([f"![]({pic})"] if pic else []) + ([title] if title else []) + blocks
    if slide.has_notes_slide:
        notes = slide.notes_slide.notes_text_frame.text.strip().replace("-->", "->")
        if notes:
            parts.append(f"<!--\n{notes}\n-->")
    return "\n\n".join(parts) or "# "

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx"); ap.add_argument("output"); ap.add_argument("--theme")
    a = ap.parse_args()
    out = Path(a.output).expanduser(); out.parent.mkdir(parents=True, exist_ok=True)
    front = ""
    if HYPE:
        if not out.exists():
            cmd = [HYPE, "new", str(out), "--title", Path(a.pptx).stem]
            if a.theme: cmd += ["--theme", a.theme]
            subprocess.run(cmd, check=True)
        m = re.match(r"\A---\n.*?\n---\n", out.read_text(), re.S)
        front = m.group(0) + "\n" if m else ""
    prs = Presentation(a.pptx)
    slides = [convert_slide(s, i, out.parent / "images") for i, s in enumerate(prs.slides, 1)]
    out.write_text(front + "\n\n---\n\n".join(slides) + "\n")
    print(f"wrote {out} ({len(slides)} slides)")
    if HYPE:
        rc = subprocess.run([HYPE, "check", str(out)]).returncode
        sys.exit(rc)

main()
