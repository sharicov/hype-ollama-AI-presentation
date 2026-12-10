#!/usr/bin/env python3
"""Convert a .pptx (e.g. exported from Google Slides) into a Hype Markdown draft.

Hype is text-first with one picture per slide, so design (cards, tiles, icons,
logos) is NOT preserved. This script keeps the *content*:

  * title, text, bold labels, bullets, tables, speaker notes
  * columns are read left-to-right (not interleaved)
  * repeated pictures (logos, template backgrounds) and small pictures are skipped
  * icon-font text ("handshake", "verified", ...) is skipped
  * multi-column slides are split into one Hype slide per column (--columns split,
    the default) or kept as one slide (--columns stack)

Usage:
  pptx_to_hype.py deck.pptx talk/presentation.md [--theme NAME]
                  [--columns split|stack] [--keep-images] [--min-image 0.30]
  pptx_to_hype.py deck.pptx --dump [--only N]      # print raw shapes (debugging)
  pptx_to_hype.py deck.pptx out.md --ai [--only N] # local model restructures each slide
                  [--model qwen4-16k] [--ctx 16384] [--url http://localhost:11434]

--ai is recommended for design-heavy decks (cards, stat tiles, columns): the
script extracts text with position hints and an Ollama model decides what is a
heading, a card or a stat. Always review the result: check numbers and names.

Needs: pip install python-pptx   (use a venv, see README)
"""
import argparse
import hashlib
import re
import shutil
import subprocess
import json
import sys
import urllib.error
import urllib.request
from collections import Counter
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

HYPE = shutil.which("hype")
SKIP_PH = {PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.DATE}
TITLE_PH = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
ICON_FONT = re.compile(r"icon|symbol|awesome|glyph", re.I)
IMG_OK = {"png", "jpg", "jpeg", "gif", "webp", "svg"}


# ---------- shape helpers ----------------------------------------------------
def walk(shapes):
    for s in shapes:
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from walk(s.shapes)
        else:
            yield s


def box(s):
    return (s.left or 0, s.top or 0, (s.left or 0) + (s.width or 0), (s.top or 0) + (s.height or 0))


def ph_type(s):
    try:
        return s.placeholder_format.type if s.is_placeholder else None
    except Exception:
        return None


def is_icon_text(s):
    """Text boxes rendered with an icon font, or a tiny box holding one lowercase word."""
    runs = [r for p in s.text_frame.paragraphs for r in p.runs]
    if runs and all(r.font.name and ICON_FONT.search(r.font.name) for r in runs):
        return True
    txt = s.text_frame.text.strip()
    small = (s.width or 0) < 914400 * 0.9 and (s.height or 0) < 914400 * 0.9  # < 0.9 inch
    return small and bool(re.fullmatch(r"[a-z][a-z0-9_]{2,30}", txt))


def para_md(p):
    """One paragraph -> Markdown, keeping bold/italic runs."""
    out, bold_label = [], False
    for i, r in enumerate(p.runs):
        t = r.text.replace("\x0b", " ")
        if not t.strip():
            out.append(t)
            continue
        lead, core, trail = t[: len(t) - len(t.lstrip())], t.strip(), t[len(t.rstrip()):]
        if r.font.bold:
            core = f"**{core}**"
            if i == 0 or not "".join(x.text for x in p.runs[:i]).strip():
                bold_label = True
        elif r.font.italic:
            core = f"*{core}*"
        out.append(lead + core + trail)
    return re.sub(r"\s+", " ", "".join(out)).strip(), bold_label


def block_lines(shape):
    """Text shape -> list of Markdown lines (bullets for labelled/indented paragraphs)."""
    lines = []
    for p in shape.text_frame.paragraphs:
        text, labelled = para_md(p)
        if not text:
            continue
        if p.level > 0:
            lines.append("  " * (p.level - 1) + "  - " + text)
        elif labelled:
            lines.append("- " + text)
        else:
            lines.append(text)
    return lines


def table_md(tbl):
    rows = [[c.text.strip().replace("|", "\\|").replace("\n", " ") for c in r.cells] for r in tbl.rows]
    if not rows:
        return ""
    head, *body = rows
    out = ["| " + " | ".join(head) + " |", "| " + " | ".join("---" for _ in head) + " |"]
    return "\n".join(out + ["| " + " | ".join(r) + " |" for r in body])


# ---------- slide analysis -----------------------------------------------------
def group_columns(shapes, slide_w):
    """Cluster text shapes into columns by horizontal overlap; sort each top-to-bottom."""
    cols = []  # each: dict(l, r, items)
    for s in sorted(shapes, key=lambda s: box(s)[0]):
        l, t, r, b = box(s)
        cx = (l + r) / 2
        for c in cols:
            if c["l"] - slide_w * 0.01 <= cx <= c["r"] + slide_w * 0.01:
                c["l"], c["r"] = min(c["l"], l), max(c["r"], r)
                c["items"].append(s)
                break
        else:
            cols.append({"l": l, "r": r, "items": [s]})
    cols.sort(key=lambda c: c["l"])
    for c in cols:
        c["items"].sort(key=lambda s: (box(s)[1], box(s)[0]))
    return [c["items"] for c in cols]


def analyse(slide, slide_w, slide_h, repeated, args, img_dir, n):
    title, texts, tables, picture = None, [], [], None
    for s in walk(slide.shapes):
        pt = ph_type(s)
        if pt in SKIP_PH:
            continue
        if s.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                blob, ext = s.image.blob, s.image.ext.lower()
            except Exception:
                continue
            l, t, r, b = box(s)
            area = max(r - l, 0) * max(b - t, 0) / float(slide_w * slide_h)
            digest = hashlib.sha1(blob).hexdigest()
            if digest in repeated:
                continue  # logo / template background repeated across slides
            if area < args.min_image and not args.keep_images:
                continue  # logos, icons, small decorations
            if picture is None and ext in IMG_OK:
                img_dir.mkdir(parents=True, exist_ok=True)
                name = f"slide{n:02d}.{ext}"
                (img_dir / name).write_bytes(blob)
                picture = name
            else:
                print(f"slide {n}: extra/unsupported picture skipped", file=sys.stderr)
        elif getattr(s, "has_table", False) and s.has_table:
            tables.append(s)
        elif s.has_text_frame and s.text_frame.text.strip():
            if is_icon_text(s):
                continue
            if pt in TITLE_PH and title is None:
                title = s
            else:
                texts.append(s)

    # no title placeholder: take the top-most wide text shape in the top 18% of the slide
    if title is None and texts:
        cand = [s for s in texts if box(s)[1] < slide_h * 0.18 and (s.width or 0) > slide_w * 0.4]
        if cand:
            title = min(cand, key=lambda s: box(s)[1])
            texts.remove(title)
    return title, texts, tables, picture


def one_line(shape):
    return re.sub(r"\s+", " ", shape.text_frame.text.replace("\x0b", " ")).strip()


def render_column(items, title_text, notes_extra):
    """A column of shapes -> a Hype slide body: first line is the headline."""
    lines = []
    first_done = False
    for s in items:
        ls = block_lines(s)
        if not ls:
            continue
        if not first_done:
            head = re.sub(r"^- ", "", ls[0]).replace("**", "")
            lines.append("# " + head)
            ls = ls[1:]
            first_done = True
        lines.extend(ls)
    body = []
    for ln in lines:
        body.append(ln)
    # blank line between plain paragraphs; keep bullets tight
    out = []
    for i, ln in enumerate(body):
        out.append(ln)
        nxt = body[i + 1] if i + 1 < len(body) else None
        if nxt is not None and not (ln.lstrip().startswith("- ") and nxt.lstrip().startswith("- ")):
            out.append("")
    md = "\n".join(out).strip()
    if title_text:
        md += f"\n\n<!-- slide title: {title_text.replace('-->', '->')} -->"
    return md


def convert_slide(slide, n, slide_w, slide_h, repeated, args, img_dir):
    title, texts, tables, picture = analyse(slide, slide_w, slide_h, repeated, args, img_dir, n)
    title_text = one_line(title) if title is not None else ""
    cols = group_columns(texts, slide_w) if texts else []
    notes = ""
    if slide.has_notes_slide:
        notes = slide.notes_slide.notes_text_frame.text.strip().replace("-->", "->")
    note_md = f"<!--\n{notes}\n-->" if notes else ""
    tbl_md = [table_md(t.table) for t in tables]

    slides = []
    if len(cols) >= 2 and args.columns == "split":
        for i, items in enumerate(cols):
            parts = []
            if i == 0 and picture:
                parts.append(f"![]({picture})")
            parts.append(render_column(items, title_text, None))
            if i == 0:
                parts += tbl_md
                if note_md:
                    parts.append(note_md)
            slides.append("\n\n".join(p for p in parts if p))
    else:
        parts = [f"![]({picture})"] if picture else []
        if title_text:
            parts.append("# " + title_text)
        for items in cols:
            for s in items:
                parts.append("\n".join(block_lines(s)))
        parts += tbl_md
        if note_md:
            parts.append(note_md)
        slides.append("\n\n".join(p for p in parts if p) or "# ")
    return slides


# ---------- debugging ------------------------------------------------------------------
def dump(prs, only):
    sw, sh = prs.slide_width, prs.slide_height
    for n, sl in enumerate(prs.slides, 1):
        if only and n != only:
            continue
        print(f"\n=== slide {n} ===")
        for s in walk(sl.shapes):
            l, t, rr, bb = box(s)
            fonts = set()
            txt = ""
            if s.has_text_frame:
                fonts = {r.font.name for p in s.text_frame.paragraphs for r in p.runs if r.font.name}
                txt = s.text_frame.text[:70].replace("\n", " / ").replace("\x0b", " ")
            print(f"{str(s.shape_type):24} x={l*100//sw:3}% y={t*100//sh:3}% "
                  f"w={(rr-l)*100//sw:3}% h={(bb-t)*100//sh:3}% fonts={sorted(fonts)} {txt!r}")


# ---------- AI mode ----------------------------------------------------------------------
SYSTEM = """You convert ONE slide of a PowerPoint export into slides for Hype, a Markdown presentation app.

Rules:
- Output ONLY Markdown. Separate slides with a line containing only --- (blank line before and after).
- A Hype slide has one short `# headline`, then at most 5 short bullets (`- `) or 1-2 short lines. Bold labels like **Label:** are fine.
- The input lists the slide's text boxes with their position (x, y, width as % of the slide). Boxes with similar x form one column or card; a card usually starts with its title box. If the source holds 2+ cards/columns, or more than about 6 lines, SPLIT it into several slides, one per card/column.
- A big-number tile (for example "100x" with the label "PERFORMANCE") is a stat: show it as `# 100x` with the label on the next line, or merge it into the nearby bullets. Never let a stat tile become the headline of unrelated cards.
- Keep every number, name, date and claim exactly as written. Do not invent facts. Drop words that are only icon names (handshake, verified, flag, ...).
- If the source slide has a title that you do not use as a headline, keep it as a short <!-- comment --> on the first slide. Keep speaker notes as a <!-- comment --> too.
- No code fences, no explanations."""


def raw_lines(shape):
    """Like block_lines, but a fully bold paragraph stays a plain bold line (a card title)."""
    lines = []
    for p in shape.text_frame.paragraphs:
        text, labelled = para_md(p)
        if not text:
            continue
        if p.level > 0:
            lines.append("  " * (p.level - 1) + "  - " + text)
        elif labelled and not re.fullmatch(r"\*\*[^*]+\*\*", text):
            lines.append("- " + text)
        else:
            lines.append(text)
    return lines


def raw_boxes(slide, sw, sh):
    """Text boxes and tables in reading order: full-width header boxes first, then
    column by column (top to bottom), each with a position hint."""
    items = []
    for s in walk(slide.shapes):
        if ph_type(s) in SKIP_PH:
            continue
        l, t, rr, bb = box(s)
        if getattr(s, "has_table", False) and s.has_table:
            body = table_md(s.table)
        elif s.has_text_frame and s.text_frame.text.strip() and not is_icon_text(s):
            body = "\n".join(raw_lines(s))
        else:
            continue
        hint = f"[x={l*100//sw}% y={t*100//sh}% w={(rr-l)*100//sw}%]"
        items.append({"cx": (l + rr) / 2, "t": t, "l": l, "wide": (rr - l) > sw * 0.6,
                      "text": f"{hint} {body}"})
    wide = sorted((i for i in items if i["wide"]), key=lambda i: (i["t"], i["l"]))
    narrow = sorted((i for i in items if not i["wide"]), key=lambda i: i["cx"])
    cols, last = [], None
    for i in narrow:
        if last is None or i["cx"] - last > sw * 0.12:
            cols.append([])
        cols[-1].append(i)
        last = i["cx"]
    out = [i["text"] for i in wide]
    for c in cols:
        out += [i["text"] for i in sorted(c, key=lambda i: (i["t"], i["l"]))]
    return out


def strip_fence(text):
    t = text.strip()
    t = re.sub(r"^```(?:markdown|md)?\s*\n", "", t)
    t = re.sub(r"\n```\s*$", "", t)
    return t.strip()


def ollama_chat(url, model, ctx, messages):
    body = json.dumps({
        "model": model, "messages": messages, "stream": False, "think": False,
        "options": {"num_ctx": ctx, "temperature": 0.2},
    }).encode()
    req = urllib.request.Request(url.rstrip("/") + "/api/chat", body, {"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=1800) as r:
            return json.load(r)["message"]["content"]
    except urllib.error.URLError as e:
        sys.exit(f"Cannot reach Ollama at {url}: {e}\nIs `ollama serve` running?")


def ai_convert(slide, n, sw, sh, args, picture):
    boxes = raw_boxes(slide, sw, sh)
    notes = ""
    if slide.has_notes_slide:
        notes = slide.notes_slide.notes_text_frame.text.strip()
    prompt = f"Source slide {n}. Text boxes:\n\n" + "\n\n".join(boxes)
    if notes:
        prompt += f"\n\nSpeaker notes:\n{notes}"
    out = strip_fence(ollama_chat(args.url, args.model, args.ctx, [
        {"role": "system", "content": SYSTEM},
        {"role": "user", "content": prompt},
    ]))
    if not out:
        out = "\n\n".join(boxes) or "# "
    if picture:
        out = f"![]({picture})\n\n{out}"
    return out


# ---------- main ----------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("output", nargs="?", help="Markdown file to write (not needed with --dump)")
    ap.add_argument("--theme")
    ap.add_argument("--columns", choices=["split", "stack"], default="split")
    ap.add_argument("--keep-images", action="store_true", help="keep small pictures too")
    ap.add_argument("--min-image", type=float, default=0.30,
                    help="min share of the slide area a picture must cover (default 0.30)")
    ap.add_argument("--ai", action="store_true", help="let a local Ollama model restructure each slide")
    ap.add_argument("--model", default="qwen4-16k")
    ap.add_argument("--ctx", type=int, default=16384)
    ap.add_argument("--url", default="http://localhost:11434")
    ap.add_argument("--only", type=int, help="process only this slide number and print instead of writing")
    ap.add_argument("--dump", action="store_true", help="print the raw shapes and exit")
    args = ap.parse_args()

    prs = Presentation(args.pptx)
    if args.dump:
        dump(prs, args.only)
        return
    if not args.output and not args.only:
        ap.error("output is required (or use --only N / --dump)")

    sw, sh = prs.slide_width, prs.slide_height
    out = Path(args.output).expanduser() if args.output else Path("/tmp/hype-preview/presentation.md")
    out.parent.mkdir(parents=True, exist_ok=True)

    front = ""
    if HYPE and not args.only:
        if not out.exists():
            cmd = [HYPE, "new", str(out), "--title", Path(args.pptx).stem]
            if args.theme:
                cmd += ["--theme", args.theme]
            subprocess.run(cmd, check=True)
        m = re.match(r"\A---\n.*?\n---\n", out.read_text(), re.S)
        front = m.group(0) + "\n" if m else ""

    # pictures that appear on several slides are logos / template art: skip them
    counts = Counter()
    for sl in prs.slides:
        seen = set()
        for s in walk(sl.shapes):
            if s.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    seen.add(hashlib.sha1(s.image.blob).hexdigest())
                except Exception:
                    pass
        counts.update(seen)
    repeated = {h for h, c in counts.items() if c >= 2 and len(prs.slides) > 2}

    slides = []
    for i, sl in enumerate(prs.slides, 1):
        if args.only and i != args.only:
            continue
        if args.ai:
            print(f"slide {i}/{len(prs.slides)} ...", file=sys.stderr, flush=True)
            _, _, _, pic = analyse(sl, sw, sh, repeated, args, out.parent / "images", i)
            slides.append(ai_convert(sl, i, sw, sh, args, pic))
        else:
            slides += convert_slide(sl, i, sw, sh, repeated, args, out.parent / "images")

    md = "\n\n---\n\n".join(slides) + "\n"
    if args.only:
        print(md)
        return
    out.write_text(front + md)
    print(f"wrote {out}: {len(prs.slides)} source slides -> {len(slides)} chunks")
    if HYPE:
        sys.exit(subprocess.run([HYPE, "check", str(out)]).returncode)


if __name__ == "__main__":
    main()
