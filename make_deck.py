#!/usr/bin/env python3
"""Generate a Hype presentation with a local Ollama model.

The model writes the Markdown, `hype check` validates it, and any problems are
fed back to the model until the deck is clean (or the retry limit is reached).

Usage:
  make_deck.py "10 slides on how Ollama works" talk/presentation.md [--pdf] [--pptx]
               [--theme tokyo-night] [--model qwen4-16k] [--ctx 16384] [--fixes 4]

Environment overrides:
  HYPE          path to the hype binary (default: found on PATH)
  OLLAMA_URL    default http://localhost:11434
  OLLAMA_MODEL  default qwen4-16k
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import urllib.error
import urllib.request
from pathlib import Path

HYPE = os.environ.get("HYPE") or shutil.which("hype")
OLLAMA_URL = os.environ.get("OLLAMA_URL", "http://localhost:11434").rstrip("/")
DEFAULT_MODEL = os.environ.get("OLLAMA_MODEL", "qwen4-16k")


def hype(*args):
    """Run the hype CLI. Returns (exit_code, combined_output)."""
    r = subprocess.run([HYPE, *args], capture_output=True, text=True)
    return r.returncode, (r.stdout + r.stderr).strip()


def chat(model, ctx, messages):
    body = json.dumps({
        "model": model,
        "messages": messages,
        "stream": False,
        "think": False,  # skip reasoning output; remove to let the model think
        "options": {"num_ctx": ctx, "temperature": 0.4},
    }).encode()
    req = urllib.request.Request(
        f"{OLLAMA_URL}/api/chat", body, {"Content-Type": "application/json"}
    )
    try:
        with urllib.request.urlopen(req, timeout=1800) as r:
            return json.load(r)["message"]["content"]
    except urllib.error.URLError as e:
        sys.exit(f"Cannot reach Ollama at {OLLAMA_URL}: {e}\nIs `ollama serve` running?")


def clean(text):
    """Strip a wrapping ```markdown fence if the model added one."""
    t = text.strip()
    if t.startswith(("```markdown", "```md")) and t.endswith("```"):
        t = t.split("\n", 1)[1].rsplit("```", 1)[0]
    return t.strip() + "\n"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("topic", help="what the deck is about / instructions")
    ap.add_argument("output", help="path to the .md file (created if missing)")
    ap.add_argument("--pdf", action="store_true", help="export a PDF next to the file")
    ap.add_argument("--pptx", action="store_true", help="export a PowerPoint next to the file")
    ap.add_argument("--theme", help="theme for a new file (see `hype themes`)")
    ap.add_argument("--model", default=DEFAULT_MODEL, help=f"Ollama model (default {DEFAULT_MODEL})")
    ap.add_argument("--ctx", type=int, default=16384, help="num_ctx (default 16384)")
    ap.add_argument("--fixes", type=int, default=4, help="max fix-up rounds after hype check")
    args = ap.parse_args()

    if not HYPE:
        sys.exit("hype not found. Install it or set HYPE=/path/to/hype")

    out = Path(args.output).expanduser()
    out.parent.mkdir(parents=True, exist_ok=True)

    if not out.exists():
        cmd = ["new", str(out), "--title", args.topic[:60]]
        if args.theme:
            cmd += ["--theme", args.theme]
        rc, msg = hype(*cmd)
        if rc != 0:
            sys.exit(f"hype new failed:\n{msg}")

    skeleton = out.read_text()
    rc, fmt = hype("help", "format")
    if rc != 0:
        sys.exit(f"hype help format failed:\n{fmt}")

    messages = [
        {"role": "system", "content":
            "You write presentations in Hype's Markdown format. Output ONLY the raw "
            "Markdown file, no explanations, no wrapping code fence. Keep the existing "
            "front matter. Keep slides short: big headlines, few bullets. "
            "Use <!-- comments --> for speaker notes. Do not invent image files.\n\n"
            "FORMAT REFERENCE:\n" + fmt},
        {"role": "user", "content": f"Starting file:\n{skeleton}\n\nTask: {args.topic}"},
    ]

    for attempt in range(args.fixes + 1):
        md = clean(chat(args.model, args.ctx, messages))
        out.write_text(md)
        rc, report = hype("check", str(out))
        print(f"[attempt {attempt}] hype check -> {rc}")
        if rc == 0:
            break
        print(report)
        messages += [
            {"role": "assistant", "content": md},
            {"role": "user", "content":
                "`hype check` reported these problems. Fix them and output the full "
                f"file again:\n{report}"},
        ]
    else:
        print("Warning: deck still has problems after the retry limit.", file=sys.stderr)

    for flag, ext in ((args.pdf, ".pdf"), (args.pptx, ".pptx")):
        if flag:
            target = out.with_suffix(ext)
            rc, msg = hype("export", str(out), str(target))
            print(msg or f"wrote {target}")


if __name__ == "__main__":
    main()
