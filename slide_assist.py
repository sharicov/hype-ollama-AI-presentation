#!/usr/bin/env python3
"""Clipboard "help me write" helper for Hype (Wayland / Hyprland).

Select text in Hype's Markdown editor, copy it, run this script (bind it to a
hotkey), type an instruction, then paste the result back.

Needs: wl-clipboard, wofi (or zenity as a fallback), libnotify (notify-send).

Environment overrides:
  OLLAMA_URL    default http://localhost:11434
  OLLAMA_MODEL  default qwen3.5:9b (fast; a 35B model is better but slower)
"""
import json
import os
import shutil
import subprocess
import sys
import urllib.error
import urllib.request

URL = os.environ.get("OLLAMA_URL", "http://localhost:11434").rstrip("/")
MODEL = os.environ.get("OLLAMA_MODEL", "qwen3.5:9b")


def run(*cmd, inp=None):
    return subprocess.run(cmd, input=inp, capture_output=True, text=True).stdout


def notify(msg):
    if shutil.which("notify-send"):
        subprocess.run(["notify-send", "Slide AI", msg])


def ask_instruction():
    if shutil.which("wofi"):
        return run("wofi", "--dmenu", "--prompt", "AI: ", "--lines", "0", inp="").strip()
    if shutil.which("zenity"):
        return run("zenity", "--entry", "--text", "AI instruction:").strip()
    sys.exit("Install wofi or zenity to enter an instruction.")


def main():
    selected = run("wl-paste", "-n")
    if not selected.strip():
        notify("Clipboard is empty: select and copy slide text first.")
        return
    instruction = ask_instruction()
    if not instruction:
        return

    notify("Working...")
    body = json.dumps({
        "model": MODEL, "stream": False, "think": False,
        "options": {"num_ctx": 8192, "temperature": 0.4},
        "messages": [
            {"role": "system", "content":
                "You edit slides written in Markdown (slides separated by ---). "
                "Apply the user's instruction to the text. Output ONLY the revised "
                "Markdown, no explanation, no code fence. Keep slides short."},
            {"role": "user", "content": f"Instruction: {instruction}\n\nText:\n{selected}"},
        ],
    }).encode()
    req = urllib.request.Request(f"{URL}/api/chat", body, {"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=600) as r:
            out = json.load(r)["message"]["content"].strip()
    except urllib.error.URLError as e:
        notify(f"Ollama error: {e}")
        return

    subprocess.run(["wl-copy"], input=out, text=True)
    notify("Done: paste with Ctrl+V")


if __name__ == "__main__":
    main()
