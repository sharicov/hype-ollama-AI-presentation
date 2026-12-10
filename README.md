# Hype + Ollama: AI presentations

Make [Hype](https://github.com/omacom/hype) presentations with a **local AI**: generate whole decks with an [Ollama](https://ollama.com) model, convert existing Google Slides / PowerPoint decks into Hype Markdown, then keep editing them with an AI assistant ([opencode](https://opencode.ai)) while Hype shows the changes live. Export to PDF or PowerPoint. Everything runs on your machine.

Hype is a native app for Omarchy where a presentation is a Markdown file. It has no built-in AI, but it has a CLI (`hype new / check / render / export`) and reloads the file when it changes on disk. This repo uses both.

> Tested on CachyOS (Arch) with Hyprland and the fish shell, an AMD RX 6900 XT (16 GB) and Ollama with `qwen4:35b-a3b-q4_K_M`.

## What's inside

| File | Purpose |
| --- | --- |
| `make_deck.py` | Asks Ollama to write a deck, validates it with `hype check`, feeds errors back until clean, optionally exports PDF/PPTX |
| `pptx_to_hype.py` | Converts a `.pptx` (for example exported from Google Slides) into Hype Markdown, optionally letting a local model restructure each slide |
| `setup.sh` | Installs Hype, the 100-themes pack, a 16k-context Ollama model variant, the opencode config, the Hype agent skill and a Python venv with `python-pptx` |
| `slide_assist.py` | Optional "help me write" hotkey: rewrites selected slide text via the clipboard (Wayland) |

## Requirements

- Linux (Arch / CachyOS tested)
- Build tools for Hype: C++17 compiler, CMake, Qt 6.9+, FFmpeg, GNU source-highlight (see the [Hype README](https://github.com/omacom/hype))
- [Ollama](https://ollama.com) with a model pulled, e.g. `ollama pull qwen4:35b-a3b-q4_K_M`
- Python 3. `make_deck.py` and `slide_assist.py` use only the standard library; `pptx_to_hype.py` needs `python-pptx`, which `setup.sh` installs into a venv
- Optional: [opencode](https://opencode.ai) for interactive editing; `wl-clipboard`, `wofi`, `libnotify` for `slide_assist.py`

## Quick start

```sh
git clone https://github.com/sharicov/hype-ollama-AI-presentation.git
cd hype-ollama-AI-presentation
bash setup.sh          # works from fish too
```

`setup.sh` is safe to re-run. It will:

1. Clone and build Hype in `~/hype`, symlink `~/.local/bin/hype`, and make sure `~/.local/bin` is on your PATH in new terminals (it appends one line to `~/.config/fish/config.fish`, `~/.bashrc` or `~/.zshrc` if they exist; set `NO_PATH_EDIT=1` to skip this)
2. Install the [100-themes](https://github.com/bjarneo/100-themes) pack
3. Create a 16k-context variant of your model (`qwen4-16k`)
4. Write `~/.config/opencode/opencode.json` (it never overwrites an existing one, it prints the snippet instead)
5. Run `hype skill install` so coding agents know the Hype format
6. Create a virtualenv at `~/.venvs/hype-tools` with `python-pptx` (Arch blocks system-wide `pip install`)

Settings can be overridden with environment variables, for example:

```sh
BASE_MODEL=qwen3.5:9b VARIANT=qwen3.5-9b-16k INSTALL_DEV=1 VENV_DIR=~/venvs/hype bash setup.sh
```

If `hype` is not found afterwards, open a new terminal. To fix the current one in fish: `fish_add_path ~/.local/bin`.

### Manual install

```sh
git clone https://github.com/omacom/hype.git ~/hype
cd ~/hype && ./bin/build
./bin/install-dev                      # optional launcher entry
mkdir -p ~/.local/bin
ln -sf ~/hype/build/hype ~/.local/bin/hype

# put ~/.local/bin on PATH (fish)
fish_add_path ~/.local/bin                              # this terminal
echo 'fish_add_path -g ~/.local/bin' >> ~/.config/fish/config.fish   # every new terminal
# bash/zsh: echo 'export PATH="$HOME/.local/bin:$PATH"' >> ~/.bashrc

git clone --depth 1 https://github.com/bjarneo/100-themes ~/.local/share/100-themes
cd ~/.local/share/100-themes && ./install.sh --all
hype themes | head
```

## Generate a deck

```sh
python3 make_deck.py "10 slides on how Ollama works, for beginners" ~/talks/ollama/presentation.md --pdf
```

Keep the editor open beside it and the slides appear live as the file is rewritten:

```sh
hype open ~/talks/ollama/presentation.md &
```

Options:

```text
--pdf / --pptx        export next to the Markdown file
--theme NAME          theme for a new file (see `hype themes`)
--model NAME          Ollama model (default qwen4-16k, or $OLLAMA_MODEL)
--ctx N               context length (default 16384)
--fixes N             max fix-up rounds after `hype check` (default 4)
```

More examples:

```sh
python3 make_deck.py "8 slides on neural networks" ~/talks/ml/presentation.md --theme tokyo-night
hype render ~/talks/ml/presentation.md -o ~/talks/ml/slides/    # one PNG per slide
hype export ~/talks/ml/presentation.md ~/talks/ml/talk.pptx     # PowerPoint
libreoffice ~/talks/ml/talk.pptx                                # open the result
```

If the file already exists, the script edits it instead of starting over, so you can run it again with a new instruction such as "shorten every slide".

## Convert an existing deck (Google Slides / PowerPoint)

Hype cannot import `.pptx`, and its own PowerPoint export is image-only, so conversion is one-way: **Google Slides → .pptx → Hype Markdown → AI edits**.

1. In Google Slides: **File → Download → Microsoft PowerPoint (.pptx)**.
2. Convert with the venv that `setup.sh` created. Run this from the repo folder (`cd hype-ollama-AI-presentation`), or give the full path to `pptx_to_hype.py`. In fish you can activate the venv with `source ~/.venvs/hype-tools/bin/activate.fish`, or call the venv's Python directly as below:

   ```sh
   # preview one slide first (prints to the screen, writes nothing)
   ~/.venvs/hype-tools/bin/python pptx_to_hype.py ~/Downloads/talk.pptx --ai --only 3

   # convert the whole deck
   ~/.venvs/hype-tools/bin/python pptx_to_hype.py ~/Downloads/talk.pptx ~/talks/talk/presentation.md --ai --theme tokyo-night
   hype open ~/talks/talk/presentation.md
   ```

3. Review the result, then keep editing with opencode or `make_deck.py` (see below).

Modes:

| Option | What it does |
| --- | --- |
| `--ai` | **Recommended for designed decks** (cards, columns, stat tiles). Text is extracted with position hints and a local Ollama model decides what is a heading, a card or a stat, splitting dense slides. One model call per slide, so it takes a few minutes for a long deck |
| *(no `--ai`)* | Fast rule-based conversion. Multi-column slides are split into one slide per column (`--columns split`, default) or kept together (`--columns stack`) |
| `--only N` | Process only slide N and print the Markdown instead of writing a file |
| `--dump` | Print every shape (type, position, font, text) of the deck. Use it to debug a slide that converts badly |
| `--model`, `--ctx`, `--url` | Model (default `qwen4-16k`), context length and Ollama URL for `--ai` |
| `--keep-images`, `--min-image` | Picture filtering (see below) |

What gets converted and what does not:

- **Kept:** titles, text, bold labels, bullets, tables, speaker notes (as `<!-- comments -->`).
- **Skipped:** logos and template art (pictures repeated across slides, or covering less than 30% of the slide), and icon-font text such as `handshake` or `verified`.
- **Lost:** colors, fonts, cards, stat tiles, shapes and charts. Hype is text-first with one picture or video per slide, so re-add visuals with the **Media** button.
- **Check the output.** A model can change or drop a number or name. Compare figures and names against the original, especially for business decks.

If you need to keep the original design, do not convert. Keep editing the `.pptx` directly or stay in Google Slides.

## Edit with AI while you work (opencode)

Hype reloads the file when something else changes it, and **Ctrl+Z** undoes such a change. So an agent that edits the Markdown behaves like an assistant in Google Slides.

```sh
cd ~/talks/ollama
hype open presentation.md &
opencode            # then /models and pick the local Qwen4 (16k) model
```

Try prompts like:

- "make slide 4 shorter"
- "add a slide about GPUs after slide 6"
- "translate the deck to Hebrew"
- "change slide 4 design, then run `hype check`"

Pause typing for a second before the agent writes, so Hype's autosave runs. Hype does not overwrite your unsaved edits.

**Check the model name next to "Build" before sending.** opencode also offers hosted models. Pick your local Ollama model if you want everything to stay on your machine.

### Context length matters

Ollama defaults to a 4096-token context, and an agent prompt (system prompt + Hype skill + your file) needs more. The error `the prompt is longer than the context length` means the model is still at the default. The OpenAI-compatible `/v1` endpoint that opencode uses cannot request a larger context per call, so bake it into a model variant (this is what `setup.sh` does):

```sh
printf 'FROM qwen4:35b-a3b-q4_K_M\nPARAMETER num_ctx 16384\n' > Modelfile.qwen4
ollama create qwen4-16k -f Modelfile.qwen4
```

Verify with `ollama ps`: the `CONTEXT` column should show `16384` and the name should be `qwen4-16k`.

The opencode config (`~/.config/opencode/opencode.json`) should list that variant with a matching limit:

```json
{
  "$schema": "https://opencode.ai/config.json",
  "provider": {
    "ollama": {
      "npm": "@ai-sdk/openai-compatible",
      "name": "Ollama",
      "options": { "baseURL": "http://localhost:11434/v1" },
      "models": {
        "qwen4-16k": {
          "name": "Qwen4 35B (16k)",
          "limit": { "context": 16384, "output": 4096 }
        },
        "qwen3.5:9b": { "name": "Qwen3.5 9B" }
      }
    }
  }
}
```

Check it parses: `python3 -m json.tool ~/.config/opencode/opencode.json > /dev/null && echo "JSON OK"`.

## Quick rewrites with a hotkey (optional)

Agents depend on good tool calling, and small models can fumble file edits. `slide_assist.py` is a simpler fallback: select slide text in Hype's Markdown editor, copy it, press a hotkey, type an instruction, and paste the result.

Hyprland binding:

```text
bind = SUPER ALT, A, exec, python3 ~/hype-ollama-AI-presentation/slide_assist.py
```

It uses `qwen3.5:9b` by default (override with `OLLAMA_MODEL`). If `wofi` does not return typed text, install `zenity` and the script falls back to it.

## Performance tips (16 GB GPU)

- A 36 GB model on a 16 GB card runs partly on the CPU (about 46% GPU / 54% CPU here). The mixture-of-experts design (about 3B active parameters) keeps it usable, but it is slower than a model that fits in VRAM.
- Check the split with `ollama ps`. `100% CPU` means ROCm is not in use. On Arch install the `ollama-rocm` package.
- These settings reduce KV-cache memory. Put them in `sudo systemctl edit ollama`:

  ```ini
  [Service]
  Environment="OLLAMA_FLASH_ATTENTION=1"
  Environment="OLLAMA_KV_CACHE_TYPE=q8_0"
  ```

  Then `sudo systemctl restart ollama`.
- Use a smaller 16k variant (for example `qwen3.5:9b`) for quick edits and the big model for generating whole decks.
- The first request after idle is slow while Ollama reloads the model. `OLLAMA_KEEP_ALIVE=1h` keeps it loaded longer if you have the RAM.

## Troubleshooting

| Problem | Fix |
| --- | --- |
| `FileNotFoundError: 'hype'` | Hype is not on PATH. Symlink `build/hype` into `~/.local/bin` or set `HYPE=/path/to/hype` |
| `fish: Unknown command: hype` (it worked before) | `~/.local/bin` dropped off PATH. Check `ls -l ~/.local/bin/hype` and `ls ~/hype/build/hype`; if both exist run `fish_add_path ~/.local/bin`, and make it permanent with `echo 'fish_add_path -g ~/.local/bin' >> ~/.config/fish/config.fish`. The `-g` form is re-applied at every shell start, so a reset of fish's saved path list cannot remove it |
| `hype check` fails on missing images | The model cannot create media. Ask for "no images" in the topic |
| Slides too wordy | Ask for "max 4 short bullets per slide". `hype check` warns when text shrinks below a readable size |
| `prompt is longer than the context length` | Use the 16k variant (see above) and confirm with `ollama ps` |
| opencode ignores the config | Validate the JSON and make sure model names match `ollama list` exactly |
| fish: `Expected a string, but found a redirection` | Fish has no `<< EOF` heredocs. Use `printf '%s\n' '...' > file` or an editor |
| Cannot reach Ollama | Start it: `ollama serve`, or `sudo systemctl start ollama` |
| `externally-managed-environment` on `pip install` | Arch blocks system-wide pip. Use the venv from `setup.sh` (`python3 -m venv ~/.venvs/hype-tools`, then `~/.venvs/hype-tools/bin/pip install python-pptx`) |
| `activate: not a fish script` | In fish use `source ~/.venvs/hype-tools/bin/activate.fish`, or call `~/.venvs/hype-tools/bin/python` directly |
| `pip install python-pptx` fails building `lxml` | `sudo pacman -S --needed base-devel libxml2 libxslt`, then retry |
| Converted slides are one big block, or a logo fills the background | Use `--ai`. For a stubborn slide run `--dump --only N` and check which shapes are in it |

## Credits

- [Hype](https://github.com/omacom/hype) by omacom
- [100-themes](https://github.com/bjarneo/100-themes) by bjarneo
- [Ollama](https://ollama.com) and [opencode](https://opencode.ai)

This repo only contains glue scripts and docs; see each project for its own license. Add a license of your choice for this repository (for example MIT).
