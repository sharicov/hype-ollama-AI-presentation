#!/usr/bin/env bash
# One-shot setup for Hype + 100-themes + a 16k-context Ollama model + opencode.
# Safe to re-run: every step is skipped if already done.
# Works when launched from fish too:  bash setup.sh
#
# Overrides (environment variables):
#   BASE_MODEL   base Ollama model        (default qwen4:35b-a3b-q4_K_M)
#   VARIANT      name of the 16k variant  (default qwen4-16k)
#   CTX          context length           (default 16384)
#   HYPE_DIR     where to clone Hype      (default ~/hype)
#   INSTALL_DEV  set to 1 to add the "Hype (Development)" launcher entry
#   VENV_DIR     virtualenv for pptx_to_hype.py (default ~/.venvs/hype-tools)
#   NO_PATH_EDIT set to 1 to stop the script adding ~/.local/bin to your shell config
set -euo pipefail

BASE_MODEL="${BASE_MODEL:-qwen4:35b-a3b-q4_K_M}"
VARIANT="${VARIANT:-qwen4-16k}"
CTX="${CTX:-16384}"
HYPE_DIR="${HYPE_DIR:-$HOME/hype}"
THEMES_DIR="${THEMES_DIR:-$HOME/.local/share/100-themes}"
OPENCODE_CFG="$HOME/.config/opencode/opencode.json"
VENV_DIR="${VENV_DIR:-$HOME/.venvs/hype-tools}"

say() { printf '\n==> %s\n' "$*"; }
need() { command -v "$1" >/dev/null 2>&1 || { echo "Missing required command: $1" >&2; exit 1; }; }

need git
need python3

# 1. Hype -------------------------------------------------------------------
say "Hype"
if [ ! -d "$HYPE_DIR/.git" ]; then
  git clone https://github.com/omacom/hype.git "$HYPE_DIR"
fi
if [ ! -x "$HYPE_DIR/build/hype" ]; then
  echo "Building Hype (needs a C++17 compiler, CMake, Qt 6.9+, FFmpeg, GNU source-highlight)..."
  (cd "$HYPE_DIR" && ./bin/build)
fi
if [ "${INSTALL_DEV:-0}" = "1" ]; then
  (cd "$HYPE_DIR" && ./bin/install-dev)
fi
mkdir -p "$HOME/.local/bin"
ln -sf "$HYPE_DIR/build/hype" "$HOME/.local/bin/hype"

# Make sure ~/.local/bin is on PATH in new terminals (idempotent; skip with NO_PATH_EDIT=1).
add_line() {  # add_line FILE LINE
  mkdir -p "$(dirname "$1")"
  grep -qsF "$2" "$1" || { printf '%s\n' "$2" >> "$1"; echo "Added to $1: $2"; }
}
if [ "${NO_PATH_EDIT:-0}" != "1" ]; then
  if command -v fish >/dev/null 2>&1; then
    # -g re-applies the path at every fish start, so a reset of fish_user_paths cannot remove it
    add_line "$HOME/.config/fish/config.fish" 'fish_add_path -g ~/.local/bin'
  fi
  [ -f "$HOME/.bashrc" ] && add_line "$HOME/.bashrc" 'export PATH="$HOME/.local/bin:$PATH"'
  [ -f "$HOME/.zshrc" ] && add_line "$HOME/.zshrc" 'export PATH="$HOME/.local/bin:$PATH"'
fi
case ":$PATH:" in
  *":$HOME/.local/bin:"*) ;;
  *) echo "NOTE: open a new terminal (or run: fish_add_path ~/.local/bin) so 'hype' is found" ;;
esac

# 2. Themes -------------------------------------------------------------------
say "100-themes"
if [ ! -d "$THEMES_DIR" ]; then
  git clone --depth 1 https://github.com/bjarneo/100-themes "$THEMES_DIR"
  (cd "$THEMES_DIR" && ./install.sh --all)
else
  echo "Already present at $THEMES_DIR"
fi
"$HOME/.local/bin/hype" themes | head -n 5 || true

# 3. Ollama 16k variant ---------------------------------------------------------
say "Ollama model variant"
if command -v ollama >/dev/null 2>&1; then
  if ollama list | awk '{print $1}' | grep -q "^${VARIANT}\(:latest\)\?$"; then
    echo "$VARIANT already exists"
  elif ollama list | awk '{print $1}' | grep -q "^${BASE_MODEL}$"; then
    tmp="$(mktemp)"
    printf 'FROM %s\nPARAMETER num_ctx %s\n' "$BASE_MODEL" "$CTX" > "$tmp"
    ollama create "$VARIANT" -f "$tmp"
    rm -f "$tmp"
  else
    echo "Base model $BASE_MODEL not found. Run: ollama pull $BASE_MODEL  (then re-run this script)"
  fi
else
  echo "ollama not installed; skipping model variant."
fi

# 4. opencode config ------------------------------------------------------------
say "opencode config"
SNIPPET=$(cat <<EOF
{
  "\$schema": "https://opencode.ai/config.json",
  "provider": {
    "ollama": {
      "npm": "@ai-sdk/openai-compatible",
      "name": "Ollama",
      "options": { "baseURL": "http://localhost:11434/v1" },
      "models": {
        "$VARIANT": {
          "name": "$VARIANT",
          "limit": { "context": $CTX, "output": 4096 }
        },
        "qwen3.5:9b": { "name": "Qwen3.5 9B" }
      }
    }
  }
}
EOF
)
if [ -f "$OPENCODE_CFG" ]; then
  echo "$OPENCODE_CFG already exists, not overwriting. Merge this into it:"
  echo "$SNIPPET"
else
  mkdir -p "$(dirname "$OPENCODE_CFG")"
  printf '%s\n' "$SNIPPET" > "$OPENCODE_CFG"
  python3 -m json.tool "$OPENCODE_CFG" >/dev/null && echo "Wrote $OPENCODE_CFG (JSON OK)"
fi

# 5. Hype skill for coding agents ----------------------------------------------------
say "Hype agent skill"
"$HOME/.local/bin/hype" skill install || echo "hype skill install failed (non-fatal)"

# 6. Python environment for the PPTX converter -------------------------------------
# Arch blocks system-wide pip installs (PEP 668), so python-pptx goes in a venv.
say "PPTX converter environment ($VENV_DIR)"
if [ ! -x "$VENV_DIR/bin/python" ]; then
  python3 -m venv "$VENV_DIR"
fi
if "$VENV_DIR/bin/python" -c "import pptx" >/dev/null 2>&1; then
  echo "python-pptx already installed"
else
  "$VENV_DIR/bin/pip" install --quiet python-pptx \
    || echo "pip install failed. On Arch try: sudo pacman -S --needed base-devel libxml2 libxslt  (then re-run)"
fi

say "Done"
cat <<MSG
Generate a deck:
  python3 make_deck.py "10 slides on how Ollama works" ~/talks/ollama/presentation.md --pdf
Convert a Google Slides / PowerPoint export (AI restructures each slide):
  $VENV_DIR/bin/python pptx_to_hype.py ~/Downloads/talk.pptx ~/talks/talk/presentation.md --ai
  (preview one slide first: add --only 3 ; debug the layout: --dump --only 3)
Edit with an agent (Hype on one side, opencode on the other):
  cd ~/talks/ollama && hype open presentation.md & opencode
  (in opencode: /models, then pick the local $VARIANT model)
MSG
