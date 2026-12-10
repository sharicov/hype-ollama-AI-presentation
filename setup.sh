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
set -euo pipefail

BASE_MODEL="${BASE_MODEL:-qwen4:35b-a3b-q4_K_M}"
VARIANT="${VARIANT:-qwen4-16k}"
CTX="${CTX:-16384}"
HYPE_DIR="${HYPE_DIR:-$HOME/hype}"
THEMES_DIR="${THEMES_DIR:-$HOME/.local/share/100-themes}"
OPENCODE_CFG="$HOME/.config/opencode/opencode.json"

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
case ":$PATH:" in
  *":$HOME/.local/bin:"*) ;;
  *) echo "NOTE: add ~/.local/bin to PATH (fish: fish_add_path ~/.local/bin)" ;;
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

say "Done"
cat <<MSG
Generate a deck:
  python3 make_deck.py "10 slides on how Ollama works" ~/talks/ollama/presentation.md --pdf
Edit with an agent (Hype on one side, opencode on the other):
  cd ~/talks/ollama && hype open presentation.md & opencode
  (in opencode: /models, then pick the local $VARIANT model)
MSG
