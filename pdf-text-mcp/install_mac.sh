#!/bin/bash
# pdf-text for Claude Desktop - Mac installer. Run in Terminal:  bash install_mac.sh
set -e
SRC="$(cd "$(dirname "$0")" && pwd)"
DEST="$HOME/Library/Application Support/pdf-text-mcp"
mkdir -p "$DEST"

if ! command -v brew >/dev/null; then
  echo "Homebrew is required: install it from brew.sh and run again."; exit 1
fi
echo ">> 1/4 Installing Poppler, Tesseract and Hebrew language data"
brew install poppler tesseract tesseract-lang python@3.12 || true

PY="$(brew --prefix)/bin/python3.12"
[ -x "$PY" ] || PY="$(command -v python3)"
echo ">> 2/4 Installing the MCP library"
"$PY" -m pip install --user --upgrade --quiet --break-system-packages "mcp>=1.2" 2>/dev/null \
  || "$PY" -m pip install --user --upgrade --quiet "mcp>=1.2"

echo ">> 3/4 Copying program"
cp "$SRC/pdf_text_server.py" "$SRC/batch_convert.py" "$DEST/"

echo ">> 4/4 Connecting to Claude Desktop"
CFG="$HOME/Library/Application Support/Claude/claude_desktop_config.json"
mkdir -p "$(dirname "$CFG")"
[ -f "$CFG" ] && cp "$CFG" "$CFG.backup-$(date +%Y%m%d-%H%M%S)"
"$PY" - "$CFG" "$PY" "$DEST" "$(brew --prefix)/bin" <<'PYEOF'
import json, os, sys
cfg, py, dest, binp = sys.argv[1:5]
data = {}
if os.path.exists(cfg) and open(cfg, encoding="utf-8").read().strip():
    data = json.load(open(cfg, encoding="utf-8"))
data.setdefault("mcpServers", {})["pdf-text"] = {
    "command": py,
    "args": [os.path.join(dest, "pdf_text_server.py")],
    "env": {"POPPLER_PATH": binp, "TESSERACT_CMD": os.path.join(binp, "tesseract"),
            "PDF_TEXT_CACHE": os.path.expanduser("~/.pdf_text_cache"), "PYTHONUTF8": "1"},
}
json.dump(data, open(cfg, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print("Updated:", cfg)
PYEOF
echo "Done. Quit Claude Desktop completely (Cmd+Q) and open it again."
