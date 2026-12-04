#!/usr/bin/env bash
# ClanOps installer/updater (Linux/macOS helper).
# Windows users: prefer scripts/install.ps1 (it can also import modules into
# the workbook automatically). This script downloads the latest release
# workbook, injects config.env into the .bas modules, and sets up the bot venv.
set -euo pipefail
ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
CONFIG="${1:-$ROOT/config.env}"
REPO="${REPO:-ElsaCounteragent/clan-ops-analytics-tool}"
INSTALL_DIR="${INSTALL_DIR:-$ROOT/clanops-install}"

step() { printf '\n\033[36m==> %s\033[0m\n' "$*"; }

command -v python3 >/dev/null || { echo "python3 required"; exit 1; }

if [[ ! -f "$CONFIG" ]]; then
  cp "$ROOT/config.example.env" "$CONFIG"
  echo "Copied template to $CONFIG - fill it in, then re-run."; exit 1
fi

mkdir -p "$INSTALL_DIR"

step "Downloading latest workbook from $REPO releases"
URL=$(curl -fsSL "https://api.github.com/repos/$REPO/releases/latest" \
      | python3 -c 'import sys,json;a=[x for x in json.load(sys.stdin)["assets"] if x["name"].lower().endswith((".xlsm",".xlsx"))];print(a[0]["browser_download_url"] if a else "")')
if [[ -n "$URL" ]]; then
  curl -fL -o "$INSTALL_DIR/$(basename "$URL")" "$URL"
else
  echo "No workbook asset found in latest release; place your .xlsm into $INSTALL_DIR manually."
fi

step "Injecting config into VBA modules"
rm -rf "$INSTALL_DIR/vba" && mkdir -p "$INSTALL_DIR/vba"
cp "$ROOT"/vba/*.bas "$INSTALL_DIR/vba/"
python3 "$ROOT/scripts/inject_config.py" --config "$CONFIG" --vba-dir "$INSTALL_DIR/vba" --bot-dir "$INSTALL_DIR/bot"

step "Setting up Discord verification bot"
cp "$ROOT/bot/verify_bot.py" "$ROOT/bot/requirements.txt" "$INSTALL_DIR/bot/"
python3 -m venv "$INSTALL_DIR/bot/.venv"
"$INSTALL_DIR/bot/.venv/bin/pip" install -q -r "$INSTALL_DIR/bot/requirements.txt"

step "Done"
cat <<DONE
Install folder : $INSTALL_DIR
Configured VBA : $INSTALL_DIR/vba   (import into the workbook on a Windows machine:
                                     Alt+F11 -> File -> Import File)
Bot            : $INSTALL_DIR/bot  (source .venv/bin/activate && python verify_bot.py)
Re-run this script after every release to update everything at once.
DONE
