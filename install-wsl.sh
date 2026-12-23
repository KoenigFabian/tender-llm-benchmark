#!/usr/bin/env bash
# System tools for Ubuntu on WSL (or any Debian/Ubuntu Linux).
# Python packages are not listed here: each script declares them and `uv run` installs them.
set -euo pipefail

sudo apt-get update
sudo apt-get install -y curl tesseract-ocr tesseract-ocr-deu         # OCR for scanned PDFs (step 1)
curl -LsSf https://astral.sh/uv/install.sh | sh                      # runs the scripts and their Python packages
curl -fsSL https://platform.claude.com/install/ant.sh | sh           # Claude CLI, for `ant auth login` (optional with an API key)

echo "Done. Open a new terminal so that uv and ant are on the PATH."
