#!/usr/bin/env bash
# System tools for macOS (needs Homebrew: https://brew.sh).
# Python packages are not listed here: each script declares them and `uv run` installs them.
set -euo pipefail

brew install uv                        # runs the scripts and their Python packages
brew install tesseract tesseract-lang  # OCR for scanned PDFs (step 1)
brew install anthropics/tap/ant        # Claude CLI, for `ant auth login` (optional with an API key)
