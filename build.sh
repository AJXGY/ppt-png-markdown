#!/usr/bin/env bash
set -euo pipefail

ICON_ARG=()
if [[ "$(uname)" == "Darwin" && -f "icon.icns" ]]; then
  ICON_ARG=(--icon icon.icns)
elif [[ -f "icon.ico" ]]; then
  ICON_ARG=(--icon icon.ico)
fi

if [[ "$(uname)" == "Darwin" ]]; then
  MODE_ARG="--onedir"
else
  MODE_ARG="--onefile"
fi

python -m PyInstaller --noconfirm --windowed "$MODE_ARG" --name ppt_to_markdown "${ICON_ARG[@]}" main.py
