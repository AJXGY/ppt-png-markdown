@echo off
setlocal

set ICON_ARG=
if exist icon.ico set ICON_ARG=--icon icon.ico

python -m PyInstaller --noconfirm --windowed --onefile --name ppt_to_markdown %ICON_ARG% main.py

endlocal
