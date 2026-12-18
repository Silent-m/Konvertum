#!/bin/sh
# Builds dist/fb2converter and a launcher entry. Run on Linux or WSL, in the project folder.
set -e
python3 -m venv .venv
PY=.venv/bin/python
$PY -m pip install --upgrade pip
$PY -m pip install -r requirements.txt pyinstaller
$PY make_icon.py
$PY make_logo.py
$PY -m PyInstaller --noconfirm --clean --onefile --windowed --name fb2converter \
    --add-data "icon.png:." --add-data "ism_logo.png:." --add-data "README.md:." --add-data "README.ru.md:." \
    --collect-data docx --exclude-module numpy --exclude-module PIL._avif --exclude-module ssl --exclude-module _ssl --exclude-module yaml --exclude-module lxml.objectify fb2_gui.py
cp icon.png dist/fb2converter.png
cat > dist/fb2converter.desktop <<EOF
[Desktop Entry]
Type=Application
Name=FB2 Converter
Comment=Convert FB2, EPUB and Kindle books to DOCX, RTF, PDF, EPUB, TXT, HTML or Markdown, and Word files to FB2
Exec="$PWD/dist/fb2converter"
Icon=$PWD/dist/fb2converter.png
Terminal=false
Categories=Office;
EOF
echo "Built dist/fb2converter"
