#!/bin/sh
# Builds dist/fb2converter and a launcher entry. Run on Linux or WSL, in the project folder.
set -e
python3 -m venv .venv
PY=.venv/bin/python
$PY -m pip install --upgrade pip
$PY -m pip install -r requirements.txt pyinstaller
$PY make_icon.py
$PY make_logo.py
# Parts of Python and of the libraries that the program never uses are left out (see build_exe.bat).
EXCLUDE=""
for m in numpy PIL._avif ssl _ssl yaml lxml.objectify pygments _hashlib doctest pdb pydoc pydoc_data unittest asyncio multiprocessing concurrent charset_normalizer lxml.html.diff lxml.html._difflib lxml.html._diffcommand lxml.sax lxml.builder lxml.html.builder lxml.isoschematron lxml.doctestcompare lxml.usedoctest lxml.html.usedoctest lxml.html.formfill lxml.html.html5parser lxml.html.soupparser lxml.html.ElementSoup lxml.html.clean lxml.cssselect; do
    EXCLUDE="$EXCLUDE --exclude-module $m"
done
$PY -m PyInstaller --noconfirm --clean --onefile --windowed --name fb2converter \
    --add-data "icon.png:." --add-data "ism_logo.png:." --add-data "README.md:." --add-data "README.ru.md:." \
    --collect-data docx --hidden-import _rl_accel $EXCLUDE fb2_gui.py
cp icon.png dist/fb2converter.png
cat > dist/fb2converter.desktop <<EOF
[Desktop Entry]
Type=Application
Name=FB2 Converter
Comment=Convert books between FB2, EPUB, Kindle, DOCX, RTF, PDF, TXT, HTML and Markdown
Exec="$PWD/dist/fb2converter"
Icon=$PWD/dist/fb2converter.png
Terminal=false
Categories=Office;
EOF
echo "Built dist/fb2converter"
