#!/bin/sh
# Builds dist/Konvertum and a launcher entry. Run on Linux or WSL, in the project folder.
set -e
# Another Python can be chosen, for example a newer one made to run on older Linux too:
#   PYTHON=/path/to/python3.12 sh build_linux.sh
# (if that Python keeps its Tcl/Tk libraries in its own lib folder, also set LD_LIBRARY_PATH to that folder)
"${PYTHON:-python3}" -m venv .venv
PY=.venv/bin/python
$PY -m pip install --upgrade pip
$PY -m pip install -r requirements.txt "pyinstaller==6.22.3"
$PY make_icon.py
$PY make_logo.py
# Parts of Python and of the libraries that the program never uses are left out (see build_exe.bat).
EXCLUDE=""
for m in numpy PIL._avif ssl _ssl yaml lxml.objectify pygments _hashlib doctest pdb pydoc pydoc_data unittest asyncio multiprocessing concurrent charset_normalizer lxml.html.diff lxml.html._difflib lxml.html._diffcommand lxml.sax lxml.builder lxml.html.builder lxml.isoschematron lxml.doctestcompare lxml.usedoctest lxml.html.usedoctest lxml.html.formfill lxml.html.html5parser lxml.html.soupparser lxml.html.ElementSoup lxml.html.clean lxml.cssselect PIL.AvifImagePlugin PIL.BlpImagePlugin PIL.BufrStubImagePlugin PIL.CurImagePlugin PIL.DcxImagePlugin PIL.DdsImagePlugin PIL.EpsImagePlugin PIL.FitsImagePlugin PIL.FliImagePlugin PIL.FpxImagePlugin PIL.FtexImagePlugin PIL.GbrImagePlugin PIL.GribStubImagePlugin PIL.Hdf5StubImagePlugin PIL.IcnsImagePlugin PIL.ImImagePlugin PIL.ImtImagePlugin PIL.IptcImagePlugin PIL.Jpeg2KImagePlugin PIL.McIdasImagePlugin PIL.MicImagePlugin PIL.MpegImagePlugin PIL.MspImagePlugin PIL.PalmImagePlugin PIL.PcdImagePlugin PIL.PcxImagePlugin PIL.PdfImagePlugin PIL.PdfParser PIL.PixarImagePlugin PIL.PpmImagePlugin PIL.PsdImagePlugin PIL.QoiImagePlugin PIL.SgiImagePlugin PIL.SpiderImagePlugin PIL.SunImagePlugin PIL.TgaImagePlugin PIL.WmfImagePlugin PIL.XVThumbImagePlugin PIL.XbmImagePlugin PIL.XpmImagePlugin PIL.ImageQt PIL.ImageShow PIL.ImageWin PIL.ImageTk PIL.ImageFont reportlab.graphics reportlab.lib.randomtext reportlab.lib.corp reportlab.pdfbase.acroform reportlab.lib.pdfencrypt tarfile ftplib; do
    EXCLUDE="$EXCLUDE --exclude-module $m"
done
$PY -m PyInstaller --noconfirm --clean --onefile --windowed --strip --name Konvertum \
    --add-data "icon.png:." --add-data "ism_logo.png:." --add-data "ism_logo_santa.png:." --add-data "README.md:." --add-data "README.ru.md:." \
    --collect-data docx --hidden-import _rl_accel --copy-metadata pypdfium2 $EXCLUDE fb2_gui.py
cp icon.png dist/Konvertum.png
cat > dist/Konvertum.desktop <<EOF
[Desktop Entry]
Type=Application
Name=Konvertum
Comment=Convert books between FB2, EPUB, Kobo, Kindle, DOCX, ODT, RTF, PDF, TXT, HTML and Markdown
Exec="$PWD/dist/Konvertum"
Icon=$PWD/dist/Konvertum.png
Terminal=false
Categories=Office;
EOF
echo "Built dist/Konvertum"
