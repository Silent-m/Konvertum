@echo off
rem Builds dist\Konvertum.exe. Run on Windows, in the project folder.
python -m pip install -r requirements.txt "pyinstaller==6.22.3" || exit /b 1
python make_icon.py || exit /b 1
python make_logo.py || exit /b 1
rem Parts of Python and of the libraries that the program never uses are left out:
rem the older list (numpy and others), Pygments (code colouring, pulled in by Markdown when installed),
rem OpenSSL (_hashlib: Python then uses its own built-in MD5 and SHA), test and debugging tools,
rem asyncio and multiprocessing, and unused lxml parts, picture kinds that the program does not open (all but those
rem in PICTURE_KINDS of fb2_to_docx.py), and the drawings and forms of ReportLab. _rl_accel is ReportLab's speed-up, which
rem PyInstaller cannot find by itself.
set EXCLUDE=--exclude-module numpy --exclude-module PIL._avif --exclude-module ssl --exclude-module _ssl --exclude-module yaml --exclude-module lxml.objectify
set EXCLUDE=%EXCLUDE% --exclude-module pygments --exclude-module _hashlib
set EXCLUDE=%EXCLUDE% --exclude-module doctest --exclude-module pdb --exclude-module pydoc --exclude-module pydoc_data --exclude-module unittest --exclude-module asyncio --exclude-module multiprocessing --exclude-module concurrent --exclude-module charset_normalizer
set EXCLUDE=%EXCLUDE% --exclude-module lxml.html.diff --exclude-module lxml.html._difflib --exclude-module lxml.html._diffcommand --exclude-module lxml.sax --exclude-module lxml.builder --exclude-module lxml.html.builder --exclude-module lxml.isoschematron --exclude-module lxml.doctestcompare
set EXCLUDE=%EXCLUDE% --exclude-module lxml.usedoctest --exclude-module lxml.html.usedoctest --exclude-module lxml.html.formfill --exclude-module lxml.html.html5parser --exclude-module lxml.html.soupparser --exclude-module lxml.html.ElementSoup --exclude-module lxml.html.clean --exclude-module lxml.cssselect
set EXCLUDE=%EXCLUDE% --exclude-module PIL.AvifImagePlugin --exclude-module PIL.BlpImagePlugin --exclude-module PIL.BufrStubImagePlugin --exclude-module PIL.CurImagePlugin --exclude-module PIL.DcxImagePlugin --exclude-module PIL.DdsImagePlugin --exclude-module PIL.EpsImagePlugin --exclude-module PIL.FitsImagePlugin --exclude-module PIL.FliImagePlugin --exclude-module PIL.FpxImagePlugin --exclude-module PIL.FtexImagePlugin
set EXCLUDE=%EXCLUDE% --exclude-module PIL.GbrImagePlugin --exclude-module PIL.GribStubImagePlugin --exclude-module PIL.Hdf5StubImagePlugin --exclude-module PIL.IcnsImagePlugin --exclude-module PIL.ImImagePlugin --exclude-module PIL.ImtImagePlugin --exclude-module PIL.IptcImagePlugin --exclude-module PIL.Jpeg2KImagePlugin --exclude-module PIL.McIdasImagePlugin --exclude-module PIL.MicImagePlugin --exclude-module PIL.MpegImagePlugin
set EXCLUDE=%EXCLUDE% --exclude-module PIL.MspImagePlugin --exclude-module PIL.PalmImagePlugin --exclude-module PIL.PcdImagePlugin --exclude-module PIL.PcxImagePlugin --exclude-module PIL.PdfImagePlugin --exclude-module PIL.PdfParser --exclude-module PIL.PixarImagePlugin --exclude-module PIL.PpmImagePlugin --exclude-module PIL.PsdImagePlugin --exclude-module PIL.QoiImagePlugin --exclude-module PIL.SgiImagePlugin
set EXCLUDE=%EXCLUDE% --exclude-module PIL.SpiderImagePlugin --exclude-module PIL.SunImagePlugin --exclude-module PIL.TgaImagePlugin --exclude-module PIL.WmfImagePlugin --exclude-module PIL.XVThumbImagePlugin --exclude-module PIL.XbmImagePlugin --exclude-module PIL.XpmImagePlugin --exclude-module PIL.ImageQt --exclude-module PIL.ImageShow --exclude-module PIL.ImageWin --exclude-module PIL.ImageTk
set EXCLUDE=%EXCLUDE% --exclude-module PIL.ImageFont --exclude-module reportlab.graphics --exclude-module reportlab.lib.randomtext --exclude-module reportlab.lib.corp --exclude-module reportlab.pdfbase.acroform --exclude-module reportlab.lib.pdfencrypt --exclude-module tarfile --exclude-module ftplib
python -m PyInstaller --noconfirm --clean --onefile --noupx --windowed --name Konvertum --icon icon.ico --add-data "icon.ico;." --add-data "ism_logo.png;." --add-data "ism_logo_santa.png;." --add-data "README.md;." --add-data "README.ru.md;." --collect-data docx --hidden-import _rl_accel --copy-metadata pypdfium2 %EXCLUDE% fb2_gui.py || exit /b 1
echo Built dist\Konvertum.exe
