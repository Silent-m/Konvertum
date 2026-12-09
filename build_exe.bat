@echo off
rem Builds dist\FB2Converter.exe. Run on Windows, in the project folder.
python -m pip install -r requirements.txt pyinstaller pillow || exit /b 1
python make_icon.py || exit /b 1
python -m PyInstaller --noconfirm --clean --onefile --windowed --name FB2Converter --icon icon.ico --add-data "icon.ico;." --collect-data docx fb2_gui.py || exit /b 1
echo Built dist\FB2Converter.exe
