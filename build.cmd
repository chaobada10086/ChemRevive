@echo off
cd /d "%~dp0"
python -m venv .venv || exit /b 1
.venv\Scripts\python -m pip install -r requirements.txt || exit /b 1
.venv\Scripts\python selftest.py || exit /b 1
.venv\Scripts\python -m PyInstaller --noconfirm --onefile --windowed --name ChemRevive-1.2.1 --hidden-import win32com.server.policy --hidden-import win32com.server.util --hidden-import win32com.server.dispatcher --icon logo.ico --add-data "pycdxml/cdxml_converter/*.yml:pycdxml/cdxml_converter" --add-data "pycdxml/LICENSE.txt:pycdxml" app.py





