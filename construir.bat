@echo off
rem Genera dist\PPTenVivo.exe (un solo archivo para copiar a la computadora del PowerPoint)
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm --onefile --noconsole --name PPTenVivo --add-data "web;web" --collect-submodules uvicorn --hidden-import win32timezone ppt_en_vivo.py
