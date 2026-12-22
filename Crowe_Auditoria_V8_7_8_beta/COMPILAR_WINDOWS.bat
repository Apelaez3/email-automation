@echo off
cd /d "%~dp0"
if exist .buildvenv\Scripts\python.exe goto deps
if exist .venv\Scripts\python.exe (
 .venv\Scripts\python.exe -m venv .buildvenv
) else (
 python -m venv .buildvenv
)
if errorlevel 1 goto fail
:deps
.buildvenv\Scripts\python -c "import tkinter; tkinter.Tcl()" || goto tkinter_fail
.buildvenv\Scripts\python -m pip install -r requirements.txt pyinstaller || goto fail
.buildvenv\Scripts\python -m PyInstaller --noconfirm --onefile --windowed --name CroweAuditoria --add-data "plantillas;plantillas" --add-data "static;static" --add-data "templates;templates" --add-data "Base de datos confirmaciones.xlsx;." --add-data "VERSION;." --add-data "survey_templates.json;." --hidden-import win32com.client --hidden-import pythoncom --hidden-import pywintypes --hidden-import win32timezone --collect-submodules dns launcher_exe.py || goto fail
echo Ejecutable en dist\CroweAuditoria.exe
pause

exit /b 0
:tkinter_fail
echo Python necesita Tcl/Tk para incluir el asistente de primer inicio.
:fail
echo Error de compilacion. Revise el mensaje anterior.
pause
exit /b 1
