@echo off
setlocal EnableExtensions DisableDelayedExpansion
pushd "%~dp0" || goto folder_error
set "python_check=import sys; sys.exit(sys.version_info < (3, 9))"

if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" -c "%python_check%" >nul 2>&1 && goto use_environment
)
py -3 -c "%python_check%" >nul 2>&1 && goto use_launcher
python -c "%python_check%" >nul 2>&1 && goto use_python

echo No se encontro Python 3.9 o posterior. Instale Python y vuelva a abrir INICIAR.bat.
set "exit_code=1"
goto finish

:use_environment
".venv\Scripts\python.exe" iniciar_windows.py
set "exit_code=%errorlevel%"
goto finish

:use_launcher
py -3 iniciar_windows.py
set "exit_code=%errorlevel%"
goto finish

:use_python
python iniciar_windows.py
set "exit_code=%errorlevel%"

:finish
popd
pause
exit /b %exit_code%

:folder_error
echo No se pudo abrir la carpeta de la aplicacion.
pause
exit /b 1
