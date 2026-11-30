@echo off
setlocal EnableExtensions
pushd "%~dp0" || exit /b 1
if not exist ".venv\Scripts\python.exe" (
    echo Installare prima le dipendenze seguendo README.md.
    popd
    exit /b 2
)
".venv\Scripts\python.exe" -B -X utf8 "app\statuti.py" %*
set "codice=%ERRORLEVEL%"
popd
exit /b %codice%
