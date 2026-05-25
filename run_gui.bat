@echo off
setlocal
set "PYTHON=C:\Users\SChio\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
if exist "%PYTHON%" (
  "%PYTHON%" "%~dp0txt2excel_gui.py"
) else (
  py "%~dp0txt2excel_gui.py"
)
