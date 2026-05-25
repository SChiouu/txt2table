@echo off
setlocal
set "PYTHON=D:\Projects\.venv\Scripts\python.exe"
if exist "%PYTHON%" (
  "%PYTHON%" "%~dp0txt2excel_gui.py"
) else (
  py "%~dp0txt2excel_gui.py"
)
