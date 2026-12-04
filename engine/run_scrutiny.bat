@echo off
rem TDS Desk scrutiny engine. Drag the files onto this launcher, or run it from a
rem command window with the file names after it.
rem Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved.
setlocal
if "%~1"=="" (
  echo Drag the TDS working, master, return and GL files onto this file,
  echo or run:  run_scrutiny.bat FILE [FILE ...]
  pause
  exit /b 1
)
python "%~dp0scrutinize.py" %* --out "%~dp0scrutiny_report.xlsx" --text "%~dp0scrutiny_report.md"
pause
