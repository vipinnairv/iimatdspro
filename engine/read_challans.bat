@echo off
rem TDS Desk challan reader. Drop the challan receipt PDFs and the month's TDS working
rem onto this launcher, or run it from a command window with the file names after it.
rem Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved.
setlocal
if "%~1"=="" (
  echo Drop the challan PDFs and the TDS working .xlsx onto this file,
  echo or run:  read_challans.bat CHALLAN.pdf [CHALLAN.pdf ...] TDS_Working.xlsx
  pause
  exit /b 1
)
python "%~dp0read_challans.py" %* --out "%~dp0challan_details.xlsx" --text "%~dp0challan_details.md"
pause
