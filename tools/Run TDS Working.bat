@echo off
REM Drag the FCRA and Non FCRA GL dump files together onto this file.
REM The TDS Working is created in the same folder as the GL dumps.
cd /d "%~dp1"
python "%~dp0make_tds_working.py" %1 %2 --master "%~dp0TDS_Master.xlsx"
echo.
pause
