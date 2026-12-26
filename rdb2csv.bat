@echo off
rem Drag .rdb files or a folder onto this file. The CSV files are written to a "csv" folder next to them.
chcp 65001 >nul
python "%~dp0rdb2csv.py" %*
pause
