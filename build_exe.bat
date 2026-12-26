@echo off
rem Builds RDB_Log_Tool.exe (one file, no Python needed on the target PC) from rdb2csv_gui.pyw + rdb2csv.py + viewer.py.
rem Needs Python 3 on THIS PC; PyInstaller goes into a private venv next to this file (.venv_build, not committed).
rem help.html is made by make_help.py (run it again after a change in the window; it needs Pillow and Microsoft Edge).
rem tag_names.tsv is NOT packed: the program reads it from its own folder (or the file chosen in Settings).
cd /d "%~dp0"
if not exist .venv_build\Scripts\python.exe python -m venv .venv_build
.venv_build\Scripts\python.exe -m pip install -q pyinstaller
.venv_build\Scripts\python.exe -m PyInstaller --noconfirm --onefile --windowed --name RDB_Log_Tool ^
  --icon "%~dp0rdb2csv.ico" --add-data "%~dp0rdb2csv.ico;." --add-data "%~dp0viewer_template.html;." ^
  --add-data "%~dp0vendor;vendor" --add-data "%~dp0help.html;." ^
  --workpath "%TEMP%\rdb_log_tool_pyi" --specpath "%TEMP%\rdb_log_tool_pyi" --distpath "%~dp0." rdb2csv_gui.pyw
pause
