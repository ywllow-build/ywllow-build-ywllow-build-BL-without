@echo off
REM ------------------------------------------------------------------
REM  Builds BulkFileGenerator.exe (Windows). Run this from the folder
REM  that contains BulkFileGenerator.py, bulk_engine.py, patterns.py,
REM  xls_support.py, txt_support.py, csv_support.py, ui.html,
REM  make_bundle.py and config.json. Needs Python 3.9+ on PATH.
REM
REM  The project list (config.json) and the page (ui.html) are packed
REM  INSIDE the .exe, so people using it see no code or settings files.
REM  To change the projects: edit config.json here and run this again.
REM ------------------------------------------------------------------
cd /d "%~dp0"

set MISSING=
for %%F in (BulkFileGenerator.py bulk_engine.py patterns.py xls_support.py txt_support.py csv_support.py replace_support.py make_bundle.py config.json ui.html app.ico requirements.txt) do (
  if not exist "%%F" set MISSING=1& echo Missing in this folder: %%F
)
if defined MISSING (
  echo.
  echo Put build_exe.bat in the same folder as all the files from the zip
  echo ^(the excel-bulk-generator folder^) and run it again.
  goto :fail
)

echo Installing build requirements...
python -m pip install --upgrade -r requirements.txt pyinstaller || goto :fail

echo Packing the project list and the page into the app...
python make_bundle.py || goto :fail

echo Building the .exe...
python -m PyInstaller --noconfirm --clean --onefile ^
  --name BulkFileGenerator ^
  --noconsole --icon app.ico ^
  --paths "%~dp0." ^
  --hidden-import bulk_engine --hidden-import patterns --hidden-import xls_support ^
  --hidden-import txt_support --hidden-import csv_support --hidden-import replace_support ^
  --hidden-import _bundled --hidden-import clr ^
  --collect-all webview --collect-all pythonnet --collect-all clr_loader ^
  BulkFileGenerator.py || goto :fail
del /q _bundled.py 2>nul
if exist dist\config.json del /q dist\config.json

echo.
echo Done! Your app is at:  %~dp0dist\BulkFileGenerator.exe
echo Share only the .exe. It opens in its own window and creates the Projects\ folder next to itself.
pause
exit /b 0

:fail
del /q _bundled.py 2>nul
echo.
echo Build failed - see the messages above.
pause
exit /b 1
