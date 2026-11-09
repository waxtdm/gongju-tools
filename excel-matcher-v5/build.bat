@echo off
setlocal
cd /d "%~dp0"
title Build ExcelMatcher
echo ============================================
echo   Excel Matcher - build EXE (V5)
echo ============================================
echo.
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY where python >nul 2>nul && set "PY=python"
if not defined PY (
  echo [ERROR] Python not found.
  echo Install Python 3.10+ from https://www.python.org and tick
  echo "Add python.exe to PATH" during setup, then run this file again.
  echo.
  pause
  exit /b 1
)
echo Using Python: %PY%
echo Download source: Tsinghua mirror (fast in China)
set "PIP_INDEX_URL=https://pypi.tuna.tsinghua.edu.cn/simple"
set "PIP_DEFAULT_TIMEOUT=60"
set "PIP_DISABLE_PIP_VERSION_CHECK=1"
echo.
set "FAILED="
echo Step 1/3: installing dependencies, watch the progress below ...
%PY% -m pip install -r requirements.txt
if errorlevel 1 set "FAILED=pip install failed"
if not defined FAILED (
  echo.
  echo Step 2/3: building EXE, about 1 minute ...
  if exist dist rmdir /s /q dist
  if exist build_tmp rmdir /s /q build_tmp
  %PY% -m PyInstaller --onefile --windowed --name ExcelMatcher --distpath dist --workpath build_tmp --specpath . src\app.py
  if errorlevel 1 set "FAILED=PyInstaller failed"
)
if not defined FAILED (
  echo.
  echo Step 3/3: DONE.
  echo EXE is here: %cd%\dist\ExcelMatcher.exe
  echo You can rename ExcelMatcher.exe to any name you like.
) else (
  echo.
  echo [FAILED] %FAILED%. Take a screenshot of this window and send it to me.
)
echo.
pause
endlocal
