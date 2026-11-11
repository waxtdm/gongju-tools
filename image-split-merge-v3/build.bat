@echo off
setlocal
cd /d %~dp0
set CSC=%SystemRoot%\Microsoft.NET\Framework\v4.0.30319\csc.exe
if not exist "%CSC%" set CSC=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist "%CSC%" (
  echo [ERROR] csc.exe not found. Please install .NET Framework 4.x
  echo.
  pause
  exit /b 1
)
echo Building ImageSplitMergeTool.exe ...
"%CSC%" /nologo /target:winexe /out:ImageSplitMergeTool.exe ImageTool.cs
if errorlevel 1 (
  echo.
  echo [ERROR] Build failed. See messages above.
  echo.
  pause
  exit /b 1
)
echo.
echo [OK] Build succeeded: ImageSplitMergeTool.exe
echo.
pause
