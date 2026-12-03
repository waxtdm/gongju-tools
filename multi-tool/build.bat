@echo off
setlocal
cd /d %~dp0
set LOG=build.log
echo Build started %DATE% %TIME% > "%LOG%"
set CSC=%SystemRoot%\Microsoft.NET\Framework\v4.0.30319\csc.exe
if not exist "%CSC%" set CSC=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist "%CSC%" (
  echo [ERROR] csc.exe not found. Please install .NET Framework 4.x >> "%LOG%"
  echo [ERROR] csc.exe not found. Please install .NET Framework 4.x
  echo.
  pause
  exit /b 1
)
for %%D in (NPOI.dll NPOI.OOXML.dll NPOI.OpenXml4Net.dll NPOI.OpenXmlFormats.dll ICSharpCode.SharpZipLib.dll BouncyCastle.Crypto.dll Oracle.ManagedDataAccess.dll) do (
  if not exist "lib\%%D" (
    echo [ERROR] Missing lib\%%D >> "%LOG%"
    echo [ERROR] Missing lib\%%D - NPOI dlls must sit in the lib folder.
    echo.
    pause
    exit /b 1
  )
)
if not exist "res\DbExportScript.py" (
  echo [ERROR] Missing res\DbExportScript.py >> "%LOG%"
  echo [ERROR] Missing res\DbExportScript.py - embedded PY script for the export tab.
  echo.
  pause
  exit /b 1
)
echo Building MultiTool.exe ...
"%CSC%" /nologo /target:winexe /out:MultiTool.exe src\MainForm.cs src\ExcelMatcher.cs src\ImagePages.cs src\Splitter.cs src\FileFinder.cs src\DbExportPage.cs src\DbExportDirectPage.cs src\DirectOracleExport.cs src\Updater.cs src\UpdatePromptForm.cs /reference:System.Windows.Forms.dll /reference:System.Drawing.dll /reference:System.Xml.dll /reference:System.Security.dll /reference:System.Data.dll /reference:lib\NPOI.dll /reference:lib\NPOI.OOXML.dll /reference:lib\NPOI.OpenXml4Net.dll /reference:lib\NPOI.OpenXmlFormats.dll /reference:lib\ICSharpCode.SharpZipLib.dll /reference:lib\BouncyCastle.Crypto.dll /reference:lib\Oracle.ManagedDataAccess.dll /resource:lib\NPOI.dll,NPOI.dll /resource:lib\NPOI.OOXML.dll,NPOI.OOXML.dll /resource:lib\NPOI.OpenXml4Net.dll,NPOI.OpenXml4Net.dll /resource:lib\NPOI.OpenXmlFormats.dll,NPOI.OpenXmlFormats.dll /resource:lib\ICSharpCode.SharpZipLib.dll,ICSharpCode.SharpZipLib.dll /resource:lib\BouncyCastle.Crypto.dll,BouncyCastle.Crypto.dll /resource:lib\Oracle.ManagedDataAccess.dll,Oracle.ManagedDataAccess.dll /resource:res\DbExportScript.py,DbExportScript.py >> "%LOG%" 2>&1
if errorlevel 1 (
  echo.
  echo [ERROR] Build failed. See build.log for details.
  echo.
  pause
  exit /b 1
)
echo.
echo [OK] Build succeeded: MultiTool.exe (single file, NPOI dlls embedded)
echo [OK] Build succeeded: MultiTool.exe >> "%LOG%"
echo.
pause
