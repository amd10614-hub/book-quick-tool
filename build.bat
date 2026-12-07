@echo off
chcp 65001 >nul
echo Building with the .NET Framework compiler built into Windows...
set CSC=%windir%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist "%CSC%" set CSC=%windir%\Microsoft.NET\Framework\v4.0.30319\csc.exe
"%CSC%" /nologo /target:winexe /out:Quick_book.exe /codepage:65001 /optimize+ /win32icon:icon.ico /win32manifest:app.manifest /r:System.Windows.Forms.dll /r:System.Drawing.dll QuickTools.cs
if errorlevel 1 (
  echo.
  echo Build FAILED. Please send the messages above to the developer.
) else (
  echo.
  echo Done: Quick_book.exe  (you may rename it to anything you like^)
)
pause
