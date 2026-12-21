@echo off
chcp 65001 >nul
rem 用 Windows 內建的 .NET Framework 編譯 SG Book填表工具.exe (不需要安裝任何東西)
set CSC=%windir%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist "%CSC%" set CSC=%windir%\Microsoft.NET\Framework\v4.0.30319\csc.exe
"%CSC%" /nologo /target:winexe /codepage:65001 /optimize+ /win32icon:app.ico /win32manifest:app.manifest /resource:app.ico,app.ico /out:"SG Book填表工具.exe" /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll /r:System.Xml.dll /r:System.Xml.Linq.dll *.cs
if errorlevel 1 (
  echo.
  echo Build FAILED.
) else (
  echo.
  echo Done: SG Book填表工具.exe
)
pause
