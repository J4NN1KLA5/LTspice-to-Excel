@echo off
rem Baut LTspice-to-Excel.exe mit dem C#-Compiler, der in Windows (.NET Framework 4.8) enthalten ist.
setlocal
cd /d "%~dp0"
set FW=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319
if not exist "%FW%\csc.exe" set FW=%WINDIR%\Microsoft.NET\Framework\v4.0.30319
if not exist app.ico powershell -NoProfile -ExecutionPolicy Bypass -File icon-erzeugen.ps1
"%FW%\csc.exe" /nologo /target:winexe /optimize+ /platform:anycpu /codepage:65001 ^
  /out:"..\LTspice-to-Excel.exe" ^
  /win32icon:app.ico /win32manifest:app.manifest ^
  /resource:MainWindow.xaml,MainWindow.xaml /resource:app.ico,app.ico ^
  /r:"%FW%\WPF\PresentationFramework.dll" /r:"%FW%\WPF\PresentationCore.dll" /r:"%FW%\WPF\WindowsBase.dll" ^
  /r:"%FW%\System.Xaml.dll" /r:Microsoft.CSharp.dll /r:System.Core.dll ^
  LTspiceToExcel.cs
if errorlevel 1 (echo. & echo Fehler beim Bauen. & exit /b 1)
echo Fertig: ..\LTspice-to-Excel.exe
