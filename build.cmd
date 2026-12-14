@echo off
cd /d "%~dp0"
"%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:winexe /r:System.IO.Compression.dll /win32icon:BeGe.ico /out:BeGe.exe App.cs
exit /b %errorlevel%

