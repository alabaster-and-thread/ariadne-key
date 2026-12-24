@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title Alabaster ^& Thread Software - Ariadne Key v1.0 Portable Builder
echo Starting Ariadne Key v1.0 builder...
echo Progress will appear continuously below and be copied to the build log.
echo Press Ctrl+C once to request cancellation.
echo.
py -3.14 -I -u Builder\Build_Ariadne_Key_Portable_v1_0.py
set "RC=%ERRORLEVEL%"
echo.
if "%RC%"=="0" (echo BUILD COMPLETED SUCCESSFULLY.) else (echo BUILD FAILED OR STOPPED. Exit code: %RC%)
echo Log: %~dp0Logs\Build_Ariadne_Key_Portable_v1_0_Latest.txt
pause
exit /b %RC%
