@echo off
setlocal EnableExtensions DisableDelayedExpansion
rem Ariadne Key - checks the program files (Ariadne_Key_v1_0.exe and the Ariadne_Key_Internal folder) against
rem Ariadne_Key_Program_Files.sha256.txt, the list the builder made. Command Prompt only: each file's SHA-256 is
rem calculated with Windows' own certutil (-hashfile). Reads files only; changes and writes nothing. Works even
rem when Ariadne Key itself cannot start. About 15-30 seconds for a few hundred files; progress is in the title.
title Ariadne Key - Check Program Files
cd /d "%~dp0.."
set "LIST=Ariadne_Key_Support\Ariadne_Key_Program_Files.sha256.txt"
set "EMPTY=e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855"
set /a N=0, TOTAL=0, MISSING=0, CHANGED=0, UNREAD=0, BAD=0
set "RC=0"
echo Checking Ariadne Key's program files in:
echo %CD%
echo.
if exist "%LIST%" goto listfound
echo The list of program files is missing: %LIST%
echo Extract the program zip of this version again into this folder, or run its builder again. Your data is kept.
set "RC=2"
goto finish
:listfound
for /f "usebackq eol=# tokens=1* delims= " %%A in ("%LIST%") do set /a TOTAL+=1
for /f "usebackq eol=# tokens=1* delims= " %%A in ("%LIST%") do call :one "%%A" "%%B"
echo Checked %N% of %TOTAL% program files.
if %UNREAD% GTR 0 echo %UNREAD% file(s) could not be checked because they were in use. Try again later.
if %BAD% GTR 0 echo %BAD% line(s) of the list could not be read.
echo.
set /a PROBLEMS=MISSING+CHANGED
if %PROBLEMS% GTR 0 goto repair
echo All program files match this build.
goto finish
:repair
echo %MISSING% missing, %CHANGED% changed (listed above).
echo.
echo How to repair:
echo 1. If your antivirus removed a file, restore it. In Windows Security: Virus and threat protection,
echo    Protection history, select the item, Actions, Restore. Other antivirus programs have a similar
echo    Quarantine list.
echo 2. Otherwise close Ariadne Key and put the program files back. Your data and settings are kept.
echo    If you downloaded the ready-made program: extract that zip again into this folder and choose
echo    Replace. If you built it: run Build_Ariadne_Key_Portable .bat again from the Setup folder.
echo Do not delete the portable folder: it holds your data.
set "RC=1"
:finish
title Ariadne Key - Check Program Files
echo.
pause
exit /b %RC%

rem ---- One line of the list: %1 = checksum, %2 = path inside the portable folder.
:one
set "WANT=%~1"
set "REL=%~2"
if "%REL%"=="" goto badline
if "%WANT:~63,1%"=="" goto badline
if not "%WANT:~64%"=="" goto badline
rem The list may only point inside the portable folder: no .., no drive letter, no leading backslash.
if not "%REL:..=%"=="%REL%" goto badline
if not "%REL::=%"=="%REL%" goto badline
if "%REL:~0,1%"=="\" goto badline
if "%REL:~0,1%"=="/" goto badline
set /a N+=1
title Ariadne Key - Checking program files %N% of %TOTAL%
if exist "%REL%" goto present
set /a MISSING+=1
echo MISSING: %CD%\%REL%
exit /b
:present
set "SIZE="
for %%F in ("%REL%") do set "SIZE=%%~zF"
rem certutil cannot hash an empty file on some Windows versions; an empty file has a known checksum.
if "%SIZE%"=="0" (set "GOT=%EMPTY%") else call :hash
if "%GOT%"=="" goto retry
goto compare
:retry
rem Busy (for example antivirus is scanning it): wait a second and try once more.
ping -n 2 127.0.0.1 >nul
call :hash
if not "%GOT%"=="" goto compare
set /a UNREAD+=1
echo COULD NOT BE CHECKED (in use): %CD%\%REL%
exit /b
:compare
if /i "%GOT%"=="%WANT%" exit /b
set /a CHANGED+=1
echo CHANGED: %CD%\%REL%
exit /b
:badline
set /a BAD+=1
exit /b

rem ---- Sets GOT to the file's SHA-256 (64 hex digits), or empty if certutil could not read it.
:hash
set "GOT="
for /f "skip=1 delims=" %%H in ('certutil -hashfile "%REL%" SHA256 2^>nul') do if not defined GOT set "GOT=%%H"
if not defined GOT exit /b
rem Older Windows versions print the checksum with spaces between the bytes.
set "GOT=%GOT: =%"
if "%GOT:~63,1%"=="" set "GOT="
if defined GOT if not "%GOT:~64%"=="" set "GOT="
exit /b
