@echo off
setlocal EnableExtensions
title Load the schedule drafts into Outlook

rem This window now ALWAYS waits for a keypress before it closes, and always writes what
rem happened to outlook-load-log.txt beside these files. The last version only paused when
rem it detected a failure, so when it died in a way it could not detect, the reason went
rem with it. A window that vanishes tells you nothing.

set "HERE=%~dp0"
set "LOG=%HERE%outlook-load-log.txt"

>"%LOG%" echo ---- %DATE% %TIME% ----
>>"%LOG%" echo folder: %HERE%

echo.
echo Looking in:
echo   %HERE%
echo.

rem ---- find the script, whatever it has been renamed to ----
rem Renaming these two so they sort above the emails is a perfectly reasonable thing to
rem do, and the old version broke when you did it: it asked for one exact filename, did
rem not find it, and died too fast to say so. Now it looks for the exact name, then for
rem any name ending in load-into-outlook.ps1, then for any .ps1 sitting beside it.
set "PS1="
if exist "%HERE%load-into-outlook.ps1" set "PS1=%HERE%load-into-outlook.ps1"
if not defined PS1 for /f "delims=" %%F in ('dir /b /a-d "%HERE%*load-into-outlook.ps1" 2^>nul') do if not defined PS1 set "PS1=%HERE%%%F"
if not defined PS1 for /f "delims=" %%F in ('dir /b /a-d "%HERE%*.ps1" 2^>nul') do if not defined PS1 set "PS1=%HERE%%%F"

if not defined PS1 (
  echo PROBLEM: no PowerShell script ^(.ps1^) is in this folder.
  echo.
  echo The two files have to sit together. Copy load-into-outlook.ps1
  echo in from the "Claude outputs" folder, next to this one, and try again.
  >>"%LOG%" echo PROBLEM: no .ps1 in the folder
  echo.
  pause
  exit /b 1
)
echo Found the script:
echo   %PS1%
>>"%LOG%" echo using: %PS1%

rem ---- is PowerShell here at all? ----
where powershell >nul 2>&1
if errorlevel 1 (
  echo PROBLEM: Windows PowerShell was not found on this computer.
  echo This usually means it is switched off by company policy.
  >>"%LOG%" echo PROBLEM: powershell not found
  echo.
  pause
  exit /b 1
)
echo Found PowerShell.
>>"%LOG%" echo found powershell

rem ---- a file copied from elsewhere can be marked as "from the internet" ----
powershell -NoProfile -Command "try { Unblock-File -LiteralPath '%PS1%' } catch { }" >nul 2>&1

echo.
echo Starting...
echo ============================================================
powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%"
set "RC=%errorlevel%"
echo ============================================================
>>"%LOG%" echo exit code: %RC%

echo.
if not "%RC%"=="0" (
  echo The script stopped with code %RC%.
  echo If nothing useful appeared above, send Claude the last few lines
  echo and the file outlook-load-log.txt from this folder.
) else (
  echo Finished.
)
echo.
pause
endlocal
