@echo off
REM ===========================================================================
REM  NoteRAG - OneNote notes export (double-click to run)
REM
REM  Wraps export-notes.ps1 with -ExecutionPolicy Bypass so it runs even when
REM  the machine's execution policy would otherwise block .ps1 scripts.
REM  Keep this file ASCII-only to avoid codepage corruption.
REM ===========================================================================
setlocal
set "PS1=%~dp0export-notes.ps1"
if not exist "%PS1%" (
    echo [ERROR] export-notes.ps1 not found next to this file.
    echo         Expected: "%PS1%"
    pause
    exit /b 2
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%" %*
set "RC=%ERRORLEVEL%"
echo.
if not "%RC%"=="0" (
    echo [FAILED] exit code = %RC%
) else (
    echo [DONE] export finished successfully.
)
pause
exit /b %RC%
