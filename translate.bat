@echo off
setlocal DisableDelayedExpansion

REM ──────────────────────────────────────
REM INPUT HANDLING
REM ──────────────────────────────────────
if not "%~1"=="" (
    set "FILEPATH=%~1"
) else (
    echo Translation Toolkit — Translate a document to Russian
    echo.
    echo Enter the full path to your .docx or .pptx file, or just dran-and-drop file from windows explorer:
    set /p "FILEPATH=> "
)

REM Strip ALL quotes safely (Windows paths never contain them)
set "FILEPATH=%FILEPATH:"=%"

if "%FILEPATH%"=="" goto :ERROR_NO_PATH

REM ──────────────────────────────────────
REM FILE EXISTENCE CHECK (ATTRIB bypasses parser traps)
REM ──────────────────────────────────────
attrib "%FILEPATH%" >nul 2>nul
if errorlevel 1 goto :ERROR_NOT_FOUND

REM ──────────────────────────────────────
REM EXTENSION EXTRACTION & ROUTING
REM ──────────────────────────────────────
for %%A in ("%FILEPATH%") do set "EXT=%%~xA"
set "EXT=%EXT:~1%"

if /i "%EXT%"=="docx" goto :RUN_DOCX
if /i "%EXT%"=="pptx" goto :RUN_PPTX
goto :ERROR_TYPE

REM ──────────────────────────────────────
REM TRANSLATION HANDLERS
REM ──────────────────────────────────────
:RUN_DOCX
python "%~dp0docx_translate.py" "%FILEPATH%"
goto :CHECK_RESULT

:RUN_PPTX
python "%~dp0pptx_translate.py" "%FILEPATH%"

REM ──────────────────────────────────────
REM RESULT HANDLING
REM ──────────────────────────────────────
:CHECK_RESULT
if errorlevel 1 (
    echo.
    echo ERROR: Translation failed. Check the log file for details.
) else (
    echo.
    echo Translation complete! Check the log file for details.
)
pause
exit /b

REM ──────────────────────────────────────
REM ERROR HANDLERS
REM ──────────────────────────────────────
:ERROR_NO_PATH
echo ERROR: No path provided.
pause & exit /b 1

:ERROR_NOT_FOUND
echo ERROR: File not found: %FILEPATH%
pause & exit /b 1

:ERROR_TYPE
echo ERROR: Unsupported file type. Only .docx and .pptx are supported.
pause & exit /b 1
