@echo off
REM translate.bat — Translates a .docx or .pptx file from English to Russian.
REM Usage: Double-click this file, then type the path to your document.
REM        Or drag-and-drop a .docx/.pptx file onto this batch file.

if "%~1"=="" (
    echo Translation Toolkit — Translate a document to Russian
    echo.
    echo Enter the full path to your .docx or .pptx file:
    set /p FILEPATH="> "
) else (
    set "FILEPATH=%~1"
)

if not exist "%FILEPATH%" (
    echo ERROR: File not found: %FILEPATH%
    pause
    exit /b 1
)

set EXT=%~x1
if "%EXT%"=="" set EXT=%~xFILEPATH
set EXT=%EXT:.=%

if "%EXT%"=="docx" (
    python "%~dp0docx_translate.py" "%FILEPATH%"
) else if "%EXT%"=="pptx" (
    python "%~dp0pptx_translate.py" "%FILEPATH%"
) else (
    echo ERROR: Unsupported file type. Only .docx and .pptx are supported.
    pause
    exit /b 1
)

if %ERRORLEVEL% EQU 0 (
    echo.
    echo Translation complete! Check the log file for details.
) else (
    echo.
    echo ERROR: Translation failed. Check the log file for details.
)
pause
