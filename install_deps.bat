@echo off
REM install_deps.bat — Installs required Python packages for the translation toolkit.
REM Run this ONCE before using any of the translation scripts.
REM Requires Python 3.10+ to be installed and available in PATH.

echo Installing required packages: googletrans, lxml...
pip install "googletrans==4.0.0-rc1" lxml
if %ERRORLEVEL% EQU 0 (
    echo Done. Packages installed successfully.
) else (
    echo ERROR: Installation failed. Make sure Python and pip are installed.
    echo Try running this from an elevated Command Prompt (Run as Administrator).
)
pause
