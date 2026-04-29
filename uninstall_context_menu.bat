@echo off
REM uninstall_context_menu.bat — Removes "Translate to Russian" right-click menu from Windows Explorer.

python "%~dp0install_context_menu.py" --uninstall
pause
