#!/usr/bin/env python3
"""
install_context_menu.py — Adds 'Translate to Russian' entries to the Windows
Explorer right-click context menu for .docx and .pptx files.

Generates batch wrapper scripts next to this file, then writes registry keys
under HKEY_CURRENT_USER (no admin rights required).

Usage:
    python install_context_menu.py          # Install
    python install_context_menu.py --uninstall   # Remove entries
"""

import sys
import os
import subprocess


SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DOCX_SCRIPT = os.path.join(SCRIPT_DIR, "docx_translate.py")
PPTX_SCRIPT = os.path.join(SCRIPT_DIR, "pptx_translate.py")
DOCX_BATCH = os.path.join(SCRIPT_DIR, "translate_docx.bat")
PPTX_BATCH = os.path.join(SCRIPT_DIR, "translate_pptx.bat")

REG_ROOT_R = "HKEY_CURRENT_USER\\Software\\Classes\\.docx\\shell\\TranslateToRussian"
REG_PPTX_R = "HKEY_CURRENT_USER\\Software\\Classes\\.pptx\\shell\\TranslateToRussian"


def find_python_exe():
    """Find the python.exe that runs this script."""
    exe = sys.executable
    if not exe:
        exe = "python"
    return exe


def generate_batch(script_path, batch_path):
    """Create a .bat wrapper that calls the Python script with proper quoting."""
    content = f'@echo off\n"{find_python_exe()}" "{script_path}" "%~1"\n'
    with open(batch_path, "w", encoding="utf-8") as f:
        f.write(content)
    print(f"  Created {batch_path}")


def run_cmd(args):
    """Run a command and return success bool."""
    try:
        result = subprocess.run(args, capture_output=True, text=True, check=True)
        return True, result.stdout
    except subprocess.CalledProcessError as e:
        return False, e.stderr


import winreg

def get_progid(ext):
    # 1. Try UserChoice (modern Windows)
    try:
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            f"Software\\Microsoft\\Windows\\CurrentVersion\\Explorer\\FileExts\\{ext}\\UserChoice"
        )
        value, _ = winreg.QueryValueEx(key, "ProgId")
        return value
    except FileNotFoundError:
        pass

    # 2. Fallback to HKCU Classes
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, f"Software\\Classes\\{ext}")
        value, _ = winreg.QueryValueEx(key, "")
        return value
    except FileNotFoundError:
        pass

    # 3. Fallback to HKCR
    try:
        key = winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, ext)
        value, _ = winreg.QueryValueEx(key, "")
        return value
    except FileNotFoundError:
        pass

    raise RuntimeError(f"Could not resolve ProgID for {ext}")


def install():
    print("Installing 'Translate to Russian' context menu entries…\n")
    
    if not (os.path.isfile(DOCX_SCRIPT) and os.path.isfile(PPTX_SCRIPT)):
        print("Error: Python translator scripts not found.", file=sys.stderr)
        sys.exit(1)

    python_exe = find_python_exe()
    print(f"  Python: {python_exe}\n")
    
    generate_batch(DOCX_SCRIPT, DOCX_BATCH)
    generate_batch(PPTX_SCRIPT, PPTX_BATCH)

    docx_class = get_progid(".docx")
    pptx_class = get_progid(".pptx")

    entries = [
        (fr"Software\Classes\{docx_class}\shell\TranslateToRussian", DOCX_BATCH),
        (fr"Software\Classes\{pptx_class}\shell\TranslateToRussian", PPTX_BATCH),
    ]
    
    for subkey_path, batch_file in entries:
        try:
            # 1. Create the menu item key
            menu_key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, subkey_path)
            winreg.SetValueEx(menu_key, "MUIVerb", 0, winreg.REG_SZ, "Translate to Russian")
            winreg.SetValueEx(menu_key, "", 0, winreg.REG_SZ, "")  # Empty default (best practice)
            menu_key.Close()

            # 2. Create the required 'command' subkey
            cmd_key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, f"{subkey_path}\\command")
            cmd_line = f'"{batch_file}" "%1"'
            winreg.SetValueEx(cmd_key, "", 0, winreg.REG_SZ, cmd_line)
            cmd_key.Close()

            ext = subkey_path.split("\\")[-2].lstrip(".")
            print(f"  ✓ .{ext} context menu installed")
        except Exception as e:
            print(f"  ✗ Failed to install for {subkey_path.split('.')[-1]}: {e}", file=sys.stderr)

    print("\nDone. Right-click a .docx/.pptx file → 'Translate to Russian'.")


def uninstall():
    print("Removing context menu entries…\n")
    
    # Use HKCU for reliable reg delete behavior across all Windows versions
    docx_class = get_progid(".docx")
    pptx_class = get_progid(".pptx")

    reg_paths = [
        fr"HKCU\Software\Classes\{docx_class}\shell\TranslateToRussian",
        fr"HKCU\Software\Classes\{pptx_class}\shell\TranslateToRussian",
    ]    
    for reg_path in reg_paths:
        ext = reg_path.split("\\")[-2].lstrip(".")
        try:
            success, output = run_cmd(["reg", "delete", reg_path, "/f"])
            if success:
                print(f"  ✓ {ext} context menu removed")
            else:
                # Exit code 2 means the key doesn't exist. This is perfectly normal during uninstall.
                if "could not find" in (output or "").lower():
                    print(f"  ✓ {ext} context menu removed (wasn't present)")
                else:
                    print(f"  ⚠ Could not remove {ext}: {output.strip()}", file=sys.stderr)
        except Exception as e:
            print(f"  ✗ Unexpected error for {ext}: {e}", file=sys.stderr)
            
    # Clean up batch files with explicit error handling
    for bat in (DOCX_BATCH, PPTX_BATCH):
        if os.path.isfile(bat):
            try:
                os.remove(bat)
                print(f"  Removed {bat}")
            except OSError as e:
                print(f"  ⚠ Failed to remove {bat}: {e}", file=sys.stderr)
                
    print("\nUninstall complete.")


def main():
    if len(sys.argv) > 1 and sys.argv[1] == "--uninstall":
        uninstall()
    else:
        install()


if __name__ == "__main__":
    main()
