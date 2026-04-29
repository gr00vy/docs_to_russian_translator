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
    content = f"@echo off\n\"{script_path}\" \"%1\"\n"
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


def install():
    print("Installing 'Translate to Russian' context menu entries…\n")

    # Verify scripts exist
    for path in (DOCX_SCRIPT, PPTX_SCRIPT):
        if not os.path.isfile(path):
            print(f"Error: script not found: {path}", file=sys.stderr)
            sys.exit(1)

    python_exe = find_python_exe()
    print(f"  Python: {python_exe}")
    print(f"  Scripts dir: {SCRIPT_DIR}\n")

    # Generate batch wrappers
    generate_batch(DOCX_SCRIPT, DOCX_BATCH)
    generate_batch(PPTX_SCRIPT, PPTX_BATCH)

    # Build registry commands
    docx_cmd = f'"{python_exe}" "{DOCX_BATCH}" "%1"'
    pptx_cmd = f'"{python_exe}" "{PPTX_BATCH}" "%1"'

    entries = [
        (REG_ROOT_R, docx_cmd),
        (REG_PPTX_R, pptx_cmd),
    ]

    ok_count = 0
    fail_count = 0

    for reg_path, cmd in entries:
        # Create the key and set both "MUIVerb" (display name) and "Command"
        lines = [f"Windows Registry Editor Version 5.00\n"]
        lines.append(f'[{reg_path}]')
        lines.append('"MUIVerb"="Translate to Russian"')
        lines.append(f'"Command"="{cmd}"')

        reg_file = os.path.join(SCRIPT_DIR, "_install_temp.reg")
        with open(reg_file, "w", encoding="utf-16-le") as f:
            # Write BOM for UTF-16 LE (required by reg import)
            f.write("\xff\xfe")
            for line in lines:
                f.write(line + "\n")

        success, output = run_cmd(["reg", "import", reg_file])
        os.remove(reg_file)

        ext = reg_path.split("\\")[-2].lstrip(".")
        if success:
            print(f"  ✓ {ext} context menu installed")
            ok_count += 1
        else:
            print(f"  ✗ Failed to install {ext}: {output.strip()}", file=sys.stderr)
            fail_count += 1

    print(f"\nDone: {ok_count} installed, {fail_count} failed.")
    if fail_count == 0:
        print("Right-click any .docx or .pptx file in Explorer → 'Translate to Russian'.")


def uninstall():
    print("Removing context menu entries…\n")

    # Delete registry keys
    for reg_path in (REG_ROOT_R, REG_PPTX_R):
        ext = reg_path.split("\\")[-2].lstrip(".")
        success, output = run_cmd(["reg", "delete", reg_path, "/f"])
        if success:
            print(f"  ✓ {ext} context menu removed")
        else:
            # Key might not exist — that's fine
            if "ERROR" in (output or "").upper():
                print(f"  ⚠ Could not remove {ext}: {output.strip()}", file=sys.stderr)
            else:
                print(f"  ✓ {ext} context menu removed (wasn't present)")

    # Clean up batch files
    for bat in (DOCX_BATCH, PPTX_BATCH):
        if os.path.isfile(bat):
            os.remove(bat)
            print(f"  Removed {bat}")

    print("\nUninstall complete.")


def main():
    if len(sys.argv) > 1 and sys.argv[1] == "--uninstall":
        uninstall()
    else:
        install()


if __name__ == "__main__":
    main()
