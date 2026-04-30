# Translation Toolkit — English to Russian

A set of Python scripts for translating Microsoft Office documents (`.docx` and `.pptx`) from English to Russian using Google Translate API. Works on both Linux and Windows.

## What's in here?

| File | Purpose |
|------|---------|
| `docx_translate.py` | Translates Word documents (`.docx`) |
| `pptx_translate.py` | Translates PowerPoint presentations (`.pptx`) |
| `install_context_menu.py` | Windows context menu installer (Python script) |

### Windows convenience files (.bat)

These batch files let you run everything by double-clicking — no command line needed:

| File | What it does |
|------|-------------|
| `install_deps.bat` | Installs required Python packages (run ONCE, first time only) |
| `translate.bat` | Translates a `.docx` or `.pptx` file (drag-and-drop or type path) |
| `install_context_menu.bat` | Adds "Translate to Russian" right-click menu in Explorer |
| `uninstall_context_menu.bat` | Removes the right-click menu entries |

## How it works

Both translation scripts follow the same approach:

1. **Unpack** the document (`.docx` and `.pptx` are ZIP archives) into a temporary folder
2. **Collect text contextually** — for slides/pages, whole paragraphs are collected as single translation units so Google Translate sees full sentences, not fragments
3. **Batch translate** via `googletrans` in chunks of ~4000 characters (avoids API limits and preserves word spacing)
4. **Apply translations** back into the XML structure — translated text replaces original while preserving formatting
5. **Repack** as a new file named `<original>_ru.docx` or `<original>_ru.pptx`

A log file (`<document_name>.log`) is created next to each source document with full progress output. If something goes wrong, check this file for error details.

## Requirements

### Python

You need **Python 3.10 or newer** installed on your computer. The scripts were tested with Python 3.12.

#### Windows users — how to install Python

1. Go to the official Python website: **[https://www.python.org/downloads/](https://www.python.org/downloads/)**
2. Click the big yellow button to download the latest version (3.10 or newer)
3. Run the installer
4. **IMPORTANT:** On the first screen of the installer, check the box that says **"Add python.exe to PATH"** — this is required for everything to work
5. Click "Install Now" and wait for it to finish

> The official Python installer includes `pip` (the package manager) by default. You do NOT need to install pip separately.

#### Linux / macOS users

Python 3.10+ should already be available through your system package manager, or you can download it from [python.org](https://www.python.org/downloads/).

### Python packages

After installing Python, you need two additional packages: `googletrans` and `lxml`.

**Windows (double-click):**
- Double-click `install_deps.bat` — this installs everything automatically. Run this ONCE the first time only.

**Linux / macOS (command line):**
```bash
pip install "googletrans==4.0.0-rc1" lxml
```

> **Note:** `googletrans` version must be exactly `4.0.0-rc1`. Newer versions have breaking changes that will cause the scripts to fail.

### Internet connection

An active internet connection is required during translation (the scripts call Google Translate's API). After translation completes, no further connection is needed.

## Usage — Translating a Document

### Windows (double-click)

1. Double-click `translate.bat`
2. A window will open asking for the file path
3. Type the full path to your `.docx` or `.pptx` file, OR drag-and-drop the file onto the batch file directly:
   - Right-click `translate.bat` → Drag and drop → "Create shortcut" (or simply drag the document onto `translate.bat`)
4. Wait for translation to complete — progress is shown in the window
5. The translated file (`<name>_ru.docx` or `<name>_ru.pptx`) appears next to your original

### Linux / macOS (command line)

**Translating a Word document:**
```bash
python docx_translate.py "path/to/document.docx"
```

Output: `document_ru.docx` in the same folder as the source file.

**Translating a PowerPoint presentation:**
```bash
python pptx_translate.py "path/to/presentation.pptx"
```

Output: `presentation_ru.pptx` in the same folder as the source file.

**Specifying output directory (optional):**
Both scripts accept an `-o` / `--output-dir` flag to place the translated file elsewhere:
```bash
python docx_translate.py "document.docx" -o "/path/to/output/folder/"
```

## Usage — Windows Explorer Context Menu (Recommended for Windows)

On Windows, you can add a **"Translate to Russian"** option to the right-click context menu. This is the easiest way to translate files — just right-click any document in File Explorer and select it from the menu.

### Installing the context menu

**Windows (double-click):**
- Double-click `install_context_menu.bat`
- A window will open showing progress — wait for "Done" message
- Close the window when finished

**Linux / macOS (command line):**
```bash
python install_context_menu.py
```

You should see output like this:
```
Installing 'Translate to Russian' context menu entries…

  Python: C:\Python312\python.exe
  Scripts dir: C:\path\to\translation2

  Created C:\path\to\translation2\translate_docx.bat
  Created C:\path\to\translation2\translate_pptx.bat
  ✓ docx context menu installed
  ✓ pptx context menu installed

Done: 2 installed, 0 failed.
Right-click any .docx or .pptx file in Explorer → 'Translate to Russian'.
```

The installer creates two batch files (`translate_docx.bat` and `translate_pptx.bat`) next to the scripts and registers them in your user's Windows registry (no admin rights needed).

### Using the context menu

After installation:

1. Open **File Explorer** (Windows key + E)
2. Navigate to any `.docx` or `.pptx` file
3. **Right-click** on the file
4. Select **"Translate to Russian"** from the context menu
5. A command window will appear showing progress — wait for it to complete
6. The translated file (`<name>_ru.docx` or `<name>_ru.pptx`) appears in the same folder as the original

### Uninstalling the context menu

**Windows (double-click):**
- Double-click `uninstall_context_menu.bat`

**Linux / macOS (command line):**
```bash
python install_context_menu.py --uninstall
```

This removes the registry keys and deletes the batch wrapper files.

## Important Notes

### What gets translated?

- **Word documents**: All text in paragraphs, headers, footers, tables, and metadata (author, title, etc.)
- **PowerPoint slides**: All text on slides and notes slides
- **What is NOT translated**: Master slide templates, layout definitions, theme files — these define formatting structure, not user content

### What does NOT get translated?

- Images, charts, SmartArt graphics, embedded objects
- Formulas or equations (they are stored as XML markup, not plain text)
- Text inside shapes that use special DrawingML constructs without `<a:t>` elements
- Files with non-standard `.docx` / `.pptx` structure (e.g., corrupted files)

### Formatting preservation

The scripts preserve:
- Paragraph formatting (bold, italic, font size, color)
- Slide layouts and positioning
- Table structures
- Headers and footers

**Caveat:** When a paragraph has multiple text runs with different formatting, the translation is placed in the first run. The translated text will inherit the formatting of that first run only. If you need per-word formatting preserved, this approach won't work — but for most documents it produces acceptable results.

### Translation quality

- Google Translate handles full paragraphs well (better than word-by-word)
- Technical terminology may not always be perfect — review translated documents before distributing them
- Some strings are kept in English if they appear to already be non-English or too short to translate meaningfully

### Log files

Each translation run creates a `<document_name>.log` file next to the source document. This log contains:
- Number of XML files found and processed
- How many text strings were collected and translated
- Batch-by-batch progress with success/failure counts
- Any warnings or errors encountered

If translation fails or produces unexpected results, check this log file first. It is located in the same folder as your original document.

### Performance expectations

| Document size | Approximate time |
|---------------|-----------------|
| Small (1–5 pages/slides) | 10–30 seconds |
| Medium (10–30 pages/slides) | 1–3 minutes |
| Large (50+ slides, many paragraphs) | 3–10 minutes |

Translation speed depends on your internet connection and Google Translate API response times. The scripts include automatic retries with delays between batches to avoid rate limiting.

## Quick Start Guide for Windows Users

If you're new to Python and just want to translate documents:

1. **Install Python** — Download from [python.org](https://www.python.org/downloads/) → Run installer → Check "Add python.exe to PATH" → Install
2. **Install packages** — Double-click `install_deps.bat` (wait for the window to say "Done")
3. **Option A — Context menu (recommended):** Double-click `install_context_menu.bat`, then right-click any `.docx` or `.pptx` file in Explorer and select "Translate to Russian"
4. **Option B — Manual translation:** Double-click `translate.bat` and type the path to your document

That's it! The translated file will appear next to your original with `_ru` added to its name.

## Troubleshooting

### "ModuleNotFoundError: No module named 'googletrans'" or "'lxml'"

The required packages are not installed. Run `install_deps.bat` (Windows) or `pip install "googletrans==4.0.0-rc1" lxml` (Linux/macOS).

### Translation fails with connection errors

The script retries up to 3 times per batch with increasing delays. If all attempts fail, the original text is kept and a warning is written to the log file. Check your internet connection and try again.

### Output file won't open in Word / PowerPoint

Check the `<document_name>.log` file (located next to your source document) for errors during processing. Common causes:
- The source file was corrupted or not a valid `.docx`/`.pptx`
- An XML parsing error occurred (logged with file path and error message)
- Try re-running on a fresh copy of the original file

### Context menu doesn't appear after installation

1. Make sure `install_context_menu.bat` reported success for both `.docx` and `.pptx`
2. Restart File Explorer: open Task Manager (Ctrl+Shift+Esc) → find "Windows Explorer" → Right-click → Restart
3. If still not working, try uninstalling (`uninstall_context_menu.bat`) and reinstalling (`install_context_menu.bat`)

### Context menu appears but nothing happens when clicked

1. Check that `translate_docx.bat` and `translate_pptx.bat` exist in the scripts folder (these are auto-created by the installer)
2. Open one of these batch files in a text editor — verify it points to the correct path for your Python installation
3. Make sure Python is still installed at the same location where you ran the installer

### "python" command not recognized on Windows

This means Python was not added to PATH during installation. Solutions:
- Reinstall Python and make sure to check **"Add python.exe to PATH"** on the first screen
- Or use `py install_context_menu.py` (uses the Python Launcher, which is installed separately)
- Or use the full path: `"C:\Python312\python.exe" install_context_menu.py`

> **Tip:** If you're not comfortable with command line tools, just use the `.bat` files — they handle all of this automatically.

### The .bat window closes immediately when I double-click it

The batch files include a `pause` command at the end to keep the window open. If it still closes:
- Try right-clicking the `.bat` file → "Run as administrator"
- Make sure you're running the `.bat` file directly, not opening it in Notepad (right-click → Open with → Choose "Command Prompt")

### When I open the .docx translation in MS Word, it gives a 'file corrupted' warning

Just press "ok" and ignore. The warning is too vague, and the .docx file structure is too complex.
It could be anything in it. Documents are still open, and you can save them, overwriting the 'corrupted' file.
So not a big deal.

## File Structure

```
translation2/
├── docx_translate.py              # Word document translator
├── pptx_translate.py              # PowerPoint presentation translator
├── install_context_menu.py        # Windows context menu installer (Python)
│
├── install_deps.bat               # [Windows] Install required packages
├── translate.bat                  # [Windows] Translate a document (drag-and-drop)
├── install_context_menu.bat       # [Windows] Add right-click menu to Explorer
├── uninstall_context_menu.bat     # [Windows] Remove right-click menu from Explorer
│
└── translate_docx.bat             # Auto-generated by installer (context menu helper)
    └── translate_pptx.bat         # Auto-generated by installer (context menu helper)
```

The `translate_docx.bat` and `translate_pptx.bat` files are created automatically when you run the context menu installer. They are not needed on Linux/macOS.
