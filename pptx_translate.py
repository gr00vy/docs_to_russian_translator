#!/usr/bin/env python3
"""
pptx_translate.py — Unpack a .pptx, translate all human-readable text
from English to Russian via googletrans, then re-pack as <original>_ru.pptx.

Strategy: for content XML files (slides, notes slides) collect whole
<a:p> paragraphs as translation units so the translator sees full context.
For other XML files under ppt/ collect leaf node texts. Batch-translate in
chunks of ~4000 chars using numbered markers, then distribute translations back.

Master slides and layout XMLs are skipped (they define templates, not content).
"""

import sys
import os
import re
import time
import zipfile
import argparse
from io import TextIOBase
from lxml import etree
from googletrans import Translator


class TeeWriter(TextIOBase):
    """Writes to both a real stream and a log file."""
    def __init__(self, stream, logfile):
        super().__init__()
        self.stream = stream
        self.logfile = logfile

    def write(self, text):
        self.stream.write(text)
        self.stream.flush()
        self.logfile.write(text)
        self.logfile.flush()

    def flush(self):
        self.stream.flush()
        self.logfile.flush()


# ---------------------------------------------------------------------------
# Namespaces
# ---------------------------------------------------------------------------

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
A_P = f"{{{A_NS}}}p"
A_R = f"{{{A_NS}}}r"
A_T = f"{{{A_NS}}}t"


# ---------------------------------------------------------------------------
# Batch translation via googletrans (shared logic)
# ---------------------------------------------------------------------------

MARKER_RE = re.compile(r"^\[(\d+)\]\s*", re.MULTILINE)
MAX_CHUNK_CHARS = 4000


def build_batch_text(strings: list[str]) -> tuple[str, dict[int, str]]:
    indexed = {}
    lines = []
    for i, s in enumerate(strings, 1):
        lines.append(f"[{i}] {s}")
        indexed[i] = s
    return "\n".join(lines), indexed


def parse_batch_response(translated: str, original_indexed: dict[int, str]) -> tuple[dict[str, str], set[int]]:
    cache = {}
    found_indices = set()
    for m in MARKER_RE.finditer(translated):
        idx = int(m.group(1))
        start = m.end()
        next_m = MARKER_RE.search(translated, start)
        end = next_m.start() if next_m else len(translated)
        translated_line = translated[start:end].strip().rstrip("\n")

        orig = original_indexed.get(idx)
        if orig:
            cache[orig] = translated_line
            found_indices.add(idx)
    return cache, found_indices


def translate_batch(text_block: str, translator: Translator, retries: int = 3) -> str | None:
    for attempt in range(retries):
        try:
            result = translator.translate(text_block, src="en", dest="ru")
            return result.text
        except Exception as exc:
            print(f"  Request error (attempt {attempt+1}): {exc}", file=sys.stderr)
            if attempt < retries - 1:
                time.sleep(5 * (attempt + 1))
    return None


def batch_translate_all(texts: list[str]) -> dict[str, str]:
    to_translate = [t for t in texts if t.strip()]
    total = len(to_translate)
    print(f"  Translating {total} unique string(s)…")

    cache: dict[str, str] = {}
    translator = Translator()

    chunks = []
    current_chunk = []
    current_size = 0
    for s in to_translate:
        est_size = len(s) + 10
        if current_size + est_size > MAX_CHUNK_CHARS and current_chunk:
            chunks.append(current_chunk)
            current_chunk = []
            current_size = 0
        current_chunk.append(s)
        current_size += est_size
    if current_chunk:
        chunks.append(current_chunk)

    print(f"  Split into {len(chunks)} batch(es) for the API.\n")

    success_count = 0
    fail_count = 0

    for ci, chunk in enumerate(chunks, 1):
        if ci > 1:
            time.sleep(2)
        block_text, indexed = build_batch_text(chunk)
        print(f"  Batch {ci}/{len(chunks)}: {len(chunk)} strings ({len(block_text)} chars)…", end=" ", flush=True)

        result = translate_batch(block_text, translator)

        if result is None:
            print("FAILED — keeping originals.", file=sys.stderr)
            fail_count += len(chunk)
            for s in chunk:
                cache[s] = s
        else:
            batch_cache, found_indices = parse_batch_response(result, indexed)
            for orig, trans in batch_cache.items():
                if trans != orig:
                    success_count += 1
                else:
                    fail_count += 1
                cache[orig] = trans

            missing = set(indexed.keys()) - found_indices
            if missing:
                print(f"\n    WARNING: {len(missing)} marker(s) lost, keeping originals.", file=sys.stderr)
                for idx in missing:
                    cache[indexed[idx]] = indexed[idx]
                    fail_count += 1

            print("OK")

    print(f"\n  Done: {success_count} translated, {fail_count} kept original.\n")
    return cache


# ---------------------------------------------------------------------------
# XML classification — which files get paragraph-level treatment?
# ---------------------------------------------------------------------------

def is_content_xml(filepath: str) -> bool:
    """Return True for slides and notes slides (paragraph-level translation)."""
    rel = filepath.replace(os.sep, "/")
    if re.search(r"/ppt/slides/slide\d+\.xml$", rel):
        return True
    if re.search(r"/ppt/notesSlides/notesSlide\d+\.xml$", rel):
        return True
    return False


def is_skip_xml(filepath: str) -> bool:
    """Return True for files we should not translate at all."""
    rel = filepath.replace(os.sep, "/")
    # Master slides and layouts define templates — don't translate them
    if "/ppt/slideMasters/" in rel:
        return True
    if "/ppt/slideLayouts/" in rel:
        return True
    if "/ppt/notesMasters/" in rel:
        return True
    # Don't touch the presentation properties or table styles
    basename = os.path.basename(filepath)
    if basename in {"presentation.xml", "presentationProps.xml", "tableStyles.xml"}:
        return True
    return False


# ---------------------------------------------------------------------------
# XML processing — paragraph-aware for content files (DrawingML <a:p>)
# ---------------------------------------------------------------------------

def collect_paragraph_units(filepath: str) -> list[tuple[str, list]]:
    """Collect <a:p> paragraphs as translation units. Returns [(full_text, [a:t elements]), ...]."""
    units = []
    try:
        tree = etree.parse(filepath)
        root = tree.getroot()

        # Find all <a:p> paragraphs anywhere in the tree (inside shapes, text bodies, etc.)
        for p in root.iter(A_P):
            t_elements = []
            for elem in p.iter():
                if elem.tag == A_T and elem.text is not None:
                    t_elements.append(elem)

            if not t_elements:
                continue

            full_text = "".join(e.text or "" for e in t_elements)
            if full_text.strip():
                units.append((full_text, t_elements))
    except Exception as exc:
        print(f"  Warning: could not parse {filepath}: {exc}", file=sys.stderr)

    return units


def collect_leaf_texts(filepath: str) -> list[str]:
    """Collect leaf node texts from non-content XML files."""
    texts = []
    try:
        tree = etree.parse(filepath)
        root = tree.getroot()

        for elem in root.iter():
            # DrawingML text elements
            if elem.tag == A_T and elem.text and elem.text.strip():
                texts.append(elem.text)
            # Generic leaf nodes (for non-DrawingML XML like comments, etc.)
            elif not list(elem) and elem.text and elem.text.strip():
                texts.append(elem.text)
    except Exception as exc:
        print(f"  Warning: could not parse {filepath}: {exc}", file=sys.stderr)

    return texts


def apply_paragraph_translations(filepath: str, cache: dict[str, str]):
    """Apply translations to <a:p> paragraphs in content XML files."""
    try:
        tree = etree.parse(filepath)
        root = tree.getroot()

        for p in root.iter(A_P):
            t_elements = []
            for elem in p.iter():
                if elem.tag == A_T and elem.text is not None:
                    t_elements.append(elem)

            if not t_elements:
                continue

            full_text = "".join(e.text or "" for e in t_elements)
            translated = cache.get(full_text, full_text)

            if translated != full_text:
                t_elements[0].text = translated
                for elem in t_elements[1:]:
                    elem.text = ""

        tree.write(
            filepath,
            xml_declaration=True,
            encoding="UTF-8",
            pretty_print=False,
        )
    except Exception as exc:
        print(f"  Warning: could not process {filepath}: {exc}", file=sys.stderr)


def apply_leaf_translations(filepath: str, cache: dict[str, str]):
    """Apply translations to leaf nodes in non-content XML files."""
    try:
        tree = etree.parse(filepath)
        root = tree.getroot()

        for elem in root.iter():
            if elem.tag == A_T and elem.text and elem.text in cache:
                translated = cache[elem.text]
                if translated != elem.text:
                    elem.text = translated
            elif not list(elem) and elem.text and elem.text in cache:
                translated = cache[elem.text]
                if translated != elem.text:
                    elem.text = translated

        tree.write(
            filepath,
            xml_declaration=True,
            encoding="UTF-8",
            pretty_print=False,
        )
    except Exception as exc:
        print(f"  Warning: could not process {filepath}: {exc}", file=sys.stderr)


# ---------------------------------------------------------------------------
# Main workflow
# ---------------------------------------------------------------------------

def translate_pptx(input_path: str, output_dir: str | None = None):
    input_path = os.path.abspath(input_path)

    if not os.path.isfile(input_path):
        print(f"Error: file '{input_path}' does not exist.", file=sys.stderr)
        sys.exit(1)

    base, ext = os.path.splitext(input_path)
    if output_dir is None:
        output_dir = os.path.dirname(base) or "."
    output_path = os.path.join(output_dir, f"{os.path.basename(base)}_ru{ext}")

    extract_dir = base + "_extracted"
    import shutil
    if os.path.exists(extract_dir):
        shutil.rmtree(extract_dir)
    os.makedirs(extract_dir, exist_ok=True)

    print(f"Unpacking {input_path} → {extract_dir}/")

    with zipfile.ZipFile(input_path, "r") as zf:
        zf.extractall(extract_dir)

    xml_files = []
    for root_d, dirs, files in os.walk(extract_dir):
        # Only process files under ppt/ (skip _rels/, [Content_Types].xml, etc.)
        rel = root_d.replace(os.sep, "/")
        if "/ppt" not in rel and not rel.endswith("/ppt"):
            continue
        for fname in files:
            if fname.endswith(".xml"):
                fpath = os.path.join(root_d, fname)
                xml_files.append(fpath)

    print(f"Found {len(xml_files)} XML file(s) under ppt/.\n")

    # Filter out skipped files
    translatable = [f for f in xml_files if not is_skip_xml(f)]
    skipped_count = len(xml_files) - len(translatable)
    if skipped_count:
        print(f"  Skipping {skipped_count} file(s) (masters, layouts, presentation props).\n")

    # Phase 1: Collect translatable text
    print("Phase 1: Collecting translatable text…")
    all_texts = []
    paragraph_units = {}

    for fpath in translatable:
        if is_content_xml(fpath):
            units = collect_paragraph_units(fpath)
            if units:
                paragraph_units[fpath] = units
                all_texts.extend(u[0] for u in units)
        else:
            all_texts.extend(collect_leaf_texts(fpath))

    unique_texts = sorted(set(all_texts))
    para_count = sum(len(v) for v in paragraph_units.values())
    leaf_count = len(all_texts) - para_count
    print(f"  Collected {len(all_texts)} total strings, {len(unique_texts)} unique "
          f"({para_count} paragraphs, {leaf_count} leaf texts).\n")

    # Phase 2: Batch translate
    print("Phase 2: Translating…")
    cache = batch_translate_all(unique_texts)
    translated_count = sum(1 for k, v in cache.items() if k != v)
    print(f"  Translation cache: {len(cache)} entries ({translated_count} actually translated)\n")

    # Phase 3: Apply translations
    print("Phase 3: Applying translations to XML files…")
    for idx, fpath in enumerate(translatable, 1):
        rel = os.path.relpath(fpath, extract_dir)
        sys.stdout.write(f"\r  [{idx}/{len(translatable)}] {rel}")
        sys.stdout.flush()
        if is_content_xml(fpath):
            apply_paragraph_translations(fpath, cache)
        else:
            apply_leaf_translations(fpath, cache)
    print()

    # Phase 4: Repack
    print(f"\nRepacking → {output_path}")
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for root_d, dirs, files in os.walk(extract_dir):
            for fname in sorted(files):
                fpath = os.path.join(root_d, fname)
                arcname = os.path.relpath(fpath, extract_dir)
                zf.write(fpath, arcname)

    shutil.rmtree(extract_dir)
    print("Cleanup complete.")
    print(f"Translated presentation saved as {output_path}")


# ---------------------------------------------------------------------------
# CLI entry point
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Translate a .pptx file from English to Russian."
    )
    parser.add_argument("input", help="Path to the source .pptx file")
    parser.add_argument(
        "-o", "--output-dir", default=None,
        help="Directory for the output file (default: same as input)",
    )
    args = parser.parse_args()

    base = os.path.splitext(os.path.basename(args.input))[0]
    log_path = os.path.join(os.path.dirname(os.path.abspath(args.input)), f"{base}.log")
    _orig_stdout = sys.stdout
    _orig_stderr = sys.stderr
    logfile = open(log_path, "w", encoding="utf-8")
    sys.stdout = TeeWriter(_orig_stdout, logfile)
    sys.stderr = TeeWriter(_orig_stderr, logfile)

    try:
        translate_pptx(args.input, args.output_dir)
    finally:
        sys.stdout = _orig_stdout
        sys.stderr = _orig_stderr
        logfile.close()


if __name__ == "__main__":
    main()
