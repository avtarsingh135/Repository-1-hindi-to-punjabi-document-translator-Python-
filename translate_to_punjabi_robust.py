"""
translate_to_punjabi_robust.py
Robust translation script for docx -> translates paragraphs, tables, headers/footers, and XML text nodes.
Writes a log file translate_log.txt with progress and errors.
"""

import os
import sys
import time
import shutil
import tempfile
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from docx import Document
from deep_translator import GoogleTranslator
from tqdm import tqdm

# --------- Config ----------
SRC_FILE = "ePACS ERP User Manual Hindi.docx"
OUT_FILE = "ePACS ERP User Manual Punjabi.docx"
TEMP_OUT = "temp_translated.docx"
LOG_FILE = "translate_log.txt"
PUNJABI_FONT = "Asees"   # or "AnmolLipi"
TRANSLATOR_SOURCE = "hi"
TRANSLATOR_TARGET = "pa"
# number of retries for translate calls
MAX_RETRIES = 3
RETRY_DELAY = 2.0  # seconds
# progress chunking (avoid huge text blocks to Google)
CHUNK_SIZE = 4000

# XML namespace map for WordprocessingML
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NSMAP = {"w": W_NS}

# --------- Helpers ----------
def log(msg):
    timestamp = time.strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{timestamp}] {msg}"
    print(line)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line + "\n")

def safe_translate_text(text, translator):
    """Translate text with retry and chunking if large."""
    if not text or not text.strip():
        return text
    # If text is very long, split by CHUNK_SIZE characters
    parts = []
    start = 0
    while start < len(text):
        parts.append(text[start:start+CHUNK_SIZE])
        start += CHUNK_SIZE
    translated_parts = []
    for part in parts:
        for attempt in range(1, MAX_RETRIES+1):
            try:
                translated = translator.translate(part)
                translated_parts.append(translated)
                break
            except Exception as e:
                log(f"Translate attempt {attempt} failed for chunk (len={len(part)}): {e}")
                if attempt == MAX_RETRIES:
                    log("Max retries reached — leaving original text for this chunk.")
                    translated_parts.append(part)
                else:
                    time.sleep(RETRY_DELAY * attempt)
    return "".join(translated_parts)

def apply_font_to_runs(paragraph, font_name):
    """Set font name on each run (helps ensure the result displays)."""
    try:
        for run in paragraph.runs:
            try:
                run.font.name = font_name
            except Exception:
                pass
    except Exception:
        pass

# --------- Main ----------
def main():
    # clean log
    if os.path.exists(LOG_FILE):
        os.remove(LOG_FILE)
    log("Translation started.")
    if not os.path.exists(SRC_FILE):
        log(f"ERROR: source file not found: {SRC_FILE}")
        sys.exit(1)
    try:
        doc = Document(SRC_FILE)
    except Exception as e:
        log(f"ERROR opening docx: {e}")
        sys.exit(1)

    # prepare translator
    translator = GoogleTranslator(source=TRANSLATOR_SOURCE, target=TRANSLATOR_TARGET)
    log("Translator initialized.")

    # 1) Translate body paragraphs
    try:
        log("Translating document paragraphs...")
        for para in tqdm(doc.paragraphs, desc="Paragraphs"):
            original = para.text
            if original and original.strip():
                try:
                    new = safe_translate_text(original, translator)
                    para.text = new
                    apply_font_to_runs(para, PUNJABI_FONT)
                except Exception as e:
                    log(f"Failed to translate paragraph: {e}")
    except Exception as e:
        log(f"Exception while translating paragraphs: {e}")

    # 2) Translate table cells
    try:
        log("Translating table text...")
        for table in tqdm(doc.tables, desc="Tables"):
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        original = para.text
                        if original and original.strip():
                            try:
                                new = safe_translate_text(original, translator)
                                para.text = new
                                apply_font_to_runs(para, PUNJABI_FONT)
                            except Exception as e:
                                log(f"Failed to translate table cell paragraph: {e}")
    except Exception as e:
        log(f"Exception while translating tables: {e}")

    # 3) Translate headers and footers
    try:
        log("Translating headers and footers...")
        for section in tqdm(doc.sections, desc="Sections"):
            try:
                for hf in (section.header, section.footer):
                    for para in hf.paragraphs:
                        original = para.text
                        if original and original.strip():
                            try:
                                new = safe_translate_text(original, translator)
                                para.text = new
                                apply_font_to_runs(para, PUNJABI_FONT)
                            except Exception as e:
                                log(f"Failed to translate header/footer paragraph: {e}")
                    for table in hf.tables:
                        for row in table.rows:
                            for cell in row.cells:
                                for para in cell.paragraphs:
                                    original = para.text
                                    if original and original.strip():
                                        try:
                                            new = safe_translate_text(original, translator)
                                            para.text = new
                                            apply_font_to_runs(para, PUNJABI_FONT)
                                        except Exception as e:
                                            log(f"Failed to translate HF table cell: {e}")
            except Exception as e:
                log(f"Failed on section header/footer: {e}")
    except Exception as e:
        log(f"Exception while translating headers/footers: {e}")

    # Save a temp docx (python-docx can't touch shapes XML reliably)
    try:
        doc.save(TEMP_OUT)
        log(f"Saved intermediate file: {TEMP_OUT}")
    except Exception as e:
        log(f"Failed to save intermediate docx: {e}")
        sys.exit(1)

    # 4) Translate text nodes in XML (this picks up textboxes/shapes that python-docx misses)
    try:
        log("Translating XML text nodes inside .docx (shapes/textboxes)...")
        with tempfile.TemporaryDirectory() as tmpdir:
            with ZipFile(TEMP_OUT, 'r') as z:
                z.extractall(tmpdir)
            word_dir = os.path.join(tmpdir, "word")

            # Walk relevant xml files
            files_to_edit = []
            for root, _, files in os.walk(word_dir):
                for f in files:
                    if f.endswith(".xml"):
                        # consider document.xml, header/footer, footnotes, endnotes, comments, etc.
                        if f in ("document.xml",) or f.startswith("header") or f.startswith("footer") or f.startswith("comments") or f.startswith("footnotes") or f.startswith("endnotes") or f.startswith("document"):
                            files_to_edit.append(os.path.join(root, f))
                        else:
                            # still include many XML files to be safe (shapes can be in drawing xml)
                            files_to_edit.append(os.path.join(root, f))

            # dedupe
            files_to_edit = list(dict.fromkeys(files_to_edit))

            for xml_path in tqdm(files_to_edit, desc="XML files"):
                try:
                    tree = ET.parse(xml_path)
                    root = tree.getroot()
                    changed = False
                    # find all <w:t> elements
                    for t in root.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"):
                        text = t.text or ""
                        if text.strip():
                            new_text = safe_translate_text(text, translator)
                            if new_text != text:
                                t.text = new_text
                                changed = True
                    if changed:
                        tree.write(xml_path, encoding="utf-8", xml_declaration=True)
                except ET.ParseError:
                    # skip files that are not well-formed XML for ET
                    continue
                except Exception as e:
                    log(f"Failed editing XML {xml_path}: {e}")

            # Repack into final docx
            with ZipFile(OUT_FILE, 'w') as outzip:
                for folder, _, files in os.walk(tmpdir):
                    for f in files:
                        file_path = os.path.join(folder, f)
                        arcname = os.path.relpath(file_path, tmpdir)
                        outzip.write(file_path, arcname)
            log(f"Final translated file written: {OUT_FILE}")

    except Exception as e:
        log(f"Exception during XML processing: {e}")
        sys.exit(1)
    finally:
        # cleanup temp
        try:
            if os.path.exists(TEMP_OUT):
                os.remove(TEMP_OUT)
        except Exception:
            pass

    log("Translation finished successfully.")
    log(f"You can open {OUT_FILE} in Word. If text appears with wrong font, set the font to {PUNJABI_FONT} for all text in Word.")

if __name__ == "__main__":
    main()
