import os
import io
import re
import fitz
import cv2
import numpy as np
import pytesseract

from datetime import datetime
from pathlib import Path
from PIL import Image

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from ollama import Client
from PIL import Image

Image.MAX_IMAGE_PIXELS = None
# ── Configuration ──────────────────────────────────────────────────────────
pytesseract.pytesseract.tesseract_cmd = (
    r"C:\Program Files\Tesseract-OCR\tesseract.exe"
)

client = Client(host="http://10.4.32.58:11434")
MODEL_NAME = "qwen2.5vl:7b"

OUTPUT_DIR = "static/output"


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 1 – Image helpers
# ══════════════════════════════════════════════════════════════════════════════

def preprocess_image(image_path):
    img = cv2.imread(image_path)

    if img is None:
        raise FileNotFoundError(image_path)

    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

    # Improve local contrast
    clahe = cv2.createCLAHE(
        clipLimit=4.0,
        tileGridSize=(16, 16)
    )
    gray = clahe.apply(gray)

    # Remove noise
    gray = cv2.fastNlMeansDenoising(
        gray,
        None,
        10,
        7,
        21
    )

    

    processed = "processed_tmp.png"
    cv2.imwrite(processed, gray)

    return processed


def is_blank_page(image_path: str, threshold: float = 0.003) -> bool:
    img = cv2.imread(image_path, 0)
    if img is None:
        return True
    _, thresh = cv2.threshold(img, 240, 255, cv2.THRESH_BINARY_INV)
    ratio = cv2.countNonZero(thresh) / (img.shape[0] * img.shape[1])
    print(f"  Ink ratio: {ratio:.5f}")
    return ratio < threshold


def page_has_table(image_path: str) -> bool:
    """
    Returns True if the page image contains ruled table lines.

    Uses morphological line detection — horizontal AND vertical lines must
    both be present (a real table has both); a ruled horizontal separator
    line alone does not qualify.
    """
    img = cv2.imread(image_path, 0)
    if img is None:
        return False
    h, w = img.shape
    _, thresh = cv2.threshold(img, 200, 255, cv2.THRESH_BINARY_INV)

    hk = cv2.getStructuringElement(cv2.MORPH_RECT, (max(40, w // 15), 1))
    vk = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(40, h // 20)))
    horiz = cv2.morphologyEx(thresh, cv2.MORPH_OPEN, hk, iterations=2)
    vert  = cv2.morphologyEx(thresh, cv2.MORPH_OPEN, vk, iterations=2)

    # Need BOTH horizontal and vertical lines overlapping
    mask = cv2.add(horiz, vert)
    cnts, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    for c in cnts:
        x, y, bw, bh = cv2.boundingRect(c)
        if bw > w * 0.20 and bh > h * 0.02:
            return True
    return False


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 2 – OCR (Tesseract + Qwen)
# ══════════════════════════════════════════════════════════════════════════════

from PIL import Image
import pytesseract

from PIL import Image
import pytesseract

def extract_with_tesseract(image_path):

    image = Image.open(image_path)

    configs = [
        "--oem 1 --psm 6",
        "--oem 1 --psm 4",
        "--oem 3 --psm 1"
    ]

    best_text = ""
    best_conf = -1

    for cfg in configs:

        data = pytesseract.image_to_data(
            image,
            lang="tam+eng",
            config=cfg,
            output_type=pytesseract.Output.DICT
        )

        words = []
        confs = []

        for txt, conf in zip(data["text"], data["conf"]):

            txt = txt.strip()

            if txt:

                words.append(txt)

                try:
                    c = float(conf)
                    if c >= 0:
                        confs.append(c)
                except:
                    pass

        if not confs:
            continue

        avg_conf = sum(confs) / len(confs)

        if avg_conf > best_conf:
            best_conf = avg_conf
            best_text = " ".join(words)

    print(f"Selected OCR confidence : {best_conf:.2f}")

    return best_text


# ── Qwen prompt: TABLE page ────────────────────────────────────────────────
_TABLE_PROMPT = """\
You are a strict OCR engine for scanned documents containing tables.

You are given a scanned page image and a reference OCR text (which may have errors).
The IMAGE is the sole source of truth.

OCR REFERENCE (may contain errors):
{ocr_text}

YOUR TASK: Transcribe EVERYTHING visible on the page, top to bottom.

RULES:
1. Reproduce every TABLE as a GitHub-style markdown pipe table.
   • Every row must start and end with |
   • Include a separator row (|---|---|) after the header row.
   • Every row must have the SAME number of columns.
   • Never convert table rows into plain text paragraphs.
2. For centered titles/headings, wrap them: {{center}}TEXT{{/center}}
3. For bold section headings (not centered), prefix with: ## 
4. All other text → plain lines, one per line, exactly as shown.
5. Do NOT add markdown fences (``` or ```markdown).
6. Do NOT translate, summarize, correct spelling, or invent text.
7. Copy Tamil and English characters exactly as printed.

Return ONLY the transcription. No commentary.
"""

# ── Qwen prompt: TEXT-ONLY page ────────────────────────────────────────────
_TEXT_PROMPT = """\
You are a strict OCR engine for scanned text documents.

You are given a scanned page image and a reference OCR text (which may have errors).
The IMAGE is the sole source of truth.

OCR REFERENCE (may contain errors):
{ocr_text}

YOUR TASK: Every visible Tamil and English character must appear exactly once.

Never omit any line, even if it appears to be:
- signature
- footer
- address
- seal
- page number
- officer designation
- government order reference

If uncertain, copy the visible text exactly.

Missing text is considered an error.

RULES:
1. This page contains NO tables. Do NOT output any pipe (|) characters.
2. For centered titles/headings, wrap them: {{center}}TEXT{{/center}}
3. For bold/larger section headings (not centered), prefix with: ## 
4. Numbered/lettered list items → plain lines exactly as shown.
5. Preserve indentation using leading spaces.
6. Preserve paragraph breaks with a blank line between paragraphs.
7. Do NOT add markdown fences, bullets (*/-), or any extra symbols.
8. Do NOT translate, summarize, correct spelling, or invent text.
9. Copy Tamil and English characters exactly as printed.
10. Preserve page footer lines (e.g. "Page 1 of 5") exactly as shown.

Return ONLY the transcription. No commentary.
"""


def reconstruct_with_qwen(image_path: str, ocr_text: str, has_table: bool) -> str:
    """Run Qwen on one page with the appropriate prompt."""
    img = Image.open(image_path)
    if max(img.size) > 2800:
        img.thumbnail((2800, 2800))
    tmp = "qwen_input_tmp.png"
    img.save(tmp)

    prompt_template = _TABLE_PROMPT if has_table else _TEXT_PROMPT
    prompt = prompt_template.format(ocr_text=ocr_text)

    try:
        resp = client.chat(
            model=MODEL_NAME,
            messages=[{"role": "user", "content": prompt, "images": [tmp]}],
            options={"temperature": 0, "num_predict": 12000, "num_ctx": 16384},
        )
        result = resp["message"]["content"]
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)

    # Strip any accidental markdown fences Qwen adds despite instructions
    result = re.sub(r"^```[a-z]*\n?", "", result, flags=re.MULTILINE)
    result = re.sub(r"\n?```\s*$", "", result, flags=re.MULTILINE)
    return result.strip()


def process_image(image_path: str) -> tuple[str, bool]:
    """
    OCR one page image.
    Returns (transcription_text, has_table).
    Returns ("BLANK_PAGE", False) for blank pages.
    """
    if is_blank_page(image_path):
        print("  → BLANK PAGE, skipping.")
        return "BLANK_PAGE", False

    has_table = page_has_table(image_path)
    print(f"  → Table detected: {has_table}")

    print("  → Preprocessing for Tesseract…")
    processed = preprocess_image(image_path)
    print("  → Running Tesseract…")
    ocr_text = extract_with_tesseract(processed)
    if os.path.exists(processed):
        os.remove(processed)

    print(f"  → Tesseract preview: {ocr_text[:120].strip()!r}")
    print("  → Running Qwen…")
    final_text = reconstruct_with_qwen(image_path, ocr_text, has_table)
    return final_text, has_table


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 3 – DOCX writers
# ══════════════════════════════════════════════════════════════════════════════

PAGE_W_DXA = 9360  # A4 usable width ≈ 6.5" × 1440 DXA


def _set_table_borders(table):
    tbl  = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"),   "single")
        el.set(qn("w:sz"),    "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)


def _shade_cell(cell, fill: str = "D9D9D9"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  fill)
    tcPr.append(shd)


def _set_col_widths(table, widths: list[int]):
    tbl    = table._tbl
    grid   = OxmlElement("w:tblGrid")
    for w in widths:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        grid.append(gc)
    ex = tbl.find(qn("w:tblGrid"))
    if ex is not None:
        tbl.remove(ex)
    tbl.insert(list(tbl).index(tbl.find(qn("w:tblPr"))) + 1, grid)
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW  = OxmlElement("w:tcW")
            tcW.set(qn("w:w"),    str(widths[i]))
            tcW.set(qn("w:type"), "dxa")
            ex2 = tcPr.find(qn("w:tcW"))
            if ex2 is not None:
                tcPr.remove(ex2)
            tcPr.append(tcW)


def _col_widths_for(n_cols: int) -> list[int]:
    """Return proportional column widths for the most common column counts."""
    presets = {
        2: [0.38, 0.62],
        3: [0.35, 0.05, 0.60],
        4: [0.07, 0.18, 0.40, 0.35],
    }
    fracs = presets.get(n_cols, [1 / n_cols] * n_cols)
    return [int(PAGE_W_DXA * f) for f in fracs]


def _is_table_line(line: str) -> bool:
    s = line.strip()
    return s.startswith("|") and s.endswith("|") and s.count("|") >= 3


def _is_separator_row(line: str) -> bool:
    cells = [c.strip() for c in line.strip().strip("|").split("|")]
    return all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c)


def _parse_row(line: str) -> list[str]:
    return [c.strip() for c in line.strip().strip("|").split("|")]


def _write_cell(cell, text: str, bold: bool = False,
                size_pt: int = 9, fill: str | None = None):
    for p in cell.paragraphs:
        p.clear()
    p   = cell.paragraphs[0]
    run = p.add_run(text)
    run.bold      = bold
    run.font.size = Pt(size_pt)
    p.alignment   = WD_ALIGN_PARAGRAPH.LEFT
    if fill:
        _shade_cell(cell, fill)


def add_markdown_table(doc: Document, table_lines: list[str]):
    """Build a Word table from consecutive markdown pipe-table lines."""
    data = [_parse_row(l) for l in table_lines if not _is_separator_row(l)]
    if not data:
        return

    n_cols = max(len(r) for r in data)
    for r in data:
        while len(r) < n_cols:
            r.append("")

    widths = _col_widths_for(n_cols)
    table  = doc.add_table(rows=len(data), cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit   = False
    _set_table_borders(table)
    _set_col_widths(table, widths)

    for ri, row_vals in enumerate(data):
        for ci, val in enumerate(row_vals):
            _write_cell(
                table.cell(ri, ci), val,
                bold=(ri == 0),
                fill=("D9D9D9" if ri == 0 else None),
            )
    doc.add_paragraph("")


# ── Field : Value table (fallback when Qwen outputs key–value prose) ───────
_FV_RE = re.compile(
    r"^(.+?)\s{2,}(.+)$"
    r"|"
    r"^(.+?)\s*[:\u2013\u2014]\s*(.+)$"
)


def _is_fv_line(line: str) -> bool:
    s = line.strip()
    if not s or _is_table_line(s):
        return False
    if re.match(r"(Portal:|https?://|Page \d+ of \d+)", s):
        return False
    if re.match(r"^\d+\.\d+\s+", s):   # sub-section heading
        return False
    if re.match(r"^\d+[\.\)]\s", s):   # numbered list item
        return False
    m = _FV_RE.match(s)
    if not m:
        return False
    field = (m.group(1) or m.group(3) or "").strip()
    return len(field) <= 60


def _split_fv(line: str) -> tuple[str, str]:
    s = line.strip()
    m = re.match(r"^(.+?)\s*[:\u2013\u2014]\s*(.+)$", s)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    m = re.match(r"^(.+?)\s{2,}(.+)$", s)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    return s, ""


def add_fv_table(doc: Document, lines: list[str], title: str | None = None):
    """2-column Field | Value table, with an optional merged header row."""
    pairs   = [_split_fv(l) for l in lines]
    n_rows  = len(pairs) + (1 if title else 0)
    widths  = [int(PAGE_W_DXA * 0.38), int(PAGE_W_DXA * 0.62)]

    table = doc.add_table(rows=n_rows, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit   = False
    _set_table_borders(table)
    _set_col_widths(table, widths)

    offset = 0
    if title:
        hdr = table.rows[0]
        c0  = hdr.cells[0].merge(hdr.cells[1])
        for p in c0.paragraphs:
            p.clear()
        p   = c0.paragraphs[0]
        run = p.add_run(title)
        run.bold      = True
        run.font.size = Pt(10)
        p.alignment   = WD_ALIGN_PARAGRAPH.CENTER
        _shade_cell(c0, "BFBFBF")
        offset = 1

    for i, (field, value) in enumerate(pairs):
        row = table.rows[i + offset]
        _write_cell(row.cells[0], field)
        _write_cell(row.cells[1], value)

    doc.add_paragraph("")


# ── Paragraph writers ──────────────────────────────────────────────────────

def _add_centered(doc: Document, text: str):
    p   = doc.add_paragraph()
    run = p.add_run(text)
    run.bold      = True
    run.font.size = Pt(11)
    p.alignment   = WD_ALIGN_PARAGRAPH.CENTER


def _add_heading(doc: Document, text: str):
    """Bold, slightly larger, left-aligned section heading."""
    p   = doc.add_paragraph()
    run = p.add_run(text)
    run.bold      = True
    run.font.size = Pt(12)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(4)


def _add_normal(doc: Document, line: str):
    stripped = line.rstrip("\n")
    leading  = len(stripped) - len(stripped.lstrip(" "))
    text     = stripped.strip()

    if not text:
        doc.add_paragraph("")
        return

    p   = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(10)

    # numbered list → hanging indent
    if re.match(r"^\d+[\.\)]\s", text):
        p.paragraph_format.left_indent       = Pt(24)
        p.paragraph_format.first_line_indent = Pt(-18)
    elif leading > 2:
        p.paragraph_format.left_indent = Pt(min(leading, 60) * 1.0)

    # footer lines → small grey centered
    if re.match(r"(Portal:|Page \d+ of \d+|https?://intenders)", text):
        p.alignment    = WD_ALIGN_PARAGRAPH.CENTER
        run.font.size  = Pt(8)
        run.font.color.rgb = RGBColor(0x80, 0x80, 0x80)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 4 – Page content parser  (table-aware)
# ══════════════════════════════════════════════════════════════════════════════

def add_page_content(doc: Document, page_text: str, has_table: bool = True):
    """
    Parse Qwen's transcription and write structured content to *doc*.

    When has_table=False, pipe-table and field-value detection are skipped
    entirely so they cannot fire on text-only pages.
    """
    lines = page_text.split("\n")
    i, n  = 0, len(lines)

    fv_title: str | None = None
    fv_lines: list[str] = []

    def flush_fv():
        nonlocal fv_title, fv_lines
        if fv_lines and has_table:
            add_fv_table(doc, fv_lines, title=fv_title)
        elif fv_lines:
            # On text-only page, write FV pairs as normal lines
            for l in fv_lines:
                _add_normal(doc, l)
        fv_title = None
        fv_lines = []

    while i < n:
        line    = lines[i]
        stripped = line.strip()

        # ── 1. Pipe-table  (only on table pages) ──────────────────────
        if has_table and _is_table_line(stripped):
            flush_fv()
            tbl_lines = []
            while i < n and _is_table_line(lines[i].strip()):
                tbl_lines.append(lines[i].strip())
                i += 1
            add_markdown_table(doc, tbl_lines)
            continue

        # ── 2. Field-value accumulation  (only on table pages) ────────
        if has_table and _is_fv_line(stripped):
            fv_lines.append(stripped)
            i += 1
            continue

        if fv_lines:
            if stripped == "":          # blank line inside FV block: wait
                i += 1
                continue
            flush_fv()                  # non-FV line ends the block

        if stripped == "":
            i += 1
            continue

        # ── 3. Centered title  {center}…{/center} ─────────────────────
        cm = re.match(r"^\{center\}(.*)\{/center\}$", stripped)
        if cm:
            _add_centered(doc, cm.group(1).strip())
            i += 1
            continue

        # ── 4. Section heading  ## … ───────────────────────────────────
        if stripped.startswith("## ") or stripped.startswith("# "):
            heading_text = stripped.lstrip("#").strip()
            # Look-ahead: if next non-blank is FV, use this as FV title
            if has_table:
                j = i + 1
                while j < n and not lines[j].strip():
                    j += 1
                if j < n and _is_fv_line(lines[j].strip()):
                    fv_title = heading_text
                    i += 1
                    continue
            _add_heading(doc, heading_text)
            i += 1
            continue

        # ── 5. Implicit FV-table title  (ALL-CAPS line + FV follows) ──
        if has_table and not fv_lines:
            upper_frac = sum(1 for c in stripped if c.isupper()) / max(len(stripped), 1)
            if len(stripped) <= 80 and upper_frac > 0.55:
                j = i + 1
                while j < n and not lines[j].strip():
                    j += 1
                if j < n and _is_fv_line(lines[j].strip()):
                    fv_title = stripped
                    i += 1
                    continue

        # ── 6. Normal text line ────────────────────────────────────────
        _add_normal(doc, line)
        i += 1

    flush_fv()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 5 – Generic post-processor  (no document-specific hardcodes)
# ══════════════════════════════════════════════════════════════════════════════

def _is_hallucination(text: str) -> bool:
    """
    Language-agnostic hallucination detection.
    Works for any document: Tamil G.O.s, English letters, mixed, etc.
    """
    t = text.strip()
    if not t or len(t) <= 2:
        return True

    # Markdown fences that leaked through
    if t.startswith("```"):
        return True

    n       = len(t)
    zwj     = t.count("\u200c")
    max_rep = max((t.count(c) for c in set(t) if c not in " \u200c"), default=0)

    # Excessive zero-width joiners
    if zwj >= 3:
        return True

    # Single character > 35% of line (character repetition artifact)
    if max_rep / n > 0.35:
        return True

    # Tamil vowel-sign saturation (real Tamil has consonants too)
    vowel_s = sum(
        1 for c in t
        if "\u0bbe" <= c <= "\u0bcd" or c in "\u0bc6\u0bc7\u0bc8\u0bca\u0bcb\u0bcc"
    )
    if vowel_s / n > 0.40:
        return True

    # Tamil chars mixed with many digits  (usually noise from scan)
    tamil  = sum(1 for c in t if "\u0b80" <= c <= "\u0bff")
    digits = sum(c.isdigit() for c in t)
    if tamil > 3 and digits > 6:
        return True

    # Gibberish: many random CAPS words mixed with Tamil
    caps_words = re.findall(r"\b[A-Z]{2,}\b", t)
    if tamil > 5 and len(caps_words) >= 4:
        return True

    # Tamil + slash-digits pattern  (signature-area noise)
    if tamil > 0 and re.search(r"\d+/\d+", t) and tamil < 10:
        return True

    return False


def _infer_alignment(text: str) -> WD_ALIGN_PARAGRAPH:
    """
    Infer paragraph alignment from content alone — no hardcoded strings.
    Works for any document language or topic.
    """
    t = text.strip()
    if not t:
        return WD_ALIGN_PARAGRAPH.LEFT

    # Footer / URL / page-number lines → LEFT (small centred handled in _add_normal)
    if re.match(r"(Portal:|https?://|Page \d+ of \d+)", t):
        return WD_ALIGN_PARAGRAPH.LEFT

    # Short ALL-CAPS lines → CENTER  (titles, org names, section banners)
    if len(t) <= 60:
        upper = sum(1 for c in t if c.isupper())
        alpha = sum(1 for c in t if c.isalpha()) or 1
        if upper / alpha > 0.55:
            return WD_ALIGN_PARAGRAPH.CENTER

    # Short parenthetical subtitles  "(Two Cover System)"  → CENTER
    if len(t) <= 55 and t.startswith("(") and t.endswith(")"):
        return WD_ALIGN_PARAGRAPH.CENTER

    # Signature-block lines: "Sd/-", "Executive Officer" etc. → CENTER
    if re.match(r"^(Sd/[-–]?|[A-Z][a-z]+ [A-Z][a-z]+)$", t) and len(t) <= 40:
        return WD_ALIGN_PARAGRAPH.CENTER

    # Everything else → LEFT
    return WD_ALIGN_PARAGRAPH.LEFT


def postprocess_docx(path: str) -> str:
    """
    Generic post-processor — works on output from ANY document.

    Steps:
      1. Strip markdown fences and hard noise paragraphs.
      2. Remove hallucinated paragraphs.
      3. Infer and apply correct alignment.
    """
    doc  = Document(path)
    body = doc.element.body

    # Step 1 + 2: collect paragraphs to remove
    to_remove = []
    for p in doc.paragraphs:
        t = p.text.strip()
        # Hard noise patterns
        if (t.startswith("```") or
                re.fullmatch(r"\d{6,}", t) or
                t in ("—", "–", "-", "\\")):
            to_remove.append(p)
        elif _is_hallucination(t):
            to_remove.append(p)

    for p in to_remove:
        p._element.getparent().remove(p._element)

    # Step 3: fix alignment
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        p.alignment = _infer_alignment(t)

    doc.save(path)
    print(f"  Post-processed: removed {len(to_remove)} noise paragraph(s).")
    return path


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 6 – Document-level processing
# ══════════════════════════════════════════════════════════════════════════════

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"}


def _page_image_from_pdf(pdf_page, scale: float = 600/72) -> tuple[Image.Image, str]:
    """Render one PDF page to a PIL Image; return (image, tmp_path)."""
    pix       = pdf_page.get_pixmap(matrix=fitz.Matrix(scale, scale))
    img_bytes = pix.tobytes("png")
    image     = Image.open(io.BytesIO(img_bytes))
    tmp       = "page_render_tmp.png"
    image.save(tmp)
    return image, tmp


def process_document(input_path: str) -> str:
    """
    Universal entry point. Accepts:
      • PDF   (.pdf)
      • Image (.png / .jpg / .jpeg / .tif / .tiff / .bmp)

    Returns the path to the saved .docx file.
    """
    ext = Path(input_path).suffix.lower()
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    out_name = (
        Path(OUTPUT_DIR)
        / f"reconstructed_{datetime.now():%Y%m%d_%H%M%S}.docx"
    )

    doc = Document()

    if ext == ".pdf":
        _process_pdf_to_doc(input_path, doc)
    elif ext in IMAGE_EXTS:
        _process_image_to_doc(input_path, doc)
    else:
        raise ValueError(
            f"Unsupported file type '{ext}'. "
            f"Supported: .pdf, {', '.join(sorted(IMAGE_EXTS))}"
        )

    doc.save(str(out_name))
    # postprocess_docx(str(out_name))
    print(f"\n✓ Saved: {out_name}")
    return str(out_name)


def _process_pdf_to_doc(pdf_path: str, doc: Document):
    pdf        = fitz.open(pdf_path)
    total      = len(pdf)
    full_text  = ""

    for page_num in range(total):
        print(f"\n── Page {page_num + 1}/{total} ──")
        _, img_path = _page_image_from_pdf(pdf[page_num])

        try:
            page_text, has_table = process_image(img_path)
        finally:
            if os.path.exists(img_path):
                os.remove(img_path)

        if page_text == "BLANK_PAGE":
            continue

        add_page_content(doc, page_text, has_table=has_table)

        if page_num < total - 1:
            doc.add_page_break()

        full_text += f"\n\n===== PAGE {page_num + 1} =====\n\n{page_text}"


def _process_image_to_doc(image_path: str, doc: Document):
    print(f"\n── Single image: {image_path} ──")
    page_text, has_table = process_image(image_path)
    if page_text != "BLANK_PAGE":
        add_page_content(doc, page_text, has_table=has_table)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 7 – Legacy helpers  (kept for backward compatibility with Flask routes)
# ══════════════════════════════════════════════════════════════════════════════

def process_pdf(pdf_path: str) -> str:
    """Backward-compatible wrapper — calls process_document()."""
    return process_document(pdf_path)


def save_text(text: str, filename: str):
    with open(filename, "w", encoding="utf-8") as f:
        f.write(text)
    print(f"Saved: {filename}")


def save_docx(text: str, filename: str | None = None) -> str:
    """
    Rebuild DOCX from a pre-extracted '===== PAGE N =====' delimited string.
    Used when the caller already has OCR text and just wants a new DOCX.
    """
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    if filename is None:
        filename = str(
            Path(OUTPUT_DIR) / f"reconstructed_{datetime.now():%Y%m%d_%H%M%S}.docx"
        )
    doc   = Document()
    pages = text.split("===== PAGE ")
    first = True
    for page in pages:
        if not page.strip():
            continue
        content = re.sub(r"^\d+\s*=====\s*\n*", "", page, count=1)
        if not first:
            doc.add_page_break()
        # For pre-extracted text we don't know if there was a table;
        # let the parser detect pipe lines defensively (has_table=True).
        add_page_content(doc, content, has_table=True)
        first = False
    doc.save(filename)
    postprocess_docx(filename)
    print(f"Saved: {filename}")
    return filename


# ── CLI ────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        print("Usage: python ocr_pipeline_v2.py <input.pdf|input.png|...>")
        sys.exit(1)
    process_document(sys.argv[1])



















# """
# Universal PDF → DOCX OCR pipeline.

# Works with ANY input PDF (Tamil, English, mixed, government forms, letters,
# tables, plain text pages) without being hardcoded to a specific document.

# Key design decisions
# ────────────────────
# 1. page_has_table()   – computer-vision check on every page BEFORE calling
#                         Qwen.  Tables activate only when lines actually exist.
# 2. Two Qwen prompts   – TABLE prompt  : strict markdown-pipe output only
#                         TEXT  prompt  : plain structured text, no pipe syntax
#                         This prevents Qwen from hallucinating "|" on text-only
#                         pages and prevents it from writing prose on table pages.
# 3. add_page_content() – parser is still unified; it handles both modes because
#                         even a table page may have header text above the table.
# 4. postprocess_docx() – generic noise/hallucination removal; the document-
#                         specific hardcodes (_CENTER_EXACT, steps 3-5) have
#                         been removed so the post-processor works on any doc.
# 5. process_document() – accepts .pdf, .png, .jpg, .jpeg, .tif, .tiff so the
#                         pipeline is truly universal.
# """

# import os
# import io
# import re
# import fitz
# import cv2
# import numpy as np
# import pytesseract

# from datetime import datetime
# from pathlib import Path
# from PIL import Image

# from docx import Document
# from docx.shared import Pt, RGBColor
# from docx.enum.text import WD_ALIGN_PARAGRAPH
# from docx.enum.table import WD_TABLE_ALIGNMENT
# from docx.oxml import OxmlElement
# from docx.oxml.ns import qn
# from ollama import Client

# # ── Configuration ──────────────────────────────────────────────────────────
# pytesseract.pytesseract.tesseract_cmd = (
#     r"C:\Program Files\Tesseract-OCR\tesseract.exe"
# )

# client = Client(host="http://10.4.32.58:11434")
# MODEL_NAME = "qwen2.5vl:7b"

# OUTPUT_DIR = "static/output"


# # ══════════════════════════════════════════════════════════════════════════════
# # SECTION 1 – Image helpers
# # ══════════════════════════════════════════════════════════════════════════════

# def preprocess_image(image_path: str) -> str:
#     """Denoise + greyscale for Tesseract; returns path to processed image."""
#     img = cv2.imread(image_path)
#     if img is None:
#         raise FileNotFoundError(f"Cannot open: {image_path}")
#     gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

#     gray = cv2.fastNlMeansDenoising(gray)

#     gray = cv2.createCLAHE(
#         clipLimit=2.0,
#         tileGridSize=(8,8)
#     ).apply(gray)

#     gray = cv2.adaptiveThreshold(
#         gray,
#         255,
#         cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
#         cv2.THRESH_BINARY,
#         31,
#         11
#     )
#     out = "processed_tmp.png"
#     cv2.imwrite(out, gray)
#     return out


# def is_blank_page(image_path: str, threshold: float = 0.003) -> bool:
#     img = cv2.imread(image_path, 0)
#     if img is None:
#         return True
#     _, thresh = cv2.threshold(img, 240, 255, cv2.THRESH_BINARY_INV)
#     ratio = cv2.countNonZero(thresh) / (img.shape[0] * img.shape[1])
#     print(f"  Ink ratio: {ratio:.5f}")
#     return ratio < threshold


# def page_has_table(image_path: str) -> bool:
#     """
#     Returns True if the page image contains ruled table lines.

#     Uses morphological line detection — horizontal AND vertical lines must
#     both be present (a real table has both); a ruled horizontal separator
#     line alone does not qualify.
#     """
#     img = cv2.imread(image_path, 0)
#     if img is None:
#         return False
#     h, w = img.shape
#     _, thresh = cv2.threshold(img, 200, 255, cv2.THRESH_BINARY_INV)

#     hk = cv2.getStructuringElement(cv2.MORPH_RECT, (max(40, w // 15), 1))
#     vk = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(40, h // 20)))
#     horiz = cv2.morphologyEx(thresh, cv2.MORPH_OPEN, hk, iterations=2)
#     vert  = cv2.morphologyEx(thresh, cv2.MORPH_OPEN, vk, iterations=2)

#     # Need BOTH horizontal and vertical lines overlapping
#     mask = cv2.add(horiz, vert)
#     cnts, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

#     for c in cnts:
#         x, y, bw, bh = cv2.boundingRect(c)
#         if bw > w * 0.20 and bh > h * 0.02:
#             return True
#     return False


# # ══════════════════════════════════════════════════════════════════════════════
# # SECTION 2 – OCR (Tesseract + Qwen)
# # ══════════════════════════════════════════════════════════════════════════════

# def extract_with_tesseract(image_path: str) -> str:
#     image = Image.open(image_path)
#     return pytesseract.image_to_string(
#         image, lang="tam+eng", config="--oem 3 --psm 1"
#     ).strip()


# # ── Qwen prompt: TABLE page ────────────────────────────────────────────────
# _TABLE_PROMPT = """\
# You are a strict OCR engine for scanned documents containing tables.

# You are given a scanned page image and a reference OCR text (which may have errors).
# The IMAGE is the sole source of truth.

# OCR REFERENCE (may contain errors):
# {ocr_text}

# YOUR TASK: Transcribe EVERYTHING visible on the page, top to bottom.

# RULES:
# 1. Reproduce every TABLE as a GitHub-style markdown pipe table.
#    • Every row must start and end with |
#    • Include a separator row (|---|---|) after the header row.
#    • Every row must have the SAME number of columns.
#    • Never convert table rows into plain text paragraphs.
# 2. For centered titles/headings, wrap them: {{center}}TEXT{{/center}}
# 3. For bold section headings (not centered), prefix with: ## 
# 4. All other text → plain lines, one per line, exactly as shown.
# 5. Do NOT add markdown fences (``` or ```markdown).
# 6. Do NOT translate, summarize, correct spelling, or invent text.
# 7. Copy Tamil and English characters exactly as printed.

# Return ONLY the transcription. No commentary.
# """

# # ── Qwen prompt: TEXT-ONLY page ────────────────────────────────────────────
# _TEXT_PROMPT = """\
# You are a strict OCR engine for scanned text documents.

# You are given a scanned page image and a reference OCR text (which may have errors).
# The IMAGE is the sole source of truth.

# OCR REFERENCE (may contain errors):
# {ocr_text}

# YOUR TASK: Every visible Tamil and English character must appear exactly once.

# Never omit any line, even if it appears to be:
# - signature
# - footer
# - address
# - seal
# - page number
# - officer designation
# - government order reference

# If uncertain, copy the visible text exactly.

# Missing text is considered an error.

# RULES:
# 1. This page contains NO tables. Do NOT output any pipe (|) characters.
# 2. For centered titles/headings, wrap them: {{center}}TEXT{{/center}}
# 3. For bold/larger section headings (not centered), prefix with: ## 
# 4. Numbered/lettered list items → plain lines exactly as shown.
# 5. Preserve indentation using leading spaces.
# 6. Preserve paragraph breaks with a blank line between paragraphs.
# 7. Do NOT add markdown fences, bullets (*/-), or any extra symbols.
# 8. Do NOT translate, summarize, correct spelling, or invent text.
# 9. Copy Tamil and English characters exactly as printed.
# 10. Preserve page footer lines (e.g. "Page 1 of 5") exactly as shown.

# Return ONLY the transcription. No commentary.
# """


# def reconstruct_with_qwen(image_path: str, ocr_text: str, has_table: bool) -> str:
#     """Run Qwen on one page with the appropriate prompt."""
#     img = Image.open(image_path)
#     if max(img.size) > 2800:
#         img.thumbnail((2800, 2800))
#     tmp = "qwen_input_tmp.png"
#     img.save(tmp)

#     prompt_template = _TABLE_PROMPT if has_table else _TEXT_PROMPT
#     prompt = prompt_template.format(ocr_text=ocr_text)

#     try:
#         resp = client.chat(
#             model=MODEL_NAME,
#             messages=[{"role": "user", "content": prompt, "images": [tmp]}],
#             options={"temperature": 0, "num_predict": 12000, "num_ctx": 16384},
#         )
#         result = resp["message"]["content"]
#     finally:
#         if os.path.exists(tmp):
#             os.remove(tmp)

#     # Strip any accidental markdown fences Qwen adds despite instructions
#     result = re.sub(r"^```[a-z]*\n?", "", result, flags=re.MULTILINE)
#     result = re.sub(r"\n?```\s*$", "", result, flags=re.MULTILINE)
#     return result.strip()


# def process_image(image_path: str) -> tuple[str, bool]:
#     """
#     OCR one page image.
#     Returns (transcription_text, has_table).
#     Returns ("BLANK_PAGE", False) for blank pages.
#     """
#     if is_blank_page(image_path):
#         print("  → BLANK PAGE, skipping.")
#         return "BLANK_PAGE", False

#     has_table = page_has_table(image_path)
#     print(f"  → Table detected: {has_table}")

#     print("  → Preprocessing for Tesseract…")
#     processed = preprocess_image(image_path)
#     print("  → Running Tesseract…")
#     ocr_text = extract_with_tesseract(processed)
#     if os.path.exists(processed):
#         os.remove(processed)

#     print(f"  → Tesseract preview: {ocr_text[:120].strip()!r}")
#     print("  → Running Qwen…")
#     final_text = reconstruct_with_qwen(image_path, ocr_text, has_table)
#     return final_text, has_table


# # ══════════════════════════════════════════════════════════════════════════════
# # SECTION 3 – DOCX writers
# # ══════════════════════════════════════════════════════════════════════════════

# PAGE_W_DXA = 9360  # A4 usable width ≈ 6.5" × 1440 DXA


# def _set_table_borders(table):
#     tbl  = table._tbl
#     tblPr = tbl.tblPr
#     borders = OxmlElement("w:tblBorders")
#     for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
#         el = OxmlElement(f"w:{edge}")
#         el.set(qn("w:val"),   "single")
#         el.set(qn("w:sz"),    "4")
#         el.set(qn("w:space"), "0")
#         el.set(qn("w:color"), "000000")
#         borders.append(el)
#     tblPr.append(borders)


# def _shade_cell(cell, fill: str = "D9D9D9"):
#     tcPr = cell._tc.get_or_add_tcPr()
#     shd  = OxmlElement("w:shd")
#     shd.set(qn("w:val"),   "clear")
#     shd.set(qn("w:color"), "auto")
#     shd.set(qn("w:fill"),  fill)
#     tcPr.append(shd)


# def _set_col_widths(table, widths: list[int]):
#     tbl    = table._tbl
#     grid   = OxmlElement("w:tblGrid")
#     for w in widths:
#         gc = OxmlElement("w:gridCol")
#         gc.set(qn("w:w"), str(w))
#         grid.append(gc)
#     ex = tbl.find(qn("w:tblGrid"))
#     if ex is not None:
#         tbl.remove(ex)
#     tbl.insert(list(tbl).index(tbl.find(qn("w:tblPr"))) + 1, grid)
#     for row in table.rows:
#         for i, cell in enumerate(row.cells):
#             tcPr = cell._tc.get_or_add_tcPr()
#             tcW  = OxmlElement("w:tcW")
#             tcW.set(qn("w:w"),    str(widths[i]))
#             tcW.set(qn("w:type"), "dxa")
#             ex2 = tcPr.find(qn("w:tcW"))
#             if ex2 is not None:
#                 tcPr.remove(ex2)
#             tcPr.append(tcW)


# def _col_widths_for(n_cols: int) -> list[int]:
#     """Return proportional column widths for the most common column counts."""
#     presets = {
#         2: [0.38, 0.62],
#         3: [0.35, 0.05, 0.60],
#         4: [0.07, 0.18, 0.40, 0.35],
#     }
#     fracs = presets.get(n_cols, [1 / n_cols] * n_cols)
#     return [int(PAGE_W_DXA * f) for f in fracs]


# def _is_table_line(line: str) -> bool:
#     s = line.strip()
#     return s.startswith("|") and s.endswith("|") and s.count("|") >= 3


# def _is_separator_row(line: str) -> bool:
#     cells = [c.strip() for c in line.strip().strip("|").split("|")]
#     return all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c)


# def _parse_row(line: str) -> list[str]:
#     return [c.strip() for c in line.strip().strip("|").split("|")]


# def _write_cell(cell, text: str, bold: bool = False,
#                 size_pt: int = 9, fill: str | None = None):
#     for p in cell.paragraphs:
#         p.clear()
#     p   = cell.paragraphs[0]
#     run = p.add_run(text)
#     run.bold      = bold
#     run.font.size = Pt(size_pt)
#     p.alignment   = WD_ALIGN_PARAGRAPH.LEFT
#     if fill:
#         _shade_cell(cell, fill)


# def add_markdown_table(doc: Document, table_lines: list[str]):
#     """Build a Word table from consecutive markdown pipe-table lines."""
#     data = [_parse_row(l) for l in table_lines if not _is_separator_row(l)]
#     if not data:
#         return

#     n_cols = max(len(r) for r in data)
#     for r in data:
#         while len(r) < n_cols:
#             r.append("")

#     widths = _col_widths_for(n_cols)
#     table  = doc.add_table(rows=len(data), cols=n_cols)
#     table.alignment = WD_TABLE_ALIGNMENT.LEFT
#     table.autofit   = False
#     _set_table_borders(table)
#     _set_col_widths(table, widths)

#     for ri, row_vals in enumerate(data):
#         for ci, val in enumerate(row_vals):
#             _write_cell(
#                 table.cell(ri, ci), val,
#                 bold=(ri == 0),
#                 fill=("D9D9D9" if ri == 0 else None),
#             )
#     doc.add_paragraph("")


# # ── Field : Value table (fallback when Qwen outputs key–value prose) ───────
# _FV_RE = re.compile(
#     r"^(.+?)\s{2,}(.+)$"
#     r"|"
#     r"^(.+?)\s*[:\u2013\u2014]\s*(.+)$"
# )


# def _is_fv_line(line: str) -> bool:
#     s = line.strip()
#     if not s or _is_table_line(s):
#         return False
#     if re.match(r"(Portal:|https?://|Page \d+ of \d+)", s):
#         return False
#     if re.match(r"^\d+\.\d+\s+", s):   # sub-section heading
#         return False
#     if re.match(r"^\d+[\.\)]\s", s):   # numbered list item
#         return False
#     m = _FV_RE.match(s)
#     if not m:
#         return False
#     field = (m.group(1) or m.group(3) or "").strip()
#     return len(field) <= 60


# def _split_fv(line: str) -> tuple[str, str]:
#     s = line.strip()
#     m = re.match(r"^(.+?)\s*[:\u2013\u2014]\s*(.+)$", s)
#     if m:
#         return m.group(1).strip(), m.group(2).strip()
#     m = re.match(r"^(.+?)\s{2,}(.+)$", s)
#     if m:
#         return m.group(1).strip(), m.group(2).strip()
#     return s, ""


# def add_fv_table(doc: Document, lines: list[str], title: str | None = None):
#     """2-column Field | Value table, with an optional merged header row."""
#     pairs   = [_split_fv(l) for l in lines]
#     n_rows  = len(pairs) + (1 if title else 0)
#     widths  = [int(PAGE_W_DXA * 0.38), int(PAGE_W_DXA * 0.62)]

#     table = doc.add_table(rows=n_rows, cols=2)
#     table.alignment = WD_TABLE_ALIGNMENT.LEFT
#     table.autofit   = False
#     _set_table_borders(table)
#     _set_col_widths(table, widths)

#     offset = 0
#     if title:
#         hdr = table.rows[0]
#         c0  = hdr.cells[0].merge(hdr.cells[1])
#         for p in c0.paragraphs:
#             p.clear()
#         p   = c0.paragraphs[0]
#         run = p.add_run(title)
#         run.bold      = True
#         run.font.size = Pt(10)
#         p.alignment   = WD_ALIGN_PARAGRAPH.CENTER
#         _shade_cell(c0, "BFBFBF")
#         offset = 1

#     for i, (field, value) in enumerate(pairs):
#         row = table.rows[i + offset]
#         _write_cell(row.cells[0], field)
#         _write_cell(row.cells[1], value)

#     doc.add_paragraph("")


# # ── Paragraph writers ──────────────────────────────────────────────────────

# def _add_centered(doc: Document, text: str):
#     p   = doc.add_paragraph()
#     run = p.add_run(text)
#     run.bold      = True
#     run.font.size = Pt(11)
#     p.alignment   = WD_ALIGN_PARAGRAPH.CENTER


# def _add_heading(doc: Document, text: str):
#     """Bold, slightly larger, left-aligned section heading."""
#     p   = doc.add_paragraph()
#     run = p.add_run(text)
#     run.bold      = True
#     run.font.size = Pt(12)
#     p.paragraph_format.space_before = Pt(8)
#     p.paragraph_format.space_after  = Pt(4)


# def _add_normal(doc: Document, line: str):
#     stripped = line.rstrip("\n")
#     leading  = len(stripped) - len(stripped.lstrip(" "))
#     text     = stripped.strip()

#     if not text:
#         doc.add_paragraph("")
#         return

#     p   = doc.add_paragraph()
#     run = p.add_run(text)
#     run.font.size = Pt(10)

#     # numbered list → hanging indent
#     if re.match(r"^\d+[\.\)]\s", text):
#         p.paragraph_format.left_indent       = Pt(24)
#         p.paragraph_format.first_line_indent = Pt(-18)
#     elif leading > 2:
#         p.paragraph_format.left_indent = Pt(min(leading, 60) * 1.0)

#     # footer lines → small grey centered
#     if re.match(r"(Portal:|Page \d+ of \d+|https?://intenders)", text):
#         p.alignment    = WD_ALIGN_PARAGRAPH.CENTER
#         run.font.size  = Pt(8)
#         run.font.color.rgb = RGBColor(0x80, 0x80, 0x80)


# # ══════════════════════════════════════════════════════════════════════════════
# # SECTION 4 – Page content parser  (table-aware)
# # ══════════════════════════════════════════════════════════════════════════════

# def add_page_content(doc: Document, page_text: str, has_table: bool = True):
#     """
#     Parse Qwen's transcription and write structured content to *doc*.

#     When has_table=False, pipe-table and field-value detection are skipped
#     entirely so they cannot fire on text-only pages.
#     """
#     lines = page_text.split("\n")
#     i, n  = 0, len(lines)

#     fv_title: str | None = None
#     fv_lines: list[str] = []

#     def flush_fv():
#         nonlocal fv_title, fv_lines
#         if fv_lines and has_table:
#             add_fv_table(doc, fv_lines, title=fv_title)
#         elif fv_lines:
#             # On text-only page, write FV pairs as normal lines
#             for l in fv_lines:
#                 _add_normal(doc, l)
#         fv_title = None
#         fv_lines = []

#     while i < n:
#         line    = lines[i]
#         stripped = line.strip()

#         # ── 1. Pipe-table  (only on table pages) ──────────────────────
#         if has_table and _is_table_line(stripped):
#             flush_fv()
#             tbl_lines = []
#             while i < n and _is_table_line(lines[i].strip()):
#                 tbl_lines.append(lines[i].strip())
#                 i += 1
#             add_markdown_table(doc, tbl_lines)
#             continue

#         # ── 2. Field-value accumulation  (only on table pages) ────────
#         if has_table and _is_fv_line(stripped):
#             fv_lines.append(stripped)
#             i += 1
#             continue

#         if fv_lines:
#             if stripped == "":          # blank line inside FV block: wait
#                 i += 1
#                 continue
#             flush_fv()                  # non-FV line ends the block

#         if stripped == "":
#             i += 1
#             continue

#         # ── 3. Centered title  {center}…{/center} ─────────────────────
#         cm = re.match(r"^\{center\}(.*)\{/center\}$", stripped)
#         if cm:
#             _add_centered(doc, cm.group(1).strip())
#             i += 1
#             continue

#         # ── 4. Section heading  ## … ───────────────────────────────────
#         if stripped.startswith("## ") or stripped.startswith("# "):
#             heading_text = stripped.lstrip("#").strip()
#             # Look-ahead: if next non-blank is FV, use this as FV title
#             if has_table:
#                 j = i + 1
#                 while j < n and not lines[j].strip():
#                     j += 1
#                 if j < n and _is_fv_line(lines[j].strip()):
#                     fv_title = heading_text
#                     i += 1
#                     continue
#             _add_heading(doc, heading_text)
#             i += 1
#             continue

#         # ── 5. Implicit FV-table title  (ALL-CAPS line + FV follows) ──
#         if has_table and not fv_lines:
#             upper_frac = sum(1 for c in stripped if c.isupper()) / max(len(stripped), 1)
#             if len(stripped) <= 80 and upper_frac > 0.55:
#                 j = i + 1
#                 while j < n and not lines[j].strip():
#                     j += 1
#                 if j < n and _is_fv_line(lines[j].strip()):
#                     fv_title = stripped
#                     i += 1
#                     continue

#         # ── 6. Normal text line ────────────────────────────────────────
#         _add_normal(doc, line)
#         i += 1

#     flush_fv()


# # ══════════════════════════════════════════════════════════════════════════════
# # SECTION 5 – Generic post-processor  (no document-specific hardcodes)
# # ══════════════════════════════════════════════════════════════════════════════

# def _is_hallucination(text: str) -> bool:
#     """
#     Language-agnostic hallucination detection.
#     Works for any document: Tamil G.O.s, English letters, mixed, etc.
#     """
#     t = text.strip()
#     if not t or len(t) <= 2:
#         return True

#     # Markdown fences that leaked through
#     if t.startswith("```"):
#         return True

#     n       = len(t)
#     zwj     = t.count("\u200c")
#     max_rep = max((t.count(c) for c in set(t) if c not in " \u200c"), default=0)

#     # Excessive zero-width joiners
#     if zwj >= 3:
#         return True

#     # Single character > 35% of line (character repetition artifact)
#     if max_rep / n > 0.35:
#         return True

#     # Tamil vowel-sign saturation (real Tamil has consonants too)
#     vowel_s = sum(
#         1 for c in t
#         if "\u0bbe" <= c <= "\u0bcd" or c in "\u0bc6\u0bc7\u0bc8\u0bca\u0bcb\u0bcc"
#     )
#     if vowel_s / n > 0.40:
#         return True

#     # Tamil chars mixed with many digits  (usually noise from scan)
#     tamil  = sum(1 for c in t if "\u0b80" <= c <= "\u0bff")
#     digits = sum(c.isdigit() for c in t)
#     if tamil > 3 and digits > 6:
#         return True

#     # Gibberish: many random CAPS words mixed with Tamil
#     caps_words = re.findall(r"\b[A-Z]{2,}\b", t)
#     if tamil > 5 and len(caps_words) >= 4:
#         return True

#     # Tamil + slash-digits pattern  (signature-area noise)
#     if tamil > 0 and re.search(r"\d+/\d+", t) and tamil < 10:
#         return True

#     return False


# def _infer_alignment(text: str) -> WD_ALIGN_PARAGRAPH:
#     """
#     Infer paragraph alignment from content alone — no hardcoded strings.
#     Works for any document language or topic.
#     """
#     t = text.strip()
#     if not t:
#         return WD_ALIGN_PARAGRAPH.LEFT

#     # Footer / URL / page-number lines → LEFT (small centred handled in _add_normal)
#     if re.match(r"(Portal:|https?://|Page \d+ of \d+)", t):
#         return WD_ALIGN_PARAGRAPH.LEFT

#     # Short ALL-CAPS lines → CENTER  (titles, org names, section banners)
#     if len(t) <= 60:
#         upper = sum(1 for c in t if c.isupper())
#         alpha = sum(1 for c in t if c.isalpha()) or 1
#         if upper / alpha > 0.55:
#             return WD_ALIGN_PARAGRAPH.CENTER

#     # Short parenthetical subtitles  "(Two Cover System)"  → CENTER
#     if len(t) <= 55 and t.startswith("(") and t.endswith(")"):
#         return WD_ALIGN_PARAGRAPH.CENTER

#     # Signature-block lines: "Sd/-", "Executive Officer" etc. → CENTER
#     if re.match(r"^(Sd/[-–]?|[A-Z][a-z]+ [A-Z][a-z]+)$", t) and len(t) <= 40:
#         return WD_ALIGN_PARAGRAPH.CENTER

#     # Everything else → LEFT
#     return WD_ALIGN_PARAGRAPH.LEFT


# def postprocess_docx(path: str) -> str:
#     """
#     Generic post-processor — works on output from ANY document.

#     Steps:
#       1. Strip markdown fences and hard noise paragraphs.
#       2. Remove hallucinated paragraphs.
#       3. Infer and apply correct alignment.
#     """
#     doc  = Document(path)
#     body = doc.element.body

#     # Step 1 + 2: collect paragraphs to remove
#     to_remove = []
#     for p in doc.paragraphs:
#         t = p.text.strip()
#         # Hard noise patterns
#         if (t.startswith("```") or
#                 re.fullmatch(r"\d{6,}", t) or
#                 t in ("—", "–", "-", "\\")):
#             to_remove.append(p)
#         elif _is_hallucination(t):
#             to_remove.append(p)

#     for p in to_remove:
#         p._element.getparent().remove(p._element)

#     # Step 3: fix alignment
#     for p in doc.paragraphs:
#         t = p.text.strip()
#         if not t:
#             continue
#         p.alignment = _infer_alignment(t)

#     doc.save(path)
#     print(f"  Post-processed: removed {len(to_remove)} noise paragraph(s).")
#     return path


# # ══════════════════════════════════════════════════════════════════════════════
# # SECTION 6 – Document-level processing
# # ══════════════════════════════════════════════════════════════════════════════

# IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"}


# def _page_image_from_pdf(pdf_page, scale: float = 3.0) -> tuple[Image.Image, str]:
#     """Render one PDF page to a PIL Image; return (image, tmp_path)."""
#     pix       = pdf_page.get_pixmap(matrix=fitz.Matrix(scale, scale))
#     img_bytes = pix.tobytes("png")
#     image     = Image.open(io.BytesIO(img_bytes))
#     tmp       = "page_render_tmp.png"
#     image.save(tmp)
#     return image, tmp


# def process_document(input_path: str) -> str:
#     """
#     Universal entry point. Accepts:
#       • PDF   (.pdf)
#       • Image (.png / .jpg / .jpeg / .tif / .tiff / .bmp)

#     Returns the path to the saved .docx file.
#     """
#     ext = Path(input_path).suffix.lower()
#     os.makedirs(OUTPUT_DIR, exist_ok=True)
#     out_name = (
#         Path(OUTPUT_DIR)
#         / f"reconstructed_{datetime.now():%Y%m%d_%H%M%S}.docx"
#     )

#     doc = Document()

#     if ext == ".pdf":
#         _process_pdf_to_doc(input_path, doc)
#     elif ext in IMAGE_EXTS:
#         _process_image_to_doc(input_path, doc)
#     else:
#         raise ValueError(
#             f"Unsupported file type '{ext}'. "
#             f"Supported: .pdf, {', '.join(sorted(IMAGE_EXTS))}"
#         )

#     doc.save(str(out_name))
#     # postprocess_docx(str(out_name))
#     print(f"\n✓ Saved: {out_name}")
#     return str(out_name)


# def _process_pdf_to_doc(pdf_path: str, doc: Document):
#     pdf        = fitz.open(pdf_path)
#     total      = len(pdf)
#     full_text  = ""

#     for page_num in range(total):
#         print(f"\n── Page {page_num + 1}/{total} ──")
#         _, img_path = _page_image_from_pdf(pdf[page_num])

#         try:
#             page_text, has_table = process_image(img_path)
#         finally:
#             if os.path.exists(img_path):
#                 os.remove(img_path)

#         if page_text == "BLANK_PAGE":
#             continue

#         add_page_content(doc, page_text, has_table=has_table)

#         if page_num < total - 1:
#             doc.add_page_break()

#         full_text += f"\n\n===== PAGE {page_num + 1} =====\n\n{page_text}"


# def _process_image_to_doc(image_path: str, doc: Document):
#     print(f"\n── Single image: {image_path} ──")
#     page_text, has_table = process_image(image_path)
#     if page_text != "BLANK_PAGE":
#         add_page_content(doc, page_text, has_table=has_table)


# # ══════════════════════════════════════════════════════════════════════════════
# # SECTION 7 – Legacy helpers  (kept for backward compatibility with Flask routes)
# # ══════════════════════════════════════════════════════════════════════════════

# def process_pdf(pdf_path: str) -> str:
#     """Backward-compatible wrapper — calls process_document()."""
#     return process_document(pdf_path)


# def save_text(text: str, filename: str):
#     with open(filename, "w", encoding="utf-8") as f:
#         f.write(text)
#     print(f"Saved: {filename}")


# def save_docx(text: str, filename: str | None = None) -> str:
#     """
#     Rebuild DOCX from a pre-extracted '===== PAGE N =====' delimited string.
#     Used when the caller already has OCR text and just wants a new DOCX.
#     """
#     os.makedirs(OUTPUT_DIR, exist_ok=True)
#     if filename is None:
#         filename = str(
#             Path(OUTPUT_DIR) / f"reconstructed_{datetime.now():%Y%m%d_%H%M%S}.docx"
#         )
#     doc   = Document()
#     pages = text.split("===== PAGE ")
#     first = True
#     for page in pages:
#         if not page.strip():
#             continue
#         content = re.sub(r"^\d+\s*=====\s*\n*", "", page, count=1)
#         if not first:
#             doc.add_page_break()
#         # For pre-extracted text we don't know if there was a table;
#         # let the parser detect pipe lines defensively (has_table=True).
#         add_page_content(doc, content, has_table=True)
#         first = False
#     doc.save(filename)
#     postprocess_docx(filename)
#     print(f"Saved: {filename}")
#     return filename


# # ── CLI ────────────────────────────────────────────────────────────────────
# if __name__ == "__main__":
#     import sys
#     if len(sys.argv) < 2:
#         print("Usage: python ocr_pipeline_v2.py <input.pdf|input.png|...>")
#         sys.exit(1)
#     process_document(sys.argv[1])
