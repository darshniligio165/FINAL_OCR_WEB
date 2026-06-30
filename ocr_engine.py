import os
import io
import fitz
import cv2
import pytesseract
from datetime import datetime

from PIL import Image
# from pdf2image import convert_from_path
from docx import Document
from ollama import Client

# ==================================================
# TESSERACT
# ==================================================

pytesseract.pytesseract.tesseract_cmd = (
    "/opt/homebrew/bin/tesseract"
)
# ==================================================
# OLLAMA
# ==================================================

client = Client(
    host="http://10.4.32.58:11434"
)

MODEL_NAME = "qwen2.5vl:7b"

# ==================================================
# PREPROCESS IMAGE
# ==================================================

def preprocess_image(image_path):

    img = cv2.imread(image_path)

    if img is None:
        raise Exception(
            f"Cannot open image: {image_path}"
        )

    gray = cv2.cvtColor(
        img,
        cv2.COLOR_BGR2GRAY
    )

    gray = cv2.GaussianBlur(
        gray,
        (3, 3),
        0
    )
    gray = cv2.fastNlMeansDenoising(
        gray,
        None,
        10,
        7,
        21
    )

    processed_path = "processed.png"

    cv2.imwrite(
        processed_path,
        gray
    )

    return processed_path


# ==================================================
# TESSERACT OCR
# ==================================================

def extract_with_tesseract(image_path):

    image = Image.open(image_path)

    text = pytesseract.image_to_string(
        image,
        lang="tam+eng",
        config="--oem 3 --psm 1"
    )

    return text.strip()


# ==================================================
# QWEN RECONSTRUCTION
# ==================================================

def reconstruct_with_qwen(
    image_path,
    ocr_text
):

    img = Image.open(image_path)

    if (
        img.size[0] > 2800
        or
        img.size[1] > 2800
    ):
        img.thumbnail(
            (2800, 2800)
        )

    resized_path = "resized.png"

    img.save(
        resized_path,
    )

    prompt = f"""
You are an OCR verification and transcription engine.

You are given:

1. A scanned document image.
2. OCR text extracted from that image.

The IMAGE is the primary source of truth.
The OCR text is provided only as a reference and may contain many mistakes.

OCR TEXT:

{ocr_text}

Your task is to transcribe the page exactly as it appears in the image.

Instructions:

* Read the page from top to bottom.
* Compare the OCR with the image.
* If OCR differs from the image, always trust the image.
* Copy every visible word.
* Preserve headings.
* Preserve paragraphs.
* Preserve numbering.
* Preserve bullet points.
* Preserve punctuation.
* Preserve tables.
* Preserve page numbers.
* Preserve names, addresses, dates and amounts exactly.
* Preserve Tamil and English text exactly as shown.
* Preserve line breaks whenever possible.
* Do NOT summarize.
* Do NOT rewrite sentences.
* Do NOT simplify.
* Do NOT improve grammar.
* Do NOT translate.
* Do NOT invent missing text.
* Do NOT omit any visible text.

Return ONLY the complete transcription of the page.


Do not explain.
"""

    response = client.chat(
        model=MODEL_NAME,
        messages=[
            {
                "role": "user",
                "content": prompt,
                "images": [resized_path]
            }
        ],
        options={
            "temperature": 0,
            "num_predict": 12000,
            "num_ctx":16384
        }
    )

    result = response[
        "message"
    ]["content"]

    if os.path.exists(
        resized_path
    ):
        os.remove(
            resized_path
        )

    return result


def is_blank_page(image_path):

    img = cv2.imread(image_path, 0)

    _, thresh = cv2.threshold(
        img,
        240,
        255,
        cv2.THRESH_BINARY_INV
    )

    non_white_pixels = cv2.countNonZero(thresh)

    total_pixels = img.shape[0] * img.shape[1]

    ratio = non_white_pixels / total_pixels

    print(
        f"Text Ratio: {ratio:.5f}"
    )

    return ratio < 0.003


# ==================================================
# IMAGE OCR
# ==================================================

def process_image(image_path):

    if is_blank_page(image_path):

        print("BLANK PAGE DETECTED")

        return "BLANK_PAGE"


    print(
        "\nPreprocessing..."
    )

    processed = preprocess_image(
        image_path
    )

    print(
        "Running Tesseract..."
    )

    ocr_text = extract_with_tesseract(
        processed
    )

    print(
        "\nOCR Preview:\n"
    )

    print(
        ocr_text[:1000]
    )

    print(
        "\nRunning Qwen..."
    )

    final_text = reconstruct_with_qwen(
        image_path,
        ocr_text
    )

    if os.path.exists(
        processed
    ):
        os.remove(
            processed
        )

    return final_text


# ==================================================
# PDF OCR
# ==================================================

def process_pdf(pdf_path):

    pdf = fitz.open(pdf_path)

    doc = Document()

    full_text = ""

    for page_num in range(len(pdf)):

        page = pdf[page_num]

        pix = page.get_pixmap(
            matrix=fitz.Matrix(4,4)
        )

        img_bytes = pix.tobytes("png")

        image = Image.open(
            io.BytesIO(img_bytes)
        )

        image_path = f"page_{page_num+1}.png"

        image.save(image_path)

        print(
            f"\nProcessing Page {page_num+1}/{len(pdf)}"
        )

        page_text = process_image(
            image_path
        )

        if page_text == "BLANK_PAGE":

            print(
                f"Skipping blank page {page_num+1}"
            )

            os.remove(image_path)

            continue

        # ------------------------------------
        # Add page to DOCX
        # ------------------------------------

        doc.add_paragraph(page_text)

        if page_num < len(pdf) - 1:
            doc.add_page_break()

        # ------------------------------------

        full_text += (
            f"\n\n===== PAGE {page_num+1} =====\n\n"
        )

        full_text += page_text

        os.remove(image_path)

    doc_name = "static/output/reconstructed.docx"
    doc.save(doc_name)

    print(f"\nDOCX Saved: {doc_name}")

    return full_text

# ==================================================
# SAVE TXT
# ==================================================

def save_text(
    text,
    filename
):

    with open(
        filename,
        "w",
        encoding="utf-8"
    ) as f:

        f.write(text)

    print(
        f"\nSaved: {filename}"
    )


# ==================================================
# SAVE DOCX
# ==================================================

from docx import Document

def save_docx(text, filename):

    doc = Document()

    pages = text.split("===== PAGE ")

    for page in pages:

        if not page.strip():
            continue

        doc.add_paragraph(page.strip())

        # Create Word page break
        doc.add_page_break()

    doc.save(filename)

    print(f"Saved: {filename}")

