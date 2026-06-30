import os

folders = [
    "templates",
    "static",
    "static/css",
    "static/js",
    "static/uploads",
    "static/output",
    "ocr",
    "temp"
]

files = [
    "app.py",
    "requirements.txt",
    "templates/index.html",
    "static/css/style.css",
    "static/js/app.js",
    "static/js/pdf_viewer.js",
    "static/js/word_viewer.js",
    "ocr/__init__.py",
    "ocr/extractor.py",
    "ocr/reconstruct.py",
    "ocr/document_builder.py"
]

for folder in folders:
    os.makedirs(folder, exist_ok=True)

for file in files:
    if not os.path.exists(file):
        open(file, "w", encoding="utf-8").close()

print("✅ OCR Project structure created successfully!")