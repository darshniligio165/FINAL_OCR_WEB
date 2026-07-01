from ocr_engine import process_pdf, process_image, save_docx
from fastapi import FastAPI, Request, UploadFile, File
from fastapi.responses import HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
import shutil
import os

app = FastAPI(title="OCR Reconstruction")

# Static files
app.mount("/static", StaticFiles(directory="static"), name="static")

# Templates
templates = Jinja2Templates(directory="templates")


@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    return templates.TemplateResponse(
        request=request,
        name="index.html",
        context={}
    )


@app.post("/upload")
async def upload_file(file: UploadFile = File(...)):

    upload_path = os.path.join("static/uploads", file.filename)

    with open(upload_path, "wb") as buffer:
        shutil.copyfileobj(file.file, buffer)

    return {
        "success": True,
        "filename": file.filename,
        "pdf_url": f"/static/uploads/{file.filename}"
    }

from pydantic import BaseModel

import fitz  # PyMuPDF
from pydantic import BaseModel

class OCRRequest(BaseModel):
    filename: str
from ocr_engine import process_pdf

@app.post("/process")
async def process(req: OCRRequest):

    file_path = f"static/uploads/{req.filename}"

    print("=" * 60)
    print("STARTING OCR")
    print("FILE:", file_path)

    try:

        extension = os.path.splitext(file_path)[1].lower()

   
        if extension == ".pdf":

            text = process_pdf(file_path)

        
        elif extension in [".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"]:

            text = process_image(file_path)

            # Save image OCR as DOCX too
            save_docx(
                text,
                "static/output/reconstructed.docx"
            )

        else:

            return {
                "success": False,
                "error": "Unsupported file type."
            }

        print("OCR FINISHED")
        print("=" * 60)

        return {
            "success": True,
            "text": text,
            "docx": "/static/output/reconstructed.docx"
        }

    except Exception as e:

        print("OCR ERROR:", e)

        return {
            "success": False,
            "error": str(e)
        }