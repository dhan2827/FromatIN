import os
import shutil
import json
import uuid
from fastapi import FastAPI, UploadFile, File, Form, BackgroundTasks
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse
from pdf_parser import proses_panduan_pdf
from formatter import rapihin_dokumen

app = FastAPI(title="FormatIn")

os.makedirs("temp_uploads", exist_ok=True)
os.makedirs("temp_outputs", exist_ok=True)

def hapus_banyak_file(paths: list):
    for p in paths:
        if p and os.path.exists(p):
            try:
                os.remove(p)
            except Exception as e:
                print(f"Gagal hapus {p}: {e}")

@app.get("/", response_class=HTMLResponse)
def halaman_utama():
    with open("index.html", "r", encoding="utf-8") as f:
        return f.read()

@app.post("/ekstrak")
async def ekstrak_pdf(file_pdf: UploadFile = File(...)):
    uid = uuid.uuid4().hex[:8]
    pdf_in = f"temp_uploads/preview_{uid}_{file_pdf.filename}"
    try:
        with open(pdf_in, "wb") as f:
            shutil.copyfileobj(file_pdf.file, f)
        aturan = proses_panduan_pdf(pdf_in)
        return JSONResponse(content={"status": "ok", "aturan": aturan})
    except Exception as e:
        return JSONResponse(status_code=400, content={"status": "error", "message": str(e)})
    finally:
        hapus_banyak_file([pdf_in])

@app.post("/proses")
async def proses_dokumen(
    background_tasks: BackgroundTasks,
    file_docx: UploadFile = File(...),
    file_pdf: UploadFile = File(None),
    aturan_manual_json: str = Form(None)
):
    uid = uuid.uuid4().hex[:8]
    docx_in = f"temp_uploads/{uid}_{file_docx.filename}"
    docx_out = f"temp_outputs/rapi_{uid}_{file_docx.filename}"
    pdf_in = None

    with open(docx_in, "wb") as f:
        shutil.copyfileobj(file_docx.file, f)

    try:
        # Prioritas: 1) JSON hasil preview/edit user -> 2) PDF langsung -> 3) Default
        if aturan_manual_json and aturan_manual_json.strip():
            aturan = json.loads(aturan_manual_json)
        elif file_pdf and file_pdf.filename:
            pdf_in = f"temp_uploads/{uid}_{file_pdf.filename}"
            with open(pdf_in, "wb") as f:
                shutil.copyfileobj(file_pdf.file, f)
            aturan = proses_panduan_pdf(pdf_in)
        else:
            aturan = {
                "kertas": {"lebar_cm": 21.0, "tinggi_cm": 29.7},
                "margin_cm": {"top": 4.0, "bottom": 3.0, "left": 4.0, "right": 3.0},
                "tipografi": {"font_utama": "Times New Roman", "ukuran_font_isi_pt": 12, "perataan_isi": "justify"},
                "spasi_dan_jarak": {"spasi_isi": 1.5, "spasi_judul_bab_dan_subbab": 1.0, "indent_paragraf_cm": 1.27},
                "judul_bab_dan_subbab": {"bab_posisi": "center"}
            }

        rapihin_dokumen(docx_in, docx_out, aturan)
    except Exception as e:
        # Kalau terjadi error di tengah proses, tetap bersihin file sementara
        hapus_banyak_file([docx_in, pdf_in, docx_out])
        return JSONResponse(status_code=500, content={"status": "error", "message": str(e)})

    # Daftarin semua file sementara untuk dihapus otomatis setelah download selesai dikirim
    background_tasks.add_task(hapus_banyak_file, [docx_in, pdf_in, docx_out])

    return FileResponse(
        path=docx_out,
        filename=f"rapi_{file_docx.filename}",
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        background=background_tasks
    )