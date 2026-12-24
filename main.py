import os
import json
import uuid
import shutil
from fastapi import FastAPI, File, UploadFile, Form, HTTPException
from fastapi.responses import FileResponse, JSONResponse
from fastapi.background import BackgroundTasks

from formatter import rapihin_dokumen

app = FastAPI(title="FormatIn API")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "temp_files")
os.makedirs(UPLOAD_DIR, exist_ok=True)

DEFAULT_ATURAN = {
    "kertas": {"lebar_cm": 21.0, "tinggi_cm": 29.7},
    "margin_cm": {"top": 4.0, "bottom": 3.0, "left": 4.0, "right": 3.0},
    "tipografi": {"font_utama": "Times New Roman", "ukuran_font_isi_pt": 12, "perataan_isi": "justify"},
    "spasi_dan_jarak": {"spasi_isi": 1.5, "spasi_judul_bab_dan_subbab": 1.0, "indent_paragraf_cm": 1.27},
    "judul_bab_dan_subbab": {"bab_posisi": "center"},
}


def hapus_file_aman(paths: list):
    for p in paths:
        try:
            if p and os.path.exists(p):
                os.remove(p)
        except Exception:
            pass


def parse_instruksi_khusus(teks: str) -> dict:
    ins = (teks or "").lower()
    return {
        "nomor_halaman": any(k in ins for k in ["nomor halaman", "page number", "penomoran halaman", "no halaman"]),
        "daftar_isi": any(k in ins for k in ["daftar isi", "toc", "table of contents"]),
        "daftar_pustaka": True if not ins else ("daftar pustaka" in ins or "hanging" in ins or "referensi" in ins or True),
        "kapital_ejaan": True if not ins else ("kapital" in ins or "ejaan" in ins or "huruf besar" in ins or True),
    }


@app.get("/")
def read_index():
    index_path = os.path.join(BASE_DIR, "index.html")
    if os.path.exists(index_path):
        return FileResponse(index_path, media_type="text/html")
    return JSONResponse({"status": "ok", "message": "FormatIn API aktif"})


@app.post("/ekstrak")
async def ekstrak_panduan(file_pdf: UploadFile = File(...)):
    """Endpoint fallback untuk pembacaan panduan kampus PDF."""
    if not file_pdf.filename.lower().endswith(".pdf"):
        return JSONResponse({"status": "error", "message": "File harus berformat PDF."}, status_code=400)
    return JSONResponse({"status": "ok", "aturan": DEFAULT_ATURAN})


@app.post("/proses")
async def proses_dokumen(
    background_tasks: BackgroundTasks,
    file_docx: UploadFile = File(...),
    file_pdf: UploadFile = File(None),
    aturan_manual_json: str = Form(""),
    instruksi_khusus: str = Form("")
):
    if not file_docx.filename or not file_docx.filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="File utama harus berformat .docx")

    job_id = str(uuid.uuid4())[:8]
    input_path = os.path.join(UPLOAD_DIR, f"{job_id}_in.docx")
    output_filename = f"rapi_{os.path.basename(file_docx.filename)}"
    output_path = os.path.join(UPLOAD_DIR, f"{job_id}_{output_filename}")

    try:
        with open(input_path, "wb") as f:
            shutil.copyfileobj(file_docx.file, f)

        aturan = dict(DEFAULT_ATURAN)
        if aturan_manual_json.strip():
            try:
                parsed = json.loads(aturan_manual_json)
                if isinstance(parsed, dict):
                    aturan = parsed
            except json.JSONDecodeError:
                pass

        opsi_tambahan = parse_instruksi_khusus(instruksi_khusus)

        rapihin_dokumen(
            input_path=input_path,
            output_path=output_path,
            aturan=aturan,
            opsi_tambahan=opsi_tambahan
        )

        background_tasks.add_task(hapus_file_aman, [input_path, output_path])
        return FileResponse(
            path=output_path,
            filename=output_filename,
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
    except Exception as e:
        hapus_file_aman([input_path, output_path])
        raise HTTPException(status_code=500, detail=f"Gagal memproses dokumen: {str(e)}")