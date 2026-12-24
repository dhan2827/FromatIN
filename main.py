import os
import json
import uuid
import shutil
from io import BytesIO
from fastapi import FastAPI, File, UploadFile, Form, HTTPException
from fastapi.responses import FileResponse, JSONResponse
from fastapi.background import BackgroundTasks
from pypdf import PdfReader
from google import genai
from google.genai import types

from formatter import rapihin_dokumen

app = FastAPI(title="FormatIn API")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "temp_files")
os.makedirs(UPLOAD_DIR, exist_ok=True)

DEFAULT_ATURAN = {
    "kertas": {"lebar_cm": 21.0, "tinggi_cm": 29.7},
    "margin_cm": {"top": 4.0, "bottom": 3.0, "left": 4.0, "right": 3.0},
    "tipografi": {
        "font_utama": "Times New Roman",
        "ukuran_font_isi_pt": 12,
        "ukuran_font_bab_pt": 14,
        "ukuran_font_subbab_pt": 12,
        "ukuran_font_caption_pt": 10,
        "ukuran_font_tabel_pt": 10,
        "perataan_isi": "justify"
    },
    "spasi_dan_jarak": {
        "spasi_isi": 1.5,
        "spasi_judul_bab_dan_subbab": 1.0,
        "spasi_tabel": 1.0,
        "jarak_bab_ke_subbab_pt": 18,
        "indent_paragraf_cm": 1.27
    },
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
        "nomor_halaman": any(k in ins for k in [
            "nomor halaman", "no halaman", "no hlaman", "no hlm", "halaman",
            "page number", "penomoran", "romawi", "footer"
        ]),
        "daftar_isi": any(k in ins for k in [
            "daftar isi", "dafar isi", "toc", "table of contents"
        ]),
        "daftar_pustaka": True if not ins else ("daftar pustaka" in ins or "hanging" in ins or "referensi" in ins or True),
        "kapital_ejaan": True if not ins else ("kapital" in ins or "ejaan" in ins or "huruf besar" in ins or True),
    }


def proses_instruksi_dengan_gemini(instruksi: str, aturan_dasar: dict) -> tuple[dict, dict]:
    """Gunakan Gemini untuk menerjemahkan instruksi khusus bebas ke opsi_tambahan + update aturan."""
    opsi = parse_instruksi_khusus(instruksi)
    if not (instruksi or "").strip():
        return opsi, aturan_dasar

    api_key = os.getenv("GEMINI_API_KEY", "").strip()
    if not api_key:
        print("[DEBUG] GEMINI_API_KEY kosong, pakai parser manual.")
        return opsi, aturan_dasar

    prompt = f"""
Kamu adalah parser instruksi pemformatan dokumen Word (.docx).
Diberikan instruksi bebas dari user dan aturan format saat ini (JSON).
Ubah instruksi user tersebut menjadi JSON valid SAJA tanpa markdown dengan struktur persis ini:
{{
  "opsi_tambahan": {{
    "nomor_halaman": true/false,
    "daftar_isi": true/false,
    "daftar_pustaka": true/false,
    "kapital_ejaan": true/false
  }},
  "aturan": {json.dumps(aturan_dasar)}
}}

Aturan:
- Jika user meminta nomor halaman / romawi / angka -> set nomor_halaman: true. Jika menolak -> false.
- Jika user meminta daftar isi / TOC -> set daftar_isi: true. Jika menolak -> false.
- Jika user meminta ubah font, ukuran font bab/subbab/isi/tabel/caption, margin, atau spasi -> ubah angkanya di dalam object "aturan".
- Jika tidak disebut di instruksi, biarkan nilai bawaan dari JSON di atas.

Instruksi user: "{instruksi}"
"""
    try:
        client = genai.Client(api_key=api_key)
        resp = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=prompt,
            config=types.GenerateContentConfig(response_mime_type="application/json")
        )
        hasil = json.loads(resp.text)
        if isinstance(hasil.get("opsi_tambahan"), dict):
            opsi.update(hasil["opsi_tambahan"])
        if isinstance(hasil.get("aturan"), dict):
            aturan_dasar = hasil["aturan"]
    except Exception as e:
        print(f"Fallback instruksi manual (Gemini error): {e}")

    return opsi, aturan_dasar


@app.get("/")
def read_index():
    index_path = os.path.join(BASE_DIR, "index.html")
    if os.path.exists(index_path):
        return FileResponse(index_path, media_type="text/html")
    return JSONResponse({"status": "ok", "message": "FormatIn API aktif"})


@app.post("/ekstrak")
async def ekstrak_panduan(file_pdf: UploadFile = File(...)):
    """Ekstrak aturan format penulisan dari PDF panduan kampus memakai Gemini API."""
    if not file_pdf.filename.lower().endswith(".pdf"):
        return JSONResponse({"status": "error", "message": "File harus berformat PDF."}, status_code=400)

    api_key = os.getenv("GEMINI_API_KEY", "").strip()
    if not api_key:
        return JSONResponse(
            {"status": "error", "message": "GEMINI_API_KEY belum di-set di file .env VPS."},
            status_code=500
        )

    try:
        raw_bytes = await file_pdf.read()
        reader = PdfReader(BytesIO(raw_bytes))
        teks_pdf = "\n".join((page.extract_text() or "") for page in reader.pages[:25])

        prompt = f"""
Ekstrak aturan format penulisan karya ilmiah/skripsi dari teks panduan kampus berikut menjadi JSON valid SAJA tanpa markdown atau penjelasan tambahan.
Gunakan struktur key persis seperti ini (isi dengan angka default di bawah jika tidak disebutkan di teks):
{{
  "kertas": {{"lebar_cm": 21.0, "tinggi_cm": 29.7}},
  "margin_cm": {{"top": 4.0, "bottom": 3.0, "left": 4.0, "right": 3.0}},
  "tipografi": {{
    "font_utama": "Times New Roman",
    "ukuran_font_isi_pt": 12,
    "ukuran_font_bab_pt": 14,
    "ukuran_font_subbab_pt": 12,
    "ukuran_font_caption_pt": 10,
    "ukuran_font_tabel_pt": 10,
    "perataan_isi": "justify"
  }},
  "spasi_dan_jarak": {{
    "spasi_isi": 1.5,
    "spasi_judul_bab_dan_subbab": 1.0,
    "spasi_tabel": 1.0,
    "jarak_bab_ke_subbab_pt": 18,
    "indent_paragraf_cm": 1.27
  }},
  "judul_bab_dan_subbab": {{"bab_posisi": "center"}}
}}

Teks panduan:
{teks_pdf[:18000]}
"""
        client = genai.Client(api_key=api_key)
        resp = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=prompt,
            config=types.GenerateContentConfig(response_mime_type="application/json")
        )
        aturan = json.loads(resp.text)
        return JSONResponse({"status": "ok", "aturan": aturan})
    except Exception as e:
        return JSONResponse({"status": "error", "message": str(e)}, status_code=500)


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

        opsi_tambahan, aturan = proses_instruksi_dengan_gemini(instruksi_khusus, aturan)
        print(f"[DEBUG] instruksi_khusus='{instruksi_khusus}' | opsi_tambahan={opsi_tambahan}")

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