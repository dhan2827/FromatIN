import os
import json
from dotenv import load_dotenv
from groq import Groq

load_dotenv()
client = Groq(api_key=os.getenv("GROQ_API_KEY"))

PROMPT_SISTEM = """
Kamu adalah ekstraktor aturan tata tulis karya ilmiah (skripsi/tesis/disertasi/KTI) yang sangat teliti.
Balas HANYA dengan JSON valid sesuai struktur yang diminta, tanpa basa-basi atau markdown.
Jika sebuah aturan tidak disebutkan di teks panduan, gunakan nilai null atau standar umum Indonesia yang wajar.
"""

def ekstrak_aturan_kampus(teks_panduan: str) -> dict:
    prompt = f"""
Ekstrak seluruh aturan tata tulis dan layout dokumen dari teks panduan berikut ke dalam JSON valid dengan struktur PERSIS seperti ini:

{{
  "nama_aturan": "string (nama kampus dan edisi panduan jika ada)",
  "sampul": {{
    "urutan": ["judul", "jenis_karya", "tujuan", "logo", "penulis", "institusi", "tahun"],
    "ukuran_judul_pt": 14,
    "judul_kapital": true,
    "judul_bold": true,
    "ukuran_logo_cm": 5.0,
    "spasi_cover": 1.0,
    "rata_cover": "center"
  }},
  "kertas": {{
    "ukuran": "A4",
    "lebar_cm": 21.0,
    "tinggi_cm": 29.7
  }},
  "margin_cm": {{
    "top": 3.0,
    "bottom": 3.0,
    "left": 4.0,
    "right": 3.0
  }},
  "tipografi": {{
    "font_utama": "Times New Roman",
    "ukuran_font_isi_pt": 12,
    "ukuran_font_tabel_gambar_pt": [10, 11],
    "perataan_isi": "left atau justify",
    "bahasa_asing_italic": true
  }},
  "spasi_dan_jarak": {{
    "spasi_isi": 1.5,
    "spasi_judul_bab_dan_subbab": 1.0,
    "spasi_abstrak": 1.0,
    "spasi_kutipan_panjang": 1.0,
    "spasi_tabel_dan_judul": 1.0,
    "spasi_daftar_pustaka": 1.0,
    "spasi_antar_pustaka": 2.0,
    "jarak_judul_bab_ke_isi_spasi": 4,
    "jarak_antar_tabel_gambar_dan_naskah_spasi": 3,
    "jarak_judul_tabel_gambar_ke_objek_spasi": 2,
    "indent_paragraf_cm": 1.27,
    "space_before_paragraf_pt": 0,
    "space_after_paragraf_pt": 0
  }},
  "judul_bab_dan_subbab": {{
    "jarak_judul_bab_dari_atas_kertas_cm": 6.0,
    "bab_kapital_semua": true,
    "bab_posisi": "center",
    "bab_bold_opsional": true,
    "subbab_format_huruf": "Title Case",
    "akhiri_dengan_titik": false,
    "pola_enumerasi": ["1.", "1.1", "1.1.1", "1.1.1.1", "a.", "b."]
  }},
  "penomoran_halaman": {{
    "bagian_awal_format": "romawi_kecil",
    "bagian_awal_posisi": "kanan_bawah",
    "halaman_isi_format": "angka_arab",
    "halaman_isi_posisi": "kanan_atas",
    "jarak_dari_tepi_kanan_cm": 3.0,
    "halaman_pertama_bab_nomor_disembunyikan": true,
    "halaman_pertama_bab_tetap_dihitung": true
  }},
  "tabel_dan_gambar": {{
    "judul_tabel_posisi": "atas_kiri",
    "judul_tabel_diakhiri_titik": false,
    "judul_gambar_posisi": "bawah_kiri_atau_tengah_jika_pendek",
    "judul_gambar_diakhiri_titik": true
  }},
  "abstrak": {{
    "maks_halaman": 2,
    "jarak_dari_atas_cm": 6.0
  }}
}}

Teks Panduan:
{teks_panduan}
"""
    response = client.chat.completions.create(
        model="openai/gpt-oss-120b",
        messages=[
            {"role": "system", "content": PROMPT_SISTEM},
            {"role": "user", "content": prompt}
        ],
        response_format={"type": "json_object"},
        temperature=0.05,
    )
    return json.loads(response.choices[0].message.content)

# --- TEST ---
if __name__ == "__main__":
    contoh = """
    Kertas A4 (21 x 29,7 cm), font Times New Roman 12 pt, isian tabel boleh 10 atau 11 pt.
    Margin bawah, atas, dan kanan 3 cm; kiri 4 cm. Sembir kanan tidak perlu rata.
    Spasi umum 1,5. Spasi tunggal untuk judul bab, subbab, kutipan, tabel, daftar pustaka, abstrak.
    Judul bab diketik 6 cm dari batas atas kertas, jarak judul bab ke isi 4 spasi.
    Nomor halaman di kanan atas 3 cm dari tepi kanan, halaman pertama bab tidak dicantumkan tapi dihitung.
    """
    hasil = ekstrak_aturan_kampus(contoh)
    print(json.dumps(hasil, indent=2))