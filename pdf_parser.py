import pymupdf
import json
from extractor import ekstrak_aturan_kampus

# Kata kunci yang biasanya muncul di bagian aturan tata tulis
KATA_KUNCI = [
    "margin", "batas tepi", "kertas", "a4",
    "spasi", "huruf", "font", "times new roman", "arial", "calibri",
    "inden", "indentasi", "paragraf", "alinea",
    "penomoran", "nomor halaman", "bab", "subbab"
]

def ekstrak_teks_relevan_dari_pdf(pdf_path: str, max_karakter: int = 12000) -> str:
    doc = pymupdf.open(pdf_path)
    potongan_relevan = []

    for nomor_halaman, page in enumerate(doc, start=1):
        teks = page.get_text("text")
        if not teks.strip():
            continue

        teks_kecil = teks.lower()
        # Hitung berapa banyak kata kunci yang cocok di halaman ini
        skor = sum(1 for kata in KATA_KUNCI if kata in teks_kecil)

        # Ambil halaman yang punya minimal 2 kata kunci biar nggak kebanyakan sampah
        if skor >= 2:
            potongan_relevan.append((skor, nomor_halaman, teks.strip()))

    doc.close()

    # Urutkan dari halaman yang paling banyak cocok kata kuncinya
    potongan_relevan.sort(key=lambda x: x[0], reverse=True)

    hasil_teks = ""
    for skor, hal, isi in potongan_relevan:
        blok = f"\n--- [Halaman {hal}] ---\n{isi}\n"
        if len(hasil_teks) + len(blok) > max_karakter:
            break
        hasil_teks += blok

    return hasil_teks.strip()

def proses_panduan_pdf(pdf_path: str) -> dict:
    print(f"Membaca dan menyaring PDF: {pdf_path}...")
    teks_ringkas = ekstrak_teks_relevan_dari_pdf(pdf_path)

    if not teks_ringkas:
        raise ValueError("Tidak ditemukan bagian aturan tata tulis di PDF tersebut.")

    print(f"Berhasil menyaring {len(teks_ringkas)} karakter relevan. Mengirim ke Groq...")
    return ekstrak_aturan_kampus(teks_ringkas)

# --- TEST ---
if __name__ == "__main__":
    # Ganti dengan nama file PDF panduan kampus lu buat ngetes
    nama_pdf = "panduan_kampus.pdf"

    try:
        aturan_json = proses_panduan_pdf(nama_pdf)
        print("\n=== HASIL EKSTRAKSI JSON ===")
        print(json.dumps(aturan_json, indent=2))
    except FileNotFoundError:
        print(f"File '{nama_pdf}' belum ada di folder FormatIn. Taruh 1 file PDF panduan dulu buat ngetes!")
    except Exception as e:
        print(f"Error: {e}")