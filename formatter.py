import re
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pdf_parser import proses_panduan_pdf

def atur_style_word(doc: Document, aturan: dict):
    """Atur style bawaan Word supaya Heading 1/2/3 & Normal bisa dipakai buat Daftar Isi otomatis."""
    typo = aturan.get("tipografi", {})
    spasi_cfg = aturan.get("spasi_dan_jarak", {})

    font_nama = typo.get("font_utama") or "Times New Roman"
    font_isi = typo.get("ukuran_font_isi_pt") or 12
    spasi_isi = spasi_cfg.get("spasi_isi") or 1.5
    indent_cm = spasi_cfg.get("indent_paragraf_cm") or 1.27

    # Style Normal (Paragraf Isi)
    normal = doc.styles["Normal"]
    normal.font.name = font_nama
    normal.font.size = Pt(font_isi)
    normal.paragraph_format.line_spacing = spasi_isi
    normal.paragraph_format.space_before = Pt(spasi_cfg.get("space_before_paragraf_pt") or 0)
    normal.paragraph_format.space_after = Pt(spasi_cfg.get("space_after_paragraf_pt") or 0)
    normal.paragraph_format.first_line_indent = Cm(indent_cm)

    # Style Heading 1 (BAB)
    h1 = doc.styles["Heading 1"]
    h1.font.name = font_nama
    h1.font.size = Pt(font_isi)
    h1.font.bold = True
    h1.font.color.rgb = None  # Ikut warna hitam default
    h1.paragraph_format.line_spacing = spasi_cfg.get("spasi_judul_bab_dan_subbab") or 1.0
    h1.paragraph_format.space_before = Pt(0)
    h1.paragraph_format.space_after = Pt(24)  # Jarak ke isi
    h1.paragraph_format.first_line_indent = Cm(0)

    # Style Heading 2 (Sub-bab: 1.1)
    h2 = doc.styles["Heading 2"]
    h2.font.name = font_nama
    h2.font.size = Pt(font_isi)
    h2.font.bold = True
    h2.font.color.rgb = None
    h2.paragraph_format.line_spacing = spasi_cfg.get("spasi_judul_bab_dan_subbab") or 1.0
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    h2.paragraph_format.first_line_indent = Cm(0)

    # Style Heading 3 (Sub-subbab: 1.1.1)
    h3 = doc.styles["Heading 3"]
    h3.font.name = font_nama
    h3.font.size = Pt(font_isi)
    h3.font.bold = True
    h3.font.color.rgb = None
    h3.paragraph_format.line_spacing = spasi_cfg.get("spasi_judul_bab_dan_subbab") or 1.0
    h3.paragraph_format.space_before = Pt(6)
    h3.paragraph_format.space_after = Pt(6)
    h3.paragraph_format.first_line_indent = Cm(0)

def deteksi_level_paragraf(teks: str) -> str:
    """Klasifikasi sederhana baris teks: H1 (BAB), H2 (1.1), H3 (1.1.1), atau NORMAL."""
    bersih = teks.strip()
    if re.match(r"^(BAB\s+[IVX0-9]+|PENDAHULUAN|DAFTAR PUSTAKA|DAFTAR ISI|ABSTRAK|KATA PENGANTAR)\b", bersih.upper()):
        return "H1"
    if re.match(r"^\d+\.\d+\.\d+\s+", bersih):
        return "H3"
    if re.match(r"^\d+\.\d+\s+", bersih):
        return "H2"
    return "NORMAL"

def rapihin_dokumen(input_path: str, output_path: str, aturan: dict):
    doc = Document(input_path)
    atur_style_word(doc, aturan)

    # 1. Atur Kertas & Margin
    kertas = aturan.get("kertas", {})
    margin = aturan.get("margin_cm", {})
    for section in doc.sections:
        section.page_width = Cm(kertas.get("lebar_cm") or 21.0)
        section.page_height = Cm(kertas.get("tinggi_cm") or 29.7)
        section.top_margin = Cm(margin.get("top") or 3.0)
        section.bottom_margin = Cm(margin.get("bottom") or 3.0)
        section.left_margin = Cm(margin.get("left") or 4.0)
        section.right_margin = Cm(margin.get("right") or 3.0)

    typo = aturan.get("tipografi", {})
    perataan = (typo.get("perataan_isi") or "justify").lower()
    align_isi = WD_ALIGN_PARAGRAPH.LEFT if "left" in perataan else WD_ALIGN_PARAGRAPH.JUSTIFY

    bab_cfg = aturan.get("judul_bab_dan_subbab", {})
    bab_center = (bab_cfg.get("bab_posisi") or "center").lower() == "center"
    font_nama = typo.get("font_utama") or "Times New Roman"
    font_isi = typo.get("ukuran_font_isi_pt") or 12

    # 2. Loop & Rapihin Paragraf
    for p in doc.paragraphs:
        teks = p.text.strip()
        if not teks:
            continue

        level = deteksi_level_paragraf(teks)

        if level == "H1":
            p.style = doc.styles["Heading 1"]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if bab_center else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.page_break_before = True
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)
                r.bold = True

        elif level == "H2":
            p.style = doc.styles["Heading 2"]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)
                r.bold = True

        elif level == "H3":
            p.style = doc.styles["Heading 3"]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)
                r.bold = True

        else:
            p.style = doc.styles["Normal"]
            p.alignment = align_isi
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)

    doc.save(output_path)
    print(f"Selesai! File rapi tersimpan dimport re
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from pdf_parser import proses_panduan_pdf

def atur_style_word(doc: Document, aturan: dict):
    """Atur style bawaan Word supaya Heading 1/2/3 & Normal bisa dipakai buat Daftar Isi otomatis."""
    typo = aturan.get("tipografi", {})
    spasi_cfg = aturan.get("spasi_dan_jarak", {})

    font_nama = typo.get("font_utama") or "Times New Roman"
    font_isi = typo.get("ukuran_font_isi_pt") or 12
    spasi_isi = spasi_cfg.get("spasi_isi") or 1.5
    indent_cm = spasi_cfg.get("indent_paragraf_cm") or 1.27

    # Style Normal (Paragraf Isi)
    normal = doc.styles["Normal"]
    normal.font.name = font_nama
    normal.font.size = Pt(font_isi)
    normal.paragraph_format.line_spacing = spasi_isi
    normal.paragraph_format.space_before = Pt(spasi_cfg.get("space_before_paragraf_pt") or 0)
    normal.paragraph_format.space_after = Pt(spasi_cfg.get("space_after_paragraf_pt") or 0)
    normal.paragraph_format.first_line_indent = Cm(indent_cm)

    # Style Heading 1 (BAB)
    h1 = doc.styles["Heading 1"]
    h1.font.name = font_nama
    h1.font.size = Pt(font_isi)
    h1.font.bold = True
    h1.font.color.rgb = None  # Ikut warna hitam default
    h1.paragraph_format.line_spacing = spasi_cfg.get("spasi_judul_bab_dan_subbab") or 1.0
    h1.paragraph_format.space_before = Pt(0)
    h1.paragraph_format.space_after = Pt(24)  # Jarak ke isi
    h1.paragraph_format.first_line_indent = Cm(0)

    # Style Heading 2 (Sub-bab: 1.1)
    h2 = doc.styles["Heading 2"]
    h2.font.name = font_nama
    h2.font.size = Pt(font_isi)
    h2.font.bold = True
    h2.font.color.rgb = None
    h2.paragraph_format.line_spacing = spasi_cfg.get("spasi_judul_bab_dan_subbab") or 1.0
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    h2.paragraph_format.first_line_indent = Cm(0)

    # Style Heading 3 (Sub-subbab: 1.1.1)
    h3 = doc.styles["Heading 3"]
    h3.font.name = font_nama
    h3.font.size = Pt(font_isi)
    h3.font.bold = True
    h3.font.color.rgb = None
    h3.paragraph_format.line_spacing = spasi_cfg.get("spasi_judul_bab_dan_subbab") or 1.0
    h3.paragraph_format.space_before = Pt(6)
    h3.paragraph_format.space_after = Pt(6)
    h3.paragraph_format.first_line_indent = Cm(0)

def bikin_sampul(doc: Document, aturan: dict, data_sampul: dict, path_logo: str = None):
    """
    Menyisipkan halaman sampul (Section 1) bersih di paling atas dokumen
    sesuai aturan JSON kampus, lalu memisahkan isi dengan Section Break.
    """
    if not data_sampul or not data_sampul.get("judul"):
        return

    cfg = aturan.get("sampul", {}) or {}
    tipo = aturan.get("tipografi", {}) or {}
    font_utama = tipo.get("font_utama") or "Times New Roman"

    ukuran_judul = float(cfg.get("ukuran_judul_pt") or 14)
    judul_kapital = cfg.get("judul_kapital", True)
    judul_bold = cfg.get("judul_bold", True)
    ukuran_logo_cm = float(cfg.get("ukuran_logo_cm") or 5.0)
    spasi_cover = float(cfg.get("spasi_cover") or 1.0)
    rata = WD_ALIGN_PARAGRAPH.CENTER if (cfg.get("rata_cover") or "center").lower() == "center" else WD_ALIGN_PARAGRAPH.LEFT

    # Pastikan cover nggak pakai nomor halaman
    sec_cover = doc.sections[0]
    sec_cover.different_first_page_header_footer = True

    urutan = cfg.get("urutan") or [
        "judul", "jenis_karya", "tujuan", "logo", "penulis", "institusi", "tahun"
    ]

    # Sisipkan di paling atas sebelum paragraf pertama dokumen asli
    anchor = doc.paragraphs[0] if doc.paragraphs else None

    def tambah_baris(teks, size_pt=12, bold=False, space_after=12):
        p = anchor.insert_paragraph_before("") if anchor else doc.add_paragraph()
        p.alignment = rata
        p.paragraph_format.line_spacing = spasi_cover
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.first_line_indent = Cm(0)
        run = p.add_run(teks)
        run.font.name = font_utama
        run.font.size = Pt(size_pt)
        run.bold = bold
        return p

    for bagian in urutan:
        if bagian == "judul" and data_sampul.get("judul"):
            teks = data_sampul["judul"].upper() if judul_kapital else data_sampul["judul"]
            tambah_baris(teks, size_pt=ukuran_judul, bold=judul_bold, space_after=18)

        elif bagian == "jenis_karya" and data_sampul.get("jenis_karya"):
            tambah_baris(data_sampul["jenis_karya"].upper(), size_pt=12, bold=True, space_after=12)

        elif bagian == "tujuan" and data_sampul.get("tujuan"):
            tambah_baris(data_sampul["tujuan"], size_pt=11, bold=False, space_after=24)

        elif bagian == "logo" and path_logo:
            p_logo = anchor.insert_paragraph_before("") if anchor else doc.add_paragraph()
            p_logo.alignment = rata
            p_logo.paragraph_format.space_before = Pt(12)
            p_logo.paragraph_format.space_after = Pt(28)
            p_logo.paragraph_format.first_line_indent = Cm(0)
            p_logo.add_run().add_picture(path_logo, width=Cm(ukuran_logo_cm))

        elif bagian == "penulis" and data_sampul.get("nama"):
            tambah_baris("Oleh:", size_pt=12, bold=False, space_after=6)
            tambah_baris(data_sampul["nama"].upper(), size_pt=12, bold=True, space_after=4)
            if data_sampul.get("nim"):
                tambah_baris(f"NIM/NPM. {data_sampul['nim']}", size_pt=12, bold=False, space_after=36)

        elif bagian == "institusi":
            for line in [data_sampul.get("prodi"), data_sampul.get("jurusan"), data_sampul.get("kampus")]:
                if line:
                    tambah_baris(line.upper(), size_pt=12, bold=True, space_after=4)

        elif bagian == "tahun" and data_sampul.get("tahun"):
            tambah_baris(str(data_sampul["tahun"]), size_pt=12, bold=True, space_after=0)

    # Tambah page break sebelum isi dokumen asli
    if anchor:
        p_break = anchor.insert_paragraph_before("")
        p_break.add_run().add_break()

def deteksi_level_paragraf(teks: str) -> str:
    """Klasifikasi sederhana baris teks: H1 (BAB), H2 (1.1), H3 (1.1.1), atau NORMAL."""
    bersih = teks.strip()
    if re.match(r"^(BAB\s+[IVX0-9]+|PENDAHULUAN|DAFTAR PUSTAKA|DAFTAR ISI|ABSTRAK|KATA PENGANTAR)\b", bersih.upper()):
        return "H1"
    if re.match(r"^\d+\.\d+\.\d+\s+", bersih):
        return "H3"
    if re.match(r"^\d+\.\d+\s+", bersih):
        return "H2"
    return "NORMAL"

def rapihin_dokumen(
    input_path: str,
    output_path: str,
    aturan: dict,
    data_sampul: dict = None,
    path_logo: str = None
):
    doc = Document(input_path)
    atur_style_word(doc, aturan)

    # 1. Atur Kertas & Margin
    kertas = aturan.get("kertas", {})
    margin = aturan.get("margin_cm", {})
    for section in doc.sections:
        section.page_width = Cm(kertas.get("lebar_cm") or 21.0)
        section.page_height = Cm(kertas.get("tinggi_cm") or 29.7)
        section.top_margin = Cm(margin.get("top") or 3.0)
        section.bottom_margin = Cm(margin.get("bottom") or 3.0)
        section.left_margin = Cm(margin.get("left") or 4.0)
        section.right_margin = Cm(margin.get("right") or 3.0)

    typo = aturan.get("tipografi", {})
    perataan = (typo.get("perataan_isi") or "justify").lower()
    align_isi = WD_ALIGN_PARAGRAPH.LEFT if "left" in perataan else WD_ALIGN_PARAGRAPH.JUSTIFY

    bab_cfg = aturan.get("judul_bab_dan_subbab", {})
    bab_center = (bab_cfg.get("bab_posisi") or "center").lower() == "center"
    font_nama = typo.get("font_utama") or "Times New Roman"
    font_isi = typo.get("ukuran_font_isi_pt") or 12

    # 2. Loop & Rapihin Paragraf Isi
    for p in doc.paragraphs:
        teks = p.text.strip()
        if not teks:
            continue

        level = deteksi_level_paragraf(teks)

        if level == "H1":
            p.style = doc.styles["Heading 1"]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if bab_center else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.page_break_before = True
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)
                r.bold = True

        elif level == "H2":
            p.style = doc.styles["Heading 2"]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)
                r.bold = True

        elif level == "H3":
            p.style = doc.styles["Heading 3"]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)
                r.bold = True

        else:
            p.style = doc.styles["Normal"]
            p.alignment = align_isi
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)

    # 3. Sisipkan halaman sampul di paling depan (jika user mengisi data sampul)
    if data_sampul and data_sampul.get("judul"):
        bikin_sampul(doc, aturan, data_sampul, path_logo)

    doc.save(output_path)
    print(f"Selesai! File rapi tersimpan di: {output_path}")

# --- TEST LANGSUNG DARI PDF PANDUAN → DOCX RAPI ---
if __name__ == "__main__":
    aturan = proses_panduan_pdf("panduan_kampus.pdf")
    rapihin_dokumen("contoh_berantakan.docx", "hasil_rapi_v2.docx", aturan)i: {output_path}")

# --- TEST LANGSUNG DARI PDF PANDUAN → DOCX RAPI ---
if __name__ == "__main__":
    aturan = proses_panduan_pdf("panduan_kampus.pdf")
    rapihin_dokumen("contoh_berantakan.docx", "hasil_rapi_v2.docx", aturan)