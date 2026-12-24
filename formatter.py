import os
import re
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH


def bersihkan_spasi(teks: str) -> str:
    return re.sub(r"\s+", " ", teks).strip()


def kapital_awal_kalimat(teks: str) -> str:
    def ganti(match):
        return match.group(1) + match.group(2).upper()
    teks = teks.strip()
    if teks:
        teks = teks[0].upper() + teks[1:]
    teks = re.sub(r"([.!?]\s+)([a-z])", ganti, teks)
    teks = re.sub(r"\bindonesia\b", "Indonesia", teks)
    return teks


def format_title_case_subbab(teks: str) -> str:
    kata_kecil = {"dan", "di", "ke", "dari", "yang", "pada", "untuk", "dengan", "atau", "dalam"}
    bagian = teks.split(" ")
    hasil = []
    for i, k in enumerate(bagian):
        if i == 0:
            hasil.append(k)
        elif k.lower() in kata_kecil and i != 1:
            hasil.append(k.lower())
        else:
            hasil.append(k.capitalize())
    return " ".join(hasil)


def rapihin_sampul_bawaan(doc: Document, aturan: dict):
    """Rapikan teks sampul sebelum KATA PENGANTAR / ABSTRAK / DAFTAR ISI / BAB I."""
    sampul_cfg = aturan.get("sampul", {})
    typo = aturan.get("tipografi", {})
    font_nama = typo.get("font_utama") or "Times New Roman"
    font_judul = sampul_cfg.get("ukuran_font_judul_pt") or (typo.get("ukuran_font_bab_pt") or 14)
    font_isi = typo.get("ukuran_font_isi_pt") or 12

    batas_h1 = None
    for i, p in enumerate(doc.paragraphs):
        t = bersihkan_spasi(p.text).upper()
        if re.match(r"^(BAB\s+[IVX0-9]+|PENDAHULUAN|DAFTAR PUSTAKA|DAFTAR ISI|ABSTRAK|KATA PENGANTAR)\b", t):
            batas_h1 = i
            break

    if not batas_h1 or batas_h1 == 0:
        return

    for idx in range(batas_h1):
        p = doc.paragraphs[idx]
        if not bersihkan_spasi(p.text):
            continue
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.left_indent = Cm(0)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_after = Pt(6)
        ukuran = font_judul if idx == 0 else font_isi
        for r in p.runs:
            r.font.name = font_nama
            r.font.size = Pt(ukuran)
            r.bold = True


def atur_style_word(doc: Document, aturan: dict):
    typo = aturan.get("tipografi", {})
    spasi_cfg = aturan.get("spasi_dan_jarak", {})

    font_nama = typo.get("font_utama") or "Times New Roman"
    font_isi = typo.get("ukuran_font_isi_pt") or 12
    font_bab = typo.get("ukuran_font_bab_pt") or font_isi
    font_subbab = typo.get("ukuran_font_subbab_pt") or font_isi

    spasi_isi = spasi_cfg.get("spasi_isi") or 1.5
    spasi_judul = spasi_cfg.get("spasi_judul_bab_dan_subbab") or 1.0
    jarak_bab_subbab = spasi_cfg.get("jarak_bab_ke_subbab_pt") or 18
    indent_cm = spasi_cfg.get("indent_paragraf_cm") or 1.27

    normal = doc.styles["Normal"]
    normal.font.name = font_nama
    normal.font.size = Pt(font_isi)
    normal.paragraph_format.line_spacing = spasi_isi
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.first_line_indent = Cm(indent_cm)

    h1 = doc.styles["Heading 1"]
    h1.font.name = font_nama
    h1.font.size = Pt(font_bab)
    h1.font.bold = True
    h1.font.color.rgb = None
    h1.paragraph_format.line_spacing = spasi_judul
    h1.paragraph_format.space_before = Pt(18)
    h1.paragraph_format.space_after = Pt(jarak_bab_subbab)
    h1.paragraph_format.first_line_indent = Cm(0)

    h2 = doc.styles["Heading 2"]
    h2.font.name = font_nama
    h2.font.size = Pt(font_subbab)
    h2.font.bold = True
    h2.font.color.rgb = None
    h2.paragraph_format.line_spacing = spasi_judul
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    h2.paragraph_format.first_line_indent = Cm(0)

    h3 = doc.styles["Heading 3"]
    h3.font.name = font_nama
    h3.font.size = Pt(font_subbab)
    h3.font.bold = True
    h3.font.color.rgb = None
    h3.paragraph_format.line_spacing = spasi_judul
    h3.paragraph_format.space_before = Pt(8)
    h3.paragraph_format.space_after = Pt(4)
    h3.paragraph_format.first_line_indent = Cm(0)


def deteksi_level_paragraf(teks: str) -> str:
    bersih = teks.strip()
    upper = bersih.upper()
    if re.match(r"^(BAB\s+[IVX0-9]+|PENDAHULUAN|DAFTAR PUSTAKA|DAFTAR ISI|ABSTRAK|KATA PENGANTAR)\b", upper):
        return "H1"
    if re.match(r"^(GAMBAR|TABEL)\s+\d+(\.\d+)?", upper):
        return "CAPTION"
    if re.match(r"^\d+\.\d+\.\d+\s+", bersih):
        return "H3"
    if re.match(r"^\d+\.\d+\s+", bersih):
        return "H2"
    if re.match(r"^\d+\.\s+", bersih):
        return "LIST_NUMBER"
    return "NORMAL"


def rapihin_tabel(doc: Document, font_nama: str, font_tabel: int, spasi_tabel: float):
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    p.paragraph_format.line_spacing = spasi_tabel
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(2)
                    p.paragraph_format.first_line_indent = Cm(0)
                    for r in p.runs:
                        r.font.name = font_nama
                        r.font.size = Pt(font_tabel)


def rapihin_dokumen(input_path: str, output_path: str, aturan: dict):
    doc = Document(input_path)
    atur_style_word(doc, aturan)

    kertas = aturan.get("kertas", {})
    margin = aturan.get("margin_cm", {})
    for section in doc.sections:
        section.page_width = Cm(kertas.get("lebar_cm") or 21.0)
        section.page_height = Cm(kertas.get("tinggi_cm") or 29.7)
        section.top_margin = Cm(margin.get("top") or 4.0)
        section.bottom_margin = Cm(margin.get("bottom") or 3.0)
        section.left_margin = Cm(margin.get("left") or 4.0)
        section.right_margin = Cm(margin.get("right") or 3.0)

    typo = aturan.get("tipografi", {})
    spasi_cfg = aturan.get("spasi_dan_jarak", {})

    perataan = (typo.get("perataan_isi") or "justify").lower()
    align_isi = WD_ALIGN_PARAGRAPH.LEFT if "left" in perataan else WD_ALIGN_PARAGRAPH.JUSTIFY
    bab_center = (aturan.get("judul_bab_dan_subbab", {}).get("bab_posisi") or "center").lower() == "center"

    font_nama = typo.get("font_utama") or "Times New Roman"
    font_isi = typo.get("ukuran_font_isi_pt") or 12
    font_bab = typo.get("ukuran_font_bab_pt") or font_isi
    font_subbab = typo.get("ukuran_font_subbab_pt") or font_isi
    font_caption = typo.get("ukuran_font_caption_pt") or max(10, font_isi - 2)
    font_tabel = typo.get("ukuran_font_tabel_pt") or max(10, font_isi - 2)
    spasi_tabel = spasi_cfg.get("spasi_tabel") or 1.0
    jarak_bab_subbab = spasi_cfg.get("jarak_bab_ke_subbab_pt") or 18
    indent_cm = spasi_cfg.get("indent_paragraf_cm") or 1.27

    sedang_di_dapus = False

    for p in list(doc.paragraphs):
        teks_awal = bersihkan_spasi(p.text)
        if not teks_awal:
            continue

        level = deteksi_level_paragraf(teks_awal)

        if level == "H1":
            upper_t = teks_awal.upper()
            sedang_di_dapus = "DAFTAR PUSTAKA" in upper_t
            p.text = upper_t
            p.style = doc.styles["Heading 1"]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if bab_center else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.page_break_before = True
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(18)
            p.paragraph_format.space_after = Pt(jarak_bab_subbab)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_bab)
                r.bold = True

        elif level == "H2":
            p.text = format_title_case_subbab(teks_awal)
            p.style = doc.styles["Heading 2"]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_subbab)
                r.bold = True

        elif level == "H3":
            p.text = format_title_case_subbab(teks_awal)
            p.style = doc.styles["Heading 3"]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_subbab)
                r.bold = True

        elif level == "CAPTION":
            p.text = teks_awal
            p.style = doc.styles["Normal"]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_caption)
                r.bold = True

        elif sedang_di_dapus:
            p.text = teks_awal
            p.style = doc.styles["Normal"]
            p.alignment = align_isi
            p.paragraph_format.left_indent = Cm(1.27)
            p.paragraph_format.first_line_indent = Cm(-1.27)
            p.paragraph_format.space_after = Pt(8)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)

        elif level == "LIST_NUMBER":
            p.text = kapital_awal_kalimat(teks_awal)
            p.style = doc.styles["Normal"]
            p.alignment = align_isi
            p.paragraph_format.left_indent = Cm(0.75)
            p.paragraph_format.first_line_indent = Cm(-0.5)
            p.paragraph_format.space_after = Pt(4)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)

        else:
            p.text = kapital_awal_kalimat(teks_awal)
            p.style = doc.styles["Normal"]
            p.alignment = align_isi
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(indent_cm)
            p.paragraph_format.space_after = Pt(6)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)

    rapihin_tabel(doc, font_nama=font_nama, font_tabel=font_tabel, spasi_tabel=spasi_tabel)
    rapihin_sampul_bawaan(doc, aturan)

    doc.save(output_path)
    print(f"Selesai! File rapi tersimpan di: {output_path}")