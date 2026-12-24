import re
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def bersihkan_spasi(teks: str) -> str:
    """Hapus spasi berlebih di tengah/ujung kalimat."""
    return re.sub(r"\s+", " ", teks).strip()


def kapital_awal_kalimat(teks: str) -> str:
    """Pastikan huruf pertama paragraf dan setelah tanda titik/tanya/seru kapital."""
    def ganti(match):
        return match.group(1) + match.group(2).upper()
    teks = teks.strip()
    if teks:
        teks = teks[0].upper() + teks[1:]
    teks = re.sub(r"([.!?]\s+)([a-z])", ganti, teks)
    teks = re.sub(r"\bindonesia\b", "Indonesia", teks)
    return teks


def format_title_case_subbab(teks: str) -> str:
    """Bikin '1.1 latar belakang' jadi '1.1 Latar Belakang'."""
    kata_kecil = {"dan", "di", "ke", "dari", "yang", "pada", "untuk", "dengan", "atau", "dalam"}
    bagian = teks.split(" ")
    hasil = []
    for i, k in enumerate(bagian):
        if i == 0:  # nomor subbab (misal 1.1)
            hasil.append(k)
        elif k.lower() in kata_kecil and i != 1:
            hasil.append(k.lower())
        else:
            hasil.append(k.capitalize())
    return " ".join(hasil)


def set_pg_num_type(section, fmt: str = "decimal", start: int = None):
    """Atur tipe nomor halaman Word: 'lowerRoman' (i, ii, iii) atau 'decimal' (1, 2, 3)."""
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:fmt"), fmt)
    if start is not None:
        pgNumType.set(qn("w:start"), str(start))


def isi_footer_nomor_halaman(section, font_nama: str = "Times New Roman", font_size: int = 11):
    """Isi footer tengah bawah dengan field PAGE asli Word."""
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.text = ""

    run = p.add_run()
    run.font.name = font_nama
    run.font.size = Pt(font_size)

    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")

    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = " PAGE "

    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")

    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")

    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def terapkan_nomor_halaman_romawi_dan_angka(
    doc: Document,
    font_nama: str = "Times New Roman",
    font_size: int = 11
):
    """
    Halaman sebelum BAB I -> Romawi kecil (i, ii, iii) mulai dari i.
    Mulai BAB I dan seterusnya -> Angka biasa (1, 2, 3) mulai dari 1.
    """
    idx_bab1 = None
    for i, p in enumerate(doc.paragraphs):
        t = bersihkan_spasi(p.text).upper()
        if re.match(r"^BAB\s+(I|1)\b", t):
            idx_bab1 = i
            break

    # Jika dokumen punya bagian sebelum BAB I, pisahkan section tepat sebelum BAB I
    if idx_bab1 is not None and idx_bab1 > 0:
        p_bab1 = doc.paragraphs[idx_bab1]
        p_bab1.paragraph_format.page_break_before = False
        new_section = doc.add_section(WD_SECTION_START.NEW_PAGE)

        # Pindahkan sectPr section break ke paragraf tepat sebelum BAB I
        prev_p = doc.paragraphs[idx_bab1 - 1]
        pPr = prev_p._p.get_or_add_pPr()
        pPr.append(doc.sections[0]._sectPr)

        # Salin ukuran kertas & margin ke section baru
        new_section.page_width = doc.sections[0].page_width
        new_section.page_height = doc.sections[0].page_height
        new_section.top_margin = doc.sections[0].top_margin
        new_section.bottom_margin = doc.sections[0].bottom_margin
        new_section.left_margin = doc.sections[0].left_margin
        new_section.right_margin = doc.sections[0].right_margin

        # Section 0 (halaman depan): Romawi kecil (i, ii, iii)
        set_pg_num_type(doc.sections[0], fmt="lowerRoman", start=1)
        isi_footer_nomor_halaman(doc.sections[0], font_nama, font_size)

        # Section 1 (BAB I dst): Angka (1, 2, 3)
        set_pg_num_type(new_section, fmt="decimal", start=1)
        isi_footer_nomor_halaman(new_section, font_nama, font_size)
    else:
        for s in doc.sections:
            set_pg_num_type(s, fmt="decimal", start=1)
            isi_footer_nomor_halaman(s, font_nama, font_size)


def sisipkan_field_daftar_isi(paragraph, font_nama: str = "Times New Roman", font_size: int = 12):
    """Menyisipkan field TOC otomatis Word tepat di bawah paragraf DAFTAR ISI."""
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)

    run_el = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), font_nama)
    rFonts.set(qn("w:hAnsi"), font_nama)
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(font_size * 2))
    rPr.append(sz)
    run_el.append(rPr)

    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")

    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = 'TOC \\o "1-3" \\h \\z \\u'

    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")

    t_placeholder = OxmlElement("w:t")
    t_placeholder.text = "[Klik kanan di Microsoft Word lalu pilih 'Update Field' untuk memperbarui Daftar Isi otomatis]"

    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")

    run_el.append(fldChar1)
    run_el.append(instrText)
    run_el.append(fldChar2)
    run_el.append(t_placeholder)
    run_el.append(fldChar3)

    new_p.append(run_el)


def atur_style_word(doc: Document, aturan: dict):
    typo = aturan.get("tipografi", {})
    spasi_cfg = aturan.get("spasi_dan_jarak", {})

    font_nama = typo.get("font_utama") or "Times New Roman"
    font_isi = typo.get("ukuran_font_isi_pt") or 12
    spasi_isi = spasi_cfg.get("spasi_isi") or 1.5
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
    h1.font.size = Pt(font_isi)
    h1.font.bold = True
    h1.font.color.rgb = None
    h1.paragraph_format.line_spacing = 1.0
    h1.paragraph_format.space_before = Pt(18)
    h1.paragraph_format.space_after = Pt(18)
    h1.paragraph_format.first_line_indent = Cm(0)

    h2 = doc.styles["Heading 2"]
    h2.font.name = font_nama
    h2.font.size = Pt(font_isi)
    h2.font.bold = True
    h2.font.color.rgb = None
    h2.paragraph_format.line_spacing = 1.0
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    h2.paragraph_format.first_line_indent = Cm(0)

    h3 = doc.styles["Heading 3"]
    h3.font.name = font_nama
    h3.font.size = Pt(font_isi)
    h3.font.bold = True
    h3.font.color.rgb = None
    h3.paragraph_format.line_spacing = 1.0
    h3.paragraph_format.space_before = Pt(8)
    h3.paragraph_format.space_after = Pt(4)
    h3.paragraph_format.first_line_indent = Cm(0)


def deteksi_level_paragraf(teks: str) -> str:
    bersih = teks.strip()
    if re.match(r"^(BAB\s+[IVX0-9]+|PENDAHULUAN|DAFTAR PUSTAKA|DAFTAR ISI|ABSTRAK|KATA PENGANTAR)\b", bersih.upper()):
        return "H1"
    if re.match(r"^\d+\.\d+\.\d+\s+", bersih):
        return "H3"
    if re.match(r"^\d+\.\d+\s+", bersih):
        return "H2"
    if re.match(r"^\d+\.\s+", bersih):
        return "LIST_NUMBER"
    return "NORMAL"


def rapihin_dokumen(
    input_path: str,
    output_path: str,
    aturan: dict,
    data_sampul: dict = None,
    path_logo: str = None,
    opsi_tambahan: dict = None
):
    if opsi_tambahan is None:
        opsi_tambahan = {}

    pakai_nomor_halaman = bool(opsi_tambahan.get("nomor_halaman", False))
    pakai_daftar_isi = bool(opsi_tambahan.get("daftar_isi", False))
    pakai_dapus = opsi_tambahan.get("daftar_pustaka", True)
    pakai_kapital = opsi_tambahan.get("kapital_ejaan", True)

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
    indent_cm = spasi_cfg.get("indent_paragraf_cm") or 1.27

    sedang_di_dapus = False
    sudah_ada_halaman_toc = False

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
            p.paragraph_format.space_after = Pt(18)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)
                r.bold = True

            if "DAFTAR ISI" in upper_t:
                sudah_ada_halaman_toc = True
                if pakai_daftar_isi:
                    sisipkan_field_daftar_isi(p, font_nama=font_nama, font_size=font_isi)

        elif level == "H2":
            p.text = format_title_case_subbab(teks_awal)
            p.style = doc.styles["Heading 2"]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)
                r.bold = True

        elif level == "H3":
            p.text = format_title_case_subbab(teks_awal)
            p.style = doc.styles["Heading 3"]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)
                r.bold = True

        elif sedang_di_dapus and pakai_dapus:
            p.text = teks_awal
            p.style = doc.styles["Normal"]
            p.alignment = align_isi
            # Hanging indent buat Daftar Pustaka
            p.paragraph_format.left_indent = Cm(1.27)
            p.paragraph_format.first_line_indent = Cm(-1.27)
            p.paragraph_format.space_after = Pt(8)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)

        elif level == "LIST_NUMBER":
            p.text = kapital_awal_kalimat(teks_awal) if pakai_kapital else teks_awal
            p.style = doc.styles["Normal"]
            p.alignment = align_isi
            # Hanging indent buat list bernomor (1. 2. 3.)
            p.paragraph_format.left_indent = Cm(0.75)
            p.paragraph_format.first_line_indent = Cm(-0.5)
            p.paragraph_format.space_after = Pt(4)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)

        else:
            p.text = kapital_awal_kalimat(teks_awal) if pakai_kapital else teks_awal
            p.style = doc.styles["Normal"]
            p.alignment = align_isi
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(indent_cm)
            p.paragraph_format.space_after = Pt(6)
            for r in p.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_isi)

    # Jika user minta daftar isi otomatis tapi dokumen belum punya heading DAFTAR ISI, taruh di awal
    if pakai_daftar_isi and not sudah_ada_halaman_toc and doc.paragraphs:
        first_p = doc.paragraphs[0]
        toc_title = first_p.insert_paragraph_before("DAFTAR ISI")
        toc_title.style = doc.styles["Heading 1"]
        toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER if bab_center else WD_ALIGN_PARAGRAPH.LEFT
        toc_title.paragraph_format.first_line_indent = Cm(0)
        for r in toc_title.runs:
            r.font.name = font_nama
            r.font.size = Pt(font_isi)
            r.bold = True
        sisipkan_field_daftar_isi(toc_title, font_nama=font_nama, font_size=font_isi)
        first_p.paragraph_format.page_break_before = True

    if pakai_nomor_halaman:
        terapkan_nomor_halaman_romawi_dan_angka(doc, font_nama=font_nama, font_size=max(10, font_isi - 1))

    doc.save(output_path)
    print(f"Selesai! File rapi tersimpan di: {output_path}")