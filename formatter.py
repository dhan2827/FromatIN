import copy
import os
import re
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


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


def aktifkan_auto_update_fields(doc: Document):
    """Paksa Microsoft Word otomatis update field PAGE & TOC saat file dibuka."""
    settings = doc.settings.element
    update_fields = settings.find(qn("w:updateFields"))
    if update_fields is None:
        update_fields = OxmlElement("w:updateFields")
        settings.append(update_fields)
    update_fields.set(qn("w:val"), "true")


def set_pg_num_type(section, fmt: str = "decimal", start: int = None):
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:fmt"), fmt)
    if start is not None:
        pgNumType.set(qn("w:start"), str(start))


def isi_footer_nomor_halaman(section, font_nama: str = "Times New Roman", font_size: int = 11):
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
    Menggunakan duplikasi sectPr valid di XML Word (bukan add_section).
    """
    idx_bab1 = None
    for i, p in enumerate(doc.paragraphs):
        t = bersihkan_spasi(p.text).upper()
        if re.match(r"^BAB\s+(I|1)\b", t):
            idx_bab1 = i
            break

    if idx_bab1 is not None and idx_bab1 > 0:
        p_bab1 = doc.paragraphs[idx_bab1]
        p_bab1.paragraph_format.page_break_before = False

        sect_akhir = doc.sections[-1]._sectPr
        sect_depan = copy.deepcopy(sect_akhir)

        sect_type = sect_depan.find(qn("w:type"))
        if sect_type is None:
            sect_type = OxmlElement("w:type")
            sect_depan.append(sect_type)
        sect_type.set(qn("w:val"), "nextPage")

        prev_p = doc.paragraphs[idx_bab1 - 1]
        pPr = prev_p._p.get_or_add_pPr()
        old_sect = pPr.find(qn("w:sectPr"))
        if old_sect is not None:
            pPr.remove(old_sect)
        pPr.append(sect_depan)

        sections = list(doc.sections)
        if len(sections) >= 2:
            # Section 0 (halaman depan): Romawi kecil (i, ii, iii)
            set_pg_num_type(sections[0], fmt="lowerRoman", start=1)
            isi_footer_nomor_halaman(sections[0], font_nama, font_size)

            # Section 1+ (BAB I dst): Angka biasa (1, 2, 3)
            set_pg_num_type(sections[1], fmt="decimal", start=1)
            isi_footer_nomor_halaman(sections[1], font_nama, font_size)
            for s in sections[2:]:
                set_pg_num_type(s, fmt="decimal", start=None)
                isi_footer_nomor_halaman(s, font_nama, font_size)
            return

    for i, s in enumerate(doc.sections):
        set_pg_num_type(s, fmt="decimal", start=1 if i == 0 else None)
        isi_footer_nomor_halaman(s, font_nama, font_size)


def sisipkan_field_daftar_isi(
    doc: Document,
    paragraph,
    font_nama: str = "Times New Roman",
    font_size: int = 12
):
    """
    Menyisipkan field TOC asli Word dengan TIAP JUDUL DI PARAGRAF TERPISAH
    agar di pratinjau web maupun sebelum Update Field di MS Word tetap rapi
    sesuai standar kampus nasional.
    """
    daftar_heading = []
    for p in doc.paragraphs:
        st = (p.style.name if p.style else "").lower()
        txt = bersihkan_spasi(p.text)
        if not txt or "DAFTAR ISI" in txt.upper():
            continue
        if st == "heading 1":
            daftar_heading.append((1, txt))
        elif st == "heading 2":
            daftar_heading.append((2, txt))
        elif st == "heading 3":
            daftar_heading.append((3, txt))

    def buat_run(teks=None, fld_type=None, instr=None, bold=False):
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        rFonts = OxmlElement("w:rFonts")
        rFonts.set(qn("w:ascii"), font_nama)
        rFonts.set(qn("w:hAnsi"), font_nama)
        rPr.append(rFonts)
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(font_size * 2))
        rPr.append(sz)
        if bold:
            rPr.append(OxmlElement("w:b"))
        r.append(rPr)
        if fld_type:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), fld_type)
            r.append(fc)
        if instr:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = instr
            r.append(it)
        if teks is not None:
            t = OxmlElement("w:t")
            t.set(qn("xml:space"), "preserve")
            t.text = teks
            r.append(t)
        return r

    def buat_paragraf_toc(left_indent_twips=0, space_after=60):
        new_p = OxmlElement("w:p")
        pPr = OxmlElement("w:pPr")
        spacing = OxmlElement("w:spacing")
        spacing.set(qn("w:before"), "0")
        spacing.set(qn("w:after"), str(space_after))
        spacing.set(qn("w:line"), "276")  # spasi 1.15
        spacing.set(qn("w:lineRule"), "auto")
        pPr.append(spacing)
        ind = OxmlElement("w:ind")
        ind.set(qn("w:left"), str(left_indent_twips))
        ind.set(qn("w:firstLine"), "0")
        pPr.append(ind)
        new_p.append(pPr)
        return new_p

    # Titik sisip tepat setelah paragraf judul DAFTAR ISI
    anchor = paragraph._p

    def sisip_setelah(el):
        nonlocal anchor
        anchor.addnext(el)
        anchor = el

    if not daftar_heading:
        p_empty = buat_paragraf_toc()
        p_empty.append(buat_run(fld_type="begin"))
        p_empty.append(buat_run(instr=' TOC \\o "1-3" \\h \\z \\u '))
        p_empty.append(buat_run(fld_type="separate"))
        p_empty.append(buat_run(teks="[Daftar Isi Otomatis - Klik kanan -> Update Field di Word]"))
        p_empty.append(buat_run(fld_type="end"))
        sisip_setelah(p_empty)
        return

    for idx, (lvl, judul) in enumerate(daftar_heading):
        indent_twips = (lvl - 1) * 360  # H1=0, H2=0.6cm, H3=1.2cm
        p_item = buat_paragraf_toc(
            left_indent_twips=indent_twips,
            space_after=80 if lvl == 1 else 40
        )

        # Buka field TOC di paragraf pertama
        if idx == 0:
            p_item.append(buat_run(fld_type="begin"))
            p_item.append(buat_run(instr=' TOC \\o "1-3" \\h \\z \\u '))
            p_item.append(buat_run(fld_type="separate"))

        p_item.append(buat_run(teks=judul, bold=(lvl == 1)))

        # Tutup field TOC di paragraf terakhir
        if idx == len(daftar_heading) - 1:
            p_item.append(buat_run(fld_type="end"))

        sisip_setelah(p_item)


def buat_halaman_sampul(
    doc: Document,
    aturan: dict,
    data_sampul: dict = None,
    path_logo: str = None
):
    """Membuat halaman sampul standar kampus di awal dokumen jika data_sampul atau logo diberikan."""
    if not data_sampul and not (path_logo and os.path.exists(path_logo)):
        return

    sampul_cfg = aturan.get("sampul", {})
    typo = aturan.get("tipografi", {})
    font_nama = typo.get("font_utama") or "Times New Roman"
    font_judul = sampul_cfg.get("ukuran_font_judul_pt") or (typo.get("ukuran_font_bab_pt") or 14)
    font_isi = typo.get("ukuran_font_isi_pt") or 12
    lebar_logo_cm = sampul_cfg.get("lebar_logo_cm") or 4.0

    anchor = doc.paragraphs[0] if doc.paragraphs else doc.add_paragraph()

    def tambah_baris(teks="", bold=True, size=font_isi, space_after=6, space_before=0, upper=False):
        p = anchor.insert_paragraph_before("")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.left_indent = Cm(0)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        if teks:
            r = p.add_run(teks.upper() if upper else teks)
            r.font.name = font_nama
            r.font.size = Pt(size)
            r.bold = bold
        return p

    if data_sampul:
        jenis = data_sampul.get("jenis_dokumen", "SKRIPSI / LAPORAN")
        judul = data_sampul.get("judul", "JUDUL KARYA ILMIAH")
        tambah_baris(jenis, bold=True, size=font_isi, space_after=12, upper=True)
        tambah_baris(judul, bold=True, size=font_judul, space_after=24, upper=True)

    if path_logo and os.path.exists(path_logo):
        p_logo = anchor.insert_paragraph_before("")
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.first_line_indent = Cm(0)
        p_logo.paragraph_format.space_before = Pt(12)
        p_logo.paragraph_format.space_after = Pt(24)
        p_logo.add_run().add_picture(path_logo, width=Cm(lebar_logo_cm))

    if data_sampul:
        if data_sampul.get("nama") or data_sampul.get("nim"):
            tambah_baris("Disusun Oleh:", bold=False, size=font_isi, space_before=12, space_after=6)
            if data_sampul.get("nama"):
                tambah_baris(data_sampul["nama"], bold=True, size=font_isi, space_after=2, upper=True)
            if data_sampul.get("nim"):
                tambah_baris(f"NPM/NIM: {data_sampul['nim']}", bold=True, size=font_isi, space_after=24)

        for key in ("prodi", "jurusan", "instansi", "tahun"):
            val = data_sampul.get(key)
            if val:
                tambah_baris(str(val), bold=True, size=font_isi, space_after=4, upper=True)

    anchor.paragraph_format.page_break_before = True


def rapihin_sampul_bawaan(doc: Document, aturan: dict):
    """
    Jika dokumen sudah punya teks sampul sebelum KATA PENGANTAR / ABSTRAK / DAFTAR ISI / BAB I,
    rapikan agar rata tengah, spasi 1.0, tanpa indentasi, dan judul/instansi bold & kapital.
    """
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
        teks = bersihkan_spasi(p.text)
        if not teks:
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
    """Seragamkan font & spasi isi semua tabel sesuai panduan kampus."""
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
    font_bab = typo.get("ukuran_font_bab_pt") or font_isi
    font_subbab = typo.get("ukuran_font_subbab_pt") or font_isi
    font_caption = typo.get("ukuran_font_caption_pt") or max(10, font_isi - 2)
    font_tabel = typo.get("ukuran_font_tabel_pt") or max(10, font_isi - 2)
    spasi_tabel = spasi_cfg.get("spasi_tabel") or 1.0
    jarak_bab_subbab = spasi_cfg.get("jarak_bab_ke_subbab_pt") or 18
    indent_cm = spasi_cfg.get("indent_paragraf_cm") or 1.27

    sedang_di_dapus = False
    paragraf_toc = None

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

            if "DAFTAR ISI" in upper_t:
                paragraf_toc = p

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

        elif sedang_di_dapus and pakai_dapus:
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
            p.text = kapital_awal_kalimat(teks_awal) if pakai_kapital else teks_awal
            p.style = doc.styles["Normal"]
            p.alignment = align_isi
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

    # Seragamkan isi tabel sesuai panduan kampus
    rapihin_tabel(doc, font_nama=font_nama, font_tabel=font_tabel, spasi_tabel=spasi_tabel)

    # Rapikan sampul bawaan atau buat sampul baru jika data_sampul/logo tersedia
    if data_sampul or path_logo:
        buat_halaman_sampul(doc, aturan, data_sampul=data_sampul, path_logo=path_logo)
    else:
        rapihin_sampul_bawaan(doc, aturan)

    # Sisipkan Daftar Isi SETELAH semua Heading 1/2/3 selesai dirapikan
    if pakai_daftar_isi:
        if paragraf_toc is not None:
            sisipkan_field_daftar_isi(doc, paragraf_toc, font_nama=font_nama, font_size=font_isi)
        elif doc.paragraphs:
            first_p = doc.paragraphs[0]
            toc_title = first_p.insert_paragraph_before("DAFTAR ISI")
            toc_title.style = doc.styles["Heading 1"]
            toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER if bab_center else WD_ALIGN_PARAGRAPH.LEFT
            toc_title.paragraph_format.first_line_indent = Cm(0)
            for r in toc_title.runs:
                r.font.name = font_nama
                r.font.size = Pt(font_bab)
                r.bold = True
            sisipkan_field_daftar_isi(doc, toc_title, font_nama=font_nama, font_size=font_isi)
            first_p.paragraph_format.page_break_before = True

    if pakai_nomor_halaman:
        terapkan_nomor_halaman_romawi_dan_angka(doc, font_nama=font_nama, font_size=max(10, font_isi - 1))

    if pakai_nomor_halaman or pakai_daftar_isi:
        aktifkan_auto_update_fields(doc)

    doc.save(output_path)
    print(f"Selesai! File rapi tersimpan di: {output_path}")