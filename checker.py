#!/usr/bin/env python3
"""
PKM Proposal Format Checker (v2 - file .docx dan PDF final)

Aturan dari slide "Format Penulisan Proposal" (lihat breakdown.md;
sesuaikan di bagian KONFIGURASI bila pedoman berbeda):
  - Huruf Times New Roman ukuran 12, termasuk nomor halaman
  - Jarak baris 1,15 spasi, rata kiri dan kanan
  - Kertas A4, satu kolom
  - Margin: kiri 4 cm; kanan, atas, bawah masing-masing 3 cm
  - Bagian inti (Pendahuluan s.d. Daftar Pustaka) maks. 10 halaman
    untuk semua bidang PKM, kecuali PKM-GFT yang diperbolehkan
    8-15 halaman (maks. 15 halaman)
  - Judul maks. 20 kata, huruf kapital, Bahasa Indonesia
  - Penomoran: daftar isi romawi di kanan bawah; bagian inti dan
    lampiran angka arab di kanan atas
  - Berkas PDF maks. 5 MB, pola nama namaketua_namaPT_PKMxx.pdf
  - Tanpa halaman sampul dan pengesahan; rujukan Harvard style
    (nama belakang, tahun, urut alfabetis)

Catatan jujur:
  - Jumlah halaman inti dan penomoran hanya bisa dipastikan pada
    PDF final. Pada .docx keduanya hanya peringatan/metadata.
  - Pada PDF, spasi, justify, satu kolom, dan Harvard style dicek
    secara heuristik dari posisi teks, jadi hasilnya PERINGATAN.
  - Font Liberation Serif (pengganti Times New Roman dari
    LibreOffice) dilaporkan sebagai PERINGATAN, bukan GAGAL.
  - Judul Bahasa Indonesia tidak dicek otomatis; periksa manual.
  - Arti "xx" pada pola nama belum terkonfirmasi dari foto; checker
    menerima PKM diikuti kode skema, dengan atau tanpa tanda hubung.

Cara pakai:
  pip install python-docx pymupdf
  python3 checker.py proposal.docx
  python3 checker.py Budi_UniversitasContoh_PKMK.pdf --skema K
  python3 checker.py proposal.pdf --judul "JUDUL PKM KAMU" --json

Kode keluar: 0 = tidak ada GAGAL, 1 = ada GAGAL, 2 = file tidak valid.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from dataclasses import asdict, dataclass
from pathlib import Path
from xml.etree import ElementTree

# ----------------------------------------------------------------------
# KONFIGURASI — ubah di sini bila pedoman yang kamu pakai berbeda
# ----------------------------------------------------------------------
CONFIG = {
    "paper_width_cm": 21.0,          # A4
    "paper_height_cm": 29.7,         # A4
    "paper_tolerance_cm": 0.25,
    "margin_cm": {"left": 4.0, "right": 3.0, "top": 3.0, "bottom": 3.0},
    "margin_tolerance_cm": 0.15,
    "font_name": "Times New Roman",
    "font_size_pt": 12.0,
    "font_size_tolerance_pt": 0.1,
    "line_spacing": 1.15,
    "line_spacing_tolerance": 0.02,
    "title_max_words": 20,
    # Semua bidang PKM maks. 10 halaman inti, kecuali PKM-GFT.
    "core_max_pages": 10,            # Pendahuluan s.d. Daftar Pustaka
    "gft_min_pages": 8,              # PKM-GFT saja: 8-15 halaman
    "gft_max_pages": 15,
    "pdf_max_bytes": 5 * 1024 * 1024,
    "schemes": ["RE", "RSH", "K", "PM", "PI", "KC", "KI", "GFT",
                "VGK", "AI"],
    # Bagian yang wajib ada, urut. Pola dicocokkan ke teks paragraf
    # yang dinormalisasi (huruf besar, spasi dirapikan).
    "required_sections": [
        ("Daftar Isi", r"^DAFTAR ISI\b"),
        ("Bab 1 Pendahuluan", r"^(BAB\s*1\b.*)?PENDAHULUAN\b"),
        ("Daftar Pustaka", r"^DAFTAR PUSTAKA\b"),
        ("Lampiran", r"^LAMPIRAN\b"),
    ],
    # Paragraf yang dikecualikan dari cek justify (judul bab, caption,
    # daftar isi, dsb.) dikenali dari pola awal teks ini.
    "justify_exempt_patterns": [
        r"^BAB\s*\d+",
        r"^DAFTAR\s+(ISI|PUSTAKA|TABEL|GAMBAR|LAMPIRAN)\b",
        r"^LAMPIRAN\b",
        r"^(TABEL|GAMBAR)\s*\d+",
        r"^\d+(\.\d+)*\.?\s+[A-Z]",   # subbab, mis. "1.1 Latar Belakang"
    ],
    "max_issues_per_check": 15,      # batasi daftar agar laporan terbaca
}

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    print("Modul python-docx belum terpasang. Jalankan dulu:")
    print("  pip install python-docx")
    sys.exit(2)


@dataclass
class Issue:
    level: str   # "GAGAL" | "PERINGATAN"
    check: str
    message: str


def normalize(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip().upper()


W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
DOC_DEFAULTS = {"font": None, "size_pt": None, "line_spacing": None,
                "alignment": None}


def load_doc_defaults(doc):
    """Baca docDefaults dari styles.xml (warisan terakhir Word).
    Contoh nyata: template PKM-KC 2026 menyimpan spasi 1,15 di sini,
    bukan di tiap paragraf."""
    DOC_DEFAULTS.update(font=None, size_pt=None, line_spacing=None,
                        alignment=None)
    defaults = doc.styles.element.find(f"{W_NS}docDefaults")
    if defaults is None:
        return
    rpr = defaults.find(f"{W_NS}rPrDefault/{W_NS}rPr")
    if rpr is not None:
        rfonts = rpr.find(f"{W_NS}rFonts")
        if rfonts is not None:
            DOC_DEFAULTS["font"] = rfonts.get(f"{W_NS}ascii")
        sz = rpr.find(f"{W_NS}sz")
        if sz is not None and sz.get(f"{W_NS}val"):
            DOC_DEFAULTS["size_pt"] = int(sz.get(f"{W_NS}val")) / 2
    ppr = defaults.find(f"{W_NS}pPrDefault/{W_NS}pPr")
    if ppr is not None:
        spacing = ppr.find(f"{W_NS}spacing")
        if spacing is not None and spacing.get(f"{W_NS}line"):
            # lineRule=auto: nilai 240 = spasi tunggal (1,0).
            DOC_DEFAULTS["line_spacing"] = \
                int(spacing.get(f"{W_NS}line")) / 240
        jc = ppr.find(f"{W_NS}jc")
        if jc is not None:
            DOC_DEFAULTS["alignment"] = {
                "both": WD_ALIGN_PARAGRAPH.JUSTIFY,
                "center": WD_ALIGN_PARAGRAPH.CENTER,
                "right": WD_ALIGN_PARAGRAPH.RIGHT,
                "left": WD_ALIGN_PARAGRAPH.LEFT,
            }.get(jc.get(f"{W_NS}val"))


def style_chain(style):
    """Hasilkan style lalu style induknya (based_on) berurutan."""
    seen = set()
    while style is not None and id(style) not in seen:
        seen.add(id(style))
        yield style
        style = getattr(style, "base_style", None)


def effective_font_name(paragraph, run):
    if run.font.name:
        return run.font.name
    # Font juga bisa disimpan khusus untuk ascii/hAnsi di XML run.
    rpr = run._element.rPr
    if rpr is not None and rpr.rFonts is not None:
        name = rpr.rFonts.get(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii"
        )
        if name:
            return name
    for style in style_chain(paragraph.style):
        if style.font.name:
            return style.font.name
    return DOC_DEFAULTS["font"]


def effective_font_size_pt(paragraph, run):
    if run.font.size is not None:
        return run.font.size.pt
    for style in style_chain(paragraph.style):
        if style.font.size is not None:
            return style.font.size.pt
    return DOC_DEFAULTS["size_pt"]


def effective_line_spacing(paragraph):
    value = paragraph.paragraph_format.line_spacing
    if value is not None:
        return value
    for style in style_chain(paragraph.style):
        value = style.paragraph_format.line_spacing
        if value is not None:
            return value
    return DOC_DEFAULTS["line_spacing"]


def effective_alignment(paragraph):
    if paragraph.alignment is not None:
        return paragraph.alignment
    for style in style_chain(paragraph.style):
        if style.paragraph_format.alignment is not None:
            return style.paragraph_format.alignment
    return DOC_DEFAULTS["alignment"]


def is_heading_like(paragraph, text_norm: str) -> bool:
    style_name = (paragraph.style.name or "").lower()
    if "heading" in style_name or "title" in style_name:
        return True
    return any(
        re.match(p, text_norm) for p in CONFIG["justify_exempt_patterns"]
    )


def add_limited(issues, new_issues, check_name):
    """Tambahkan isu, batasi jumlahnya per jenis cek."""
    limit = CONFIG["max_issues_per_check"]
    if len(new_issues) > limit:
        issues.extend(new_issues[:limit])
        issues.append(Issue(
            "PERINGATAN", check_name,
            f"...dan {len(new_issues) - limit} temuan serupa lainnya "
            f"(total {len(new_issues)}).",
        ))
    else:
        issues.extend(new_issues)


def check_sections(doc, issues):
    tol_paper = CONFIG["paper_tolerance_cm"]
    tol_margin = CONFIG["margin_tolerance_cm"]
    for i, section in enumerate(doc.sections, start=1):
        w, h = section.page_width.cm, section.page_height.cm
        if (abs(w - CONFIG["paper_width_cm"]) > tol_paper
                or abs(h - CONFIG["paper_height_cm"]) > tol_paper):
            issues.append(Issue(
                "GAGAL", "Ukuran kertas",
                f"Section {i}: {w:.2f} x {h:.2f} cm, seharusnya A4 "
                f"({CONFIG['paper_width_cm']} x "
                f"{CONFIG['paper_height_cm']} cm).",
            ))
        actual = {
            "left": section.left_margin.cm,
            "right": section.right_margin.cm,
            "top": section.top_margin.cm,
            "bottom": section.bottom_margin.cm,
        }
        for side, expected in CONFIG["margin_cm"].items():
            if abs(actual[side] - expected) > tol_margin:
                issues.append(Issue(
                    "GAGAL", "Margin",
                    f"Section {i}: margin {side} {actual[side]:.2f} cm, "
                    f"seharusnya {expected:.2f} cm.",
                ))
        # Satu kolom: elemen w:cols pada sectPr, atribut w:num.
        cols = section._sectPr.find(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}cols")
        if cols is not None:
            num = cols.get(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}num")
            if num and int(num) > 1:
                issues.append(Issue(
                    "GAGAL", "Kolom",
                    f"Section {i}: {num} kolom, seharusnya satu kolom.",
                ))


def iter_all_paragraphs(doc):
    """Paragraf isi utama + paragraf di dalam tabel."""
    for p in doc.paragraphs:
        yield p, False
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p, True


def check_doc_defaults(issues):
    """Default dokumen yang bukan TNR 12 berisiko: teks baru, field
    daftar isi, dan nomor halaman bisa mewarisinya (terbukti pada
    template PKM-KC 2026 saat diekspor lewat LibreOffice)."""
    font, size = DOC_DEFAULTS["font"], DOC_DEFAULTS["size_pt"]
    if (font and font.lower() != CONFIG["font_name"].lower()) or \
            (size is not None and abs(size - CONFIG["font_size_pt"]) >
             CONFIG["font_size_tolerance_pt"]):
        issues.append(Issue(
            "PERINGATAN", "Default dokumen",
            f"Default dokumen adalah '{font}' {size:g} pt, bukan "
            f"Times New Roman 12 pt. Teks yang sudah ada mungkin "
            f"aman karena diformat eksplisit, tetapi teks baru, "
            f"daftar isi otomatis, dan nomor halaman bisa mewarisi "
            f"default ini. Sebaiknya ubah style Normal/default "
            f"dokumen menjadi Times New Roman 12."))
    spacing = DOC_DEFAULTS["line_spacing"]
    if spacing is not None and abs(spacing - CONFIG["line_spacing"]) > \
            CONFIG["line_spacing_tolerance"]:
        issues.append(Issue(
            "PERINGATAN", "Default dokumen",
            f"Spasi default dokumen {spacing:g}, seharusnya "
            f"{CONFIG['line_spacing']:g}."))


def check_header_footer(doc, issues):
    """Nomor halaman ikut aturan huruf: TNR 12 (cek run header/footer,
    termasuk first-page dan even-page)."""
    seen_parts = set()
    for i, section in enumerate(doc.sections, start=1):
        parts = [("header", section.header), ("footer", section.footer),
                 ("first-page header", section.first_page_header),
                 ("first-page footer", section.first_page_footer),
                 ("even-page header", section.even_page_header),
                 ("even-page footer", section.even_page_footer)]
        for kind, part in parts:
            if id(part._element) in seen_parts:
                continue
            seen_parts.add(id(part._element))
            for paragraph in part.paragraphs:
                for run in paragraph.runs:
                    name = effective_font_name(paragraph, run)
                    if name and name.lower() != CONFIG["font_name"].lower():
                        issues.append(Issue(
                            "GAGAL", "Huruf nomor halaman",
                            f"Section {i} {kind}: huruf '{name}', "
                            f"seharusnya '{CONFIG['font_name']}'.",
                        ))
                        break
                    size = effective_font_size_pt(paragraph, run)
                    if size is not None and abs(
                            size - CONFIG["font_size_pt"]) > \
                            CONFIG["font_size_tolerance_pt"]:
                        issues.append(Issue(
                            "GAGAL", "Huruf nomor halaman",
                            f"Section {i} {kind}: ukuran {size:g} pt, "
                            f"seharusnya {CONFIG['font_size_pt']:g} pt.",
                        ))
                        break


def check_paragraphs(doc, issues):
    font_issues, size_issues, spacing_issues, align_issues = [], [], [], []
    unknown_font = unknown_size = unknown_spacing = 0

    for idx, (paragraph, in_table) in enumerate(
            iter_all_paragraphs(doc), start=1):
        text = paragraph.text.strip()
        if not text:
            continue
        text_norm = normalize(text)
        preview = text[:60] + ("..." if len(text) > 60 else "")

        reported_font = reported_size = False
        for run in paragraph.runs:
            if not run.text.strip():
                continue
            name = effective_font_name(paragraph, run)
            if name is None:
                unknown_font += 1
            elif name.lower() != CONFIG["font_name"].lower() \
                    and not reported_font:
                reported_font = True  # satu laporan per paragraf cukup
                font_issues.append(Issue(
                    "GAGAL", "Jenis huruf",
                    f"Paragraf {idx} \"{preview}\": huruf '{name}', "
                    f"seharusnya '{CONFIG['font_name']}'.",
                ))

            size = effective_font_size_pt(paragraph, run)
            if size is None:
                unknown_size += 1
            elif abs(size - CONFIG["font_size_pt"]) > \
                    CONFIG["font_size_tolerance_pt"] and not reported_size:
                reported_size = True
                size_issues.append(Issue(
                    "GAGAL", "Ukuran huruf",
                    f"Paragraf {idx} \"{preview}\": ukuran {size:g} pt, "
                    f"seharusnya {CONFIG['font_size_pt']:g} pt.",
                ))

        # Spasi & justify: tabel dikecualikan (isi tabel wajar berbeda).
        if in_table:
            continue
        spacing = effective_line_spacing(paragraph)
        if spacing is None:
            unknown_spacing += 1
        elif isinstance(spacing, float) and abs(
                spacing - CONFIG["line_spacing"]) > \
                CONFIG["line_spacing_tolerance"]:
            spacing_issues.append(Issue(
                "GAGAL", "Jarak baris",
                f"Paragraf {idx} \"{preview}\": spasi {spacing:g}, "
                f"seharusnya {CONFIG['line_spacing']:g}.",
            ))

        if not is_heading_like(paragraph, text_norm) and len(text) > 40:
            alignment = effective_alignment(paragraph)
            if alignment != WD_ALIGN_PARAGRAPH.JUSTIFY:
                label = alignment.name if alignment is not None \
                    else "tidak diatur (default kiri)"
                align_issues.append(Issue(
                    "GAGAL", "Perataan teks",
                    f"Paragraf {idx} \"{preview}\": perataan {label}, "
                    f"seharusnya JUSTIFY (rata kiri-kanan).",
                ))

    add_limited(issues, font_issues, "Jenis huruf")
    add_limited(issues, size_issues, "Ukuran huruf")
    add_limited(issues, spacing_issues, "Jarak baris")
    add_limited(issues, align_issues, "Perataan teks")
    for count, what in [(unknown_font, "jenis huruf"),
                        (unknown_size, "ukuran huruf"),
                        (unknown_spacing, "jarak baris")]:
        if count:
            issues.append(Issue(
                "PERINGATAN", "Format warisan style",
                f"{count} run/paragraf tidak menyebutkan {what} secara "
                f"eksplisit maupun lewat style; periksa manual di Word "
                f"(mungkin mengikuti default dokumen).",
            ))


def check_structure(doc, issues):
    headings = []  # (nama_bagian, indeks_paragraf)
    paragraphs = [p.text for p in doc.paragraphs]
    for name, pattern in CONFIG["required_sections"]:
        found_at = None
        for i, text in enumerate(paragraphs):
            if re.match(pattern, normalize(text)):
                found_at = i
                break
        if found_at is None:
            issues.append(Issue(
                "GAGAL", "Struktur proposal",
                f"Bagian wajib '{name}' tidak ditemukan.",
            ))
        else:
            headings.append((name, found_at))
    positions = [pos for _, pos in headings]
    if positions != sorted(positions):
        order = " -> ".join(name for name, _ in headings)
        issues.append(Issue(
            "GAGAL", "Struktur proposal",
            f"Urutan bagian tidak sesuai pedoman. Ditemukan: {order}.",
        ))
    # Sampul/pengesahan tidak boleh ada di dalam file isi utama.
    for i, text in enumerate(paragraphs[:15]):
        if re.match(r"^(HALAMAN\s+)?(SAMPUL|PENGESAHAN)\b", normalize(text)):
            issues.append(Issue(
                "GAGAL", "Struktur proposal",
                f"Paragraf {i + 1} menyerupai halaman sampul/pengesahan; "
                f"menurut slide aturan, keduanya tidak ada di dalam "
                f"file proposal.",
            ))


def check_harvard_entries(entries, issues, check_year=True):
    """Heuristik Harvard: entri daftar pustaka urut alfabetis dan
    memuat tahun. entries = daftar teks entri (satu string per entri)."""
    keys = []
    for entry in entries:
        m = re.match(r"\s*([A-Za-zÀ-ÿ'’-]+)", entry)
        if m:
            keys.append((m.group(1).lower(), entry[:60]))
        if check_year and not re.search(r"\b(19|20)\d{2}\b", entry):
            issues.append(Issue(
                "PERINGATAN", "Harvard style",
                f"Entri daftar pustaka tanpa tahun terdeteksi: "
                f"\"{entry[:60]}...\"",
            ))
    for (prev, _), (cur, preview) in zip(keys, keys[1:]):
        if cur < prev:
            issues.append(Issue(
                "PERINGATAN", "Harvard style",
                f"Daftar pustaka belum urut alfabetis: '{cur}' muncul "
                f"setelah '{prev}' (\"{preview}...\").",
            ))
            break


def check_harvard_docx(doc, issues):
    paragraphs = [p.text.strip() for p in doc.paragraphs]
    start = end = None
    for i, text in enumerate(paragraphs):
        if start is None and re.match(r"^DAFTAR PUSTAKA\b", normalize(text)):
            start = i
        elif start is not None and re.match(r"^LAMPIRAN\b", normalize(text)):
            end = i
            break
    if start is None:
        return
    # Hanya paragraf yang menyerupai entri asli (NamaBelakang, Inisial
    # ... tahun). Teks petunjuk template tidak dihitung sebagai entri.
    entries = [
        t for t in paragraphs[start + 1:end]
        if re.match(r"^[A-Z][A-Za-zÀ-ÿ'’-]+,\s*[A-Z]\b", t)
        and re.search(r"\b(19|20)\d{2}\b", t)
    ]
    if entries:
        check_harvard_entries(entries, issues)
    else:
        issues.append(Issue(
            "PERINGATAN", "Harvard style",
            "Entri daftar pustaka asli belum terdeteksi (bagian ini "
            "mungkin masih berisi teks petunjuk template); periksa "
            "format Harvard secara manual setelah diisi."))


def check_metadata_pages(path: Path, issues, skema=None):
    """Baca jumlah halaman dari metadata .docx (tidak selalu akurat)."""
    try:
        with zipfile.ZipFile(path) as zf:
            raw = zf.read("docProps/app.xml")
    except (KeyError, zipfile.BadZipFile, OSError):
        return
    try:
        root = ElementTree.fromstring(raw)
    except ElementTree.ParseError:
        return
    for element in root.iter():
        if element.tag.endswith("}Pages") and element.text:
            try:
                pages = int(element.text)
            except ValueError:
                return
            limit = (f"{CONFIG['gft_min_pages']}-{CONFIG['gft_max_pages']}"
                     if (skema or "").upper() == "GFT"
                     else f"maks. {CONFIG['core_max_pages']}")
            issues.append(Issue(
                "PERINGATAN", "Jumlah halaman",
                f"Metadata .docx menyebut total {pages} halaman "
                f"(termasuk daftar isi & lampiran). Batas halaman inti "
                f"{limit} halaman (Pendahuluan s.d. Daftar Pustaka) "
                f"hanya bisa dipastikan dari PDF final.",
            ))
            return


def check_title(title: str | None, issues):
    if not title:
        return
    words = len(title.split())
    if words > CONFIG["title_max_words"]:
        issues.append(Issue(
            "GAGAL", "Judul",
            f"Judul {words} kata, maksimal {CONFIG['title_max_words']} kata.",
        ))
    letters = [c for c in title if c.isalpha()]
    if letters and not all(c.isupper() for c in letters):
        issues.append(Issue(
            "GAGAL", "Judul",
            "Judul belum seluruhnya huruf kapital.",
        ))


# ----------------------------------------------------------------------
# Checker PDF final (v2)
# ----------------------------------------------------------------------
CM = 72 / 2.54  # pt per cm
ROMAN_VALUES = {"i": 1, "v": 5, "x": 10, "l": 50, "c": 100}


def roman_to_int(text):
    total, prev = 0, 0
    for ch in reversed(text.lower()):
        value = ROMAN_VALUES.get(ch, 0)
        total = total - value if value < prev else total + value
        prev = max(prev, value)
    return total


def extract_pdf_pages(path):
    try:
        import pymupdf
    except ImportError:
        print("Modul pymupdf belum terpasang. Jalankan dulu:")
        print("  pip install pymupdf")
        return None
    try:
        doc = pymupdf.open(str(path))
    except Exception as exc:
        print(f"Gagal membuka PDF: {exc}")
        return None
    pages = []
    for page in doc:
        lines = []
        for block_no, block in enumerate(page.get_text("dict")["blocks"]):
            if block.get("type") != 0:
                continue
            for line in block["lines"]:
                text = "".join(s["text"] for s in line["spans"]).strip()
                if not text:
                    continue
                lines.append({
                    "text": text,
                    "bbox": line["bbox"],
                    "spans": line["spans"],
                    "block": block_no,
                })
        lines.sort(key=lambda l: (round(l["bbox"][1]), l["bbox"][0]))
        pages.append({"width": page.rect.width,
                      "height": page.rect.height, "lines": lines})
    return pages


def page_number_line(line, page):
    """Kenali baris nomor halaman di kanan atas/bawah; kembalikan
    (posisi, teks) atau None."""
    text = line["text"].strip()
    if not re.fullmatch(r"(\d+|[ivxlc]+)", text):
        return None
    x0, y0, x1, y1 = line["bbox"]
    # Rata kanan di batas margin kanan (3 cm dari tepi kanan).
    if abs(x1 - (page["width"] - 3 * CM)) > 0.7 * CM:
        return None
    if y1 < 3 * CM:
        return ("atas", text)
    if y0 > page["height"] - 3 * CM:
        return ("bawah", text)
    return None


def find_heading(pages, pattern):
    """Cari baris judul bagian; abaikan entri daftar isi (titik-titik)."""
    for page_idx, page in enumerate(pages):
        for line in page["lines"]:
            if "..." in line["text"]:
                continue
            if re.match(pattern, normalize(line["text"])):
                return page_idx, line
    return None, None


def check_pdf(path, issues, skema_arg=None):
    # --- Berkas: ukuran & pola nama ---
    size_bytes = path.stat().st_size
    issues.append(Issue(
        "INFO", "Berkas",
        f"Ukuran PDF {size_bytes / 1024 / 1024:.2f} MB "
        f"(maks. {CONFIG['pdf_max_bytes'] // 1024 // 1024} MB)."))
    if size_bytes > CONFIG["pdf_max_bytes"]:
        issues.append(Issue(
            "GAGAL", "Berkas",
            f"Ukuran PDF {size_bytes / 1024 / 1024:.2f} MB melebihi "
            f"maksimum 5 MB."))
    skema = (skema_arg or "").upper() or None
    m = re.fullmatch(r"([^_\s]+)_([^_\s]+)_PKM-?([A-Za-z]+)\.pdf",
                     path.name)
    if not m:
        issues.append(Issue(
            "GAGAL", "Nama berkas",
            f"Nama '{path.name}' tidak mengikuti pola "
            f"namaketua_namaPT_PKMxx.pdf."))
    else:
        file_skema = m.group(3).upper()
        if file_skema not in CONFIG["schemes"]:
            issues.append(Issue(
                "PERINGATAN", "Nama berkas",
                f"Kode skema '{file_skema}' pada nama berkas tidak "
                f"dikenali; skema yang dikenal: "
                f"{', '.join(CONFIG['schemes'])}."))
        elif skema and skema != file_skema:
            issues.append(Issue(
                "GAGAL", "Nama berkas",
                f"Skema pada nama berkas ({file_skema}) berbeda dari "
                f"--skema ({skema})."))
        skema = skema or file_skema

    pages = extract_pdf_pages(path)
    if pages is None:
        return False
    issues.append(Issue("INFO", "Berkas",
                        f"Total {len(pages)} halaman PDF."))
    if not any(p["lines"] for p in pages):
        issues.append(Issue(
            "GAGAL", "Isi PDF",
            "Tidak ada teks yang bisa dibaca (mungkin PDF hasil scan); "
            "format tidak bisa diverifikasi."))
        return True

    # --- Ukuran kertas, huruf, margin ---
    font_groups = {}   # (font, ukuran) -> jumlah karakter
    for page_idx, page in enumerate(pages, start=1):
        w_cm, h_cm = page["width"] / CM, page["height"] / CM
        if (abs(w_cm - CONFIG["paper_width_cm"]) >
                CONFIG["paper_tolerance_cm"]
                or abs(h_cm - CONFIG["paper_height_cm"]) >
                CONFIG["paper_tolerance_cm"]):
            issues.append(Issue(
                "GAGAL", "Ukuran kertas",
                f"Halaman {page_idx}: {w_cm:.2f} x {h_cm:.2f} cm, "
                f"seharusnya A4."))
        extremes = {"kiri": None, "kanan": None, "atas": None,
                    "bawah": None}
        for line in page["lines"]:
            for span in line["spans"]:
                key = (span["font"], round(span["size"], 1))
                font_groups[key] = font_groups.get(key, 0) + \
                    len(span["text"].strip())
            if page_number_line(line, page):
                continue  # nomor halaman memang di luar margin isi
            x0, y0, x1, y1 = line["bbox"]
            if x0 < 4 * CM - 0.2 * CM:
                extremes["kiri"] = min(extremes["kiri"] or x0, x0)
            if x1 > page["width"] - 3 * CM + 0.25 * CM:
                extremes["kanan"] = max(extremes["kanan"] or x1, x1)
            if y0 < 3 * CM - 0.2 * CM:
                extremes["atas"] = min(extremes["atas"] or y0, y0)
            if y1 > page["height"] - 3 * CM + 0.2 * CM:
                extremes["bawah"] = max(extremes["bawah"] or y1, y1)
        labels = {"kiri": ("kiri", 4), "kanan": ("kanan", 3),
                  "atas": ("atas", 3), "bawah": ("bawah", 3)}
        for side, value in extremes.items():
            if value is None:
                continue
            if side == "kiri":
                actual = value / CM
            elif side == "kanan":
                actual = (page["width"] - value) / CM
            elif side == "atas":
                actual = value / CM
            else:
                actual = (page["height"] - value) / CM
            issues.append(Issue(
                "GAGAL", "Margin",
                f"Halaman {page_idx}: teks melewati margin "
                f"{labels[side][0]} (terdeteksi {actual:.2f} cm dari "
                f"tepi, seharusnya {labels[side][1]} cm)."))

    for (font, size), chars in sorted(font_groups.items(),
                                      key=lambda kv: -kv[1]):
        if chars == 0:
            continue
        norm = re.sub(r"[^a-z]", "", font.split("+")[-1].lower())
        if "liberationserif" in norm:
            issues.append(Issue(
                "PERINGATAN", "Jenis huruf",
                f"Font '{font}' adalah pengganti Times New Roman dari "
                f"LibreOffice ({chars} karakter). Pasang Times New "
                f"Roman asli atau ekspor dari Word agar PDF benar-"
                f"benar memakai Times New Roman."))
        elif "times" not in norm:
            level = "GAGAL" if chars >= 5 else "PERINGATAN"
            issues.append(Issue(
                level, "Jenis huruf",
                f"Font '{font}' dipakai pada {chars} karakter, "
                f"seharusnya Times New Roman."))
        if abs(size - CONFIG["font_size_pt"]) > 0.3 and chars >= 5:
            issues.append(Issue(
                "GAGAL", "Ukuran huruf",
                f"Font '{font}' ukuran {size:g} pt dipakai pada "
                f"{chars} karakter, seharusnya 12 pt."))

    # --- Heuristik spasi & justify ---
    gaps, body_lines, justified = [], 0, 0
    for page in pages:
        prev = None
        for line in page["lines"]:
            if page_number_line(line, page):
                continue
            if prev is not None and prev["block"] == line["block"]:
                gap = line["bbox"][1] - prev["bbox"][1]
                if 8 < gap < 30 and abs(
                        line["bbox"][0] - prev["bbox"][0]) < CM:
                    gaps.append(gap)
            prev = line
            if len(line["text"]) > 60 and abs(
                    line["bbox"][0] - 4 * CM) < 0.3 * CM:
                body_lines += 1
                if abs(line["bbox"][2] -
                       (page["width"] - 3 * CM)) < 0.35 * CM:
                    justified += 1
    if len(gaps) >= 10:
        gaps.sort()
        median = gaps[len(gaps) // 2]
        ratio = median / CONFIG["font_size_pt"]
        if not 1.20 <= ratio <= 1.45:
            issues.append(Issue(
                "PERINGATAN", "Jarak baris",
                f"Jarak antarbaris terdeteksi sekitar {median:.1f} pt; "
                f"untuk spasi 1,15 pada huruf 12 pt umumnya sekitar "
                f"15-16 pt. Periksa pengaturan spasi di dokumen asal."))
    if body_lines >= 10 and justified / body_lines < 0.5:
        issues.append(Issue(
            "PERINGATAN", "Perataan teks",
            f"Hanya {justified} dari {body_lines} baris isi yang "
            f"mencapai margin kanan; teks kemungkinan belum rata "
            f"kiri-kanan (justify)."))

    # --- Struktur, halaman inti, penomoran ---
    daftar_isi_page, _ = find_heading(pages, r"^DAFTAR ISI\b")
    pend_page, _ = find_heading(
        pages, r"^(BAB\s*1\b\s*)?PENDAHULUAN\b")
    pustaka_page, _ = find_heading(pages, r"^DAFTAR PUSTAKA\b")
    lampiran_page, lampiran_line = find_heading(pages, r"^LAMPIRAN\b")
    for name, found in [("Daftar Isi", daftar_isi_page),
                        ("Bab 1 Pendahuluan", pend_page),
                        ("Daftar Pustaka", pustaka_page),
                        ("Lampiran", lampiran_page)]:
        if found is None:
            issues.append(Issue(
                "GAGAL", "Struktur proposal",
                f"Bagian wajib '{name}' tidak ditemukan di PDF."))
    first_text = " ".join(
        l["text"] for p in pages[:2] for l in p["lines"][:5])
    if re.search(r"\b(HALAMAN\s+)?PENGESAHAN\b", normalize(first_text)):
        issues.append(Issue(
            "GAGAL", "Struktur proposal",
            "Terdeteksi halaman pengesahan; menurut slide aturan, "
            "sampul dan pengesahan tidak ada di dalam file proposal."))
    if daftar_isi_page not in (None, 0):
        issues.append(Issue(
            "PERINGATAN", "Struktur proposal",
            f"Daftar Isi baru muncul di halaman PDF ke-"
            f"{daftar_isi_page + 1}; periksa apakah ada halaman "
            f"sampul/pengesahan sebelum Daftar Isi."))

    if pend_page is not None:
        if lampiran_page is not None:
            first_on_page = lampiran_line["bbox"][1] < 5 * CM
            core_pages = lampiran_page - pend_page + \
                (0 if first_on_page else 1)
        else:
            core_pages = len(pages) - pend_page
        issues.append(Issue(
            "INFO", "Halaman inti",
            f"Halaman inti terdeteksi {core_pages} halaman "
            f"(Pendahuluan s.d. Daftar Pustaka)."))
        if skema == "GFT":
            if not CONFIG["gft_min_pages"] <= core_pages <= \
                    CONFIG["gft_max_pages"]:
                issues.append(Issue(
                    "GAGAL", "Halaman inti",
                    f"PKM-GFT harus {CONFIG['gft_min_pages']}-"
                    f"{CONFIG['gft_max_pages']} halaman inti, "
                    f"terdeteksi {core_pages}."))
        elif core_pages > CONFIG["core_max_pages"]:
            issues.append(Issue(
                "GAGAL", "Halaman inti",
                f"Halaman inti {core_pages} melebihi maksimum "
                f"{CONFIG['core_max_pages']} halaman."))

        # Penomoran: sebelum Pendahuluan romawi kanan bawah,
        # mulai Pendahuluan arab kanan atas dari 1.
        for idx, page in enumerate(pages):
            numbers = [page_number_line(l, page) for l in page["lines"]]
            numbers = [n for n in numbers if n]
            if idx < pend_page:
                expected_pos, expected = "bawah", idx + 1
                found = [t for pos, t in numbers if pos == "bawah"
                         and re.fullmatch(r"[ivxlc]+", t)]
                if not found:
                    issues.append(Issue(
                        "GAGAL", "Penomoran",
                        f"Halaman PDF ke-{idx + 1} (daftar isi): nomor "
                        f"romawi di kanan bawah tidak ditemukan."))
                elif roman_to_int(found[0]) != expected:
                    issues.append(Issue(
                        "GAGAL", "Penomoran",
                        f"Halaman PDF ke-{idx + 1}: nomor romawi "
                        f"'{found[0]}', seharusnya urutan ke-{expected}."))
            else:
                expected = idx - pend_page + 1
                found = [t for pos, t in numbers if pos == "atas"
                         and t.isdigit()]
                if not found:
                    issues.append(Issue(
                        "GAGAL", "Penomoran",
                        f"Halaman PDF ke-{idx + 1} (inti/lampiran): "
                        f"nomor arab di kanan atas tidak ditemukan "
                        f"(seharusnya {expected})."))
                elif int(found[0]) != expected:
                    issues.append(Issue(
                        "GAGAL", "Penomoran",
                        f"Halaman PDF ke-{idx + 1}: nomor halaman "
                        f"{found[0]}, seharusnya {expected}."))

    # --- Harvard style (heuristik) ---
    if pustaka_page is not None:
        entries = []
        end_page = lampiran_page if lampiran_page is not None \
            else len(pages)
        for idx in range(pustaka_page, end_page):
            for line in pages[idx]["lines"]:
                if page_number_line(line, pages[idx]):
                    continue
                if re.match(r"^DAFTAR PUSTAKA\b", normalize(line["text"])):
                    continue
                if re.match(r"^[A-Z][A-Za-zÀ-ÿ'’-]+,\s", line["text"]):
                    entries.append(line["text"])
        if entries:
            check_harvard_entries(entries, issues, check_year=False)
        else:
            issues.append(Issue(
                "PERINGATAN", "Harvard style",
                "Entri daftar pustaka berpola 'NamaBelakang, ...' "
                "tidak terdeteksi; periksa format Harvard secara "
                "manual."))
    if pend_page is not None and pustaka_page is not None:
        core_text = " ".join(
            l["text"] for p in pages[pend_page:pustaka_page + 1]
            for l in p["lines"])
        if not re.search(
                r"\(\w[\w\s.&'-]*,\s*(19|20)\d{2}\)|"
                r"\b[A-Z][a-z]+\s*\((19|20)\d{2}\)", core_text):
            issues.append(Issue(
                "PERINGATAN", "Harvard style",
                "Sitasi pola (Nama, Tahun) tidak terdeteksi di bagian "
                "inti; periksa perujukan Harvard secara manual."))
    return True



def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        description="Cek format proposal PKM (.docx / PDF final).")
    parser.add_argument("file", help="Path file proposal .docx atau .pdf")
    parser.add_argument("--judul", default=None,
                        help="Judul PKM (maks. 20 kata, huruf kapital)")
    parser.add_argument("--skema", default=None,
                        help="Kode skema PKM, mis. K, RE, RSH, GFT")
    parser.add_argument("--json", action="store_true",
                        help="Keluarkan laporan sebagai JSON")
    args = parser.parse_args(argv)

    path = Path(args.file)
    if not path.is_file():
        print(f"File tidak ditemukan: {path}")
        return 2

    issues: list[Issue] = []
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        if not check_pdf(path, issues, skema_arg=args.skema):
            return 2
    elif suffix == ".docx":
        try:
            doc = Document(str(path))
        except Exception as exc:  # file rusak / bukan docx asli
            print(f"Gagal membuka .docx: {exc}")
            return 2
        load_doc_defaults(doc)
        check_doc_defaults(issues)
        check_sections(doc, issues)
        check_header_footer(doc, issues)
        check_paragraphs(doc, issues)
        check_structure(doc, issues)
        check_harvard_docx(doc, issues)
        check_metadata_pages(path, issues, skema=args.skema)
    else:
        print("Format file tidak didukung; gunakan .docx atau .pdf.")
        return 2
    check_title(args.judul, issues)

    gagal = [i for i in issues if i.level == "GAGAL"]
    peringatan = [i for i in issues if i.level == "PERINGATAN"]

    if args.json:
        print(json.dumps({
            "file": str(path),
            "gagal": len(gagal),
            "peringatan": len(peringatan),
            "issues": [asdict(i) for i in issues],
        }, ensure_ascii=False, indent=2))
    else:
        print(f"=== PKM Format Checker: {path.name} ===")
        if not gagal and not peringatan:
            print("Semua cek lolos. Format sesuai aturan slide PKM.")
        for issue in issues:
            print(f"[{issue.level}] ({issue.check}) {issue.message}")
        print(f"\nRingkasan: {len(gagal)} GAGAL, "
              f"{len(peringatan)} PERINGATAN.")
        if gagal:
            print("Perbaiki yang GAGAL dulu, lalu jalankan checker lagi.")
        elif peringatan:
            print("Tidak ada yang gagal; tinjau peringatannya sebelum unggah.")
    return 1 if gagal else 0


if __name__ == "__main__":
    sys.exit(main())
