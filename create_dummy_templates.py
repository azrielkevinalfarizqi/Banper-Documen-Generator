"""Pembuat template SP, SHP, BAST, BAP, Invoice & Kuitansi (.docx) lengkap dengan tag Jinja2 ({{ ... }}).

Cara kerja:
  * Kop surat asli perusahaan (templates/kop/*.docx, berisi header/gambar kop) dipakai
    sebagai dasar -> kop & tata letak tetap 100% asli.
  * Body Surat Pesanan / BAST disuntikkan ke atasnya, lengkap dengan placeholder Jinja2.
  * Batas atas/bawah/kiri body dideteksi otomatis dari hasil render kop, sehingga teks
    tidak menabrak logo, alamat footer, atau ornamen.
  * Bila file kop belum ada, dibuat kop sederhana (dummy) agar aplikasi tetap bisa dites.

Jalankan manual:  python create_dummy_templates.py            (hanya yang belum ada)
                  python create_dummy_templates.py --force    (bangun ulang semua)
"""
from __future__ import annotations

import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

import config_companies as cc

CENTER, LEFT, RIGHT, JUSTIFY = (
    WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT,
    WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.JUSTIFY,
)
A4_W_CM, A4_H_CM = 21.0, 29.7


# --------------------------------------------------------------------------- #
# Deteksi area aman body dari kop surat
# --------------------------------------------------------------------------- #
def detect_margins(kop_path: Path) -> dict:
    """Render kop -> cari batas bawah header & atas footer/ornamen (dalam cm)."""
    default = dict(top=4.6, bottom=2.0, left=2.2, right=2.0)
    try:
        import numpy as np
        import pymupdf

        from doc_engine import docx_to_pdf

        pdf = docx_to_pdf(kop_path)
        page = pymupdf.open(stream=pdf, filetype="pdf")[0]
        pm = page.get_pixmap(dpi=50)
        h, w = pm.height, pm.width
        a = np.frombuffer(pm.samples, dtype=np.uint8).reshape(h, w, pm.n)[:, :, :3].min(axis=2)
        ink = a < 200  # abaikan watermark pucat
        cm_y = lambda y: y / h * A4_H_CM
        cm_x = lambda x: x / w * A4_W_CM

        band = ink[:, int(w * .12):int(w * .88)].any(axis=1)
        top_rows = [i for i in range(int(h * .4)) if band[i]]
        bot_rows = [i for i in range(int(h * .6), h) if band[i]]
        mid = ink[int(h * .2):int(h * .8)]
        left_cols = [i for i in range(int(w * .4)) if mid[:, i].any()]
        right_cols = [i for i in range(int(w * .6), w) if mid[:, i].any()]

        m = dict(default)
        if top_rows:
            m["top"] = round(cm_y(max(top_rows)) + 0.6, 2)
        if bot_rows:
            m["bottom"] = round(A4_H_CM - cm_y(min(bot_rows)) + 0.5, 2)
        if left_cols:
            m["left"] = round(max(2.0, cm_x(max(left_cols)) + 0.4), 2)
        if right_cols:
            m["right"] = round(max(2.0, A4_W_CM - cm_x(min(right_cols)) + 0.4), 2)
        return m
    except Exception as exc:  # pragma: no cover - fallback aman
        print(f"[peringatan] deteksi margin kop gagal ({exc}); pakai default.")
        return default


# --------------------------------------------------------------------------- #
# Helper python-docx
# --------------------------------------------------------------------------- #
def _set_font(run, name: str, size: float, bold=False, italic=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), name)


class Writer:
    """Menulis paragraf dengan font konsisten ke dokumen / sel tabel."""

    def __init__(self, font: str, size: float):
        self.font, self.size = font, size

    def p(self, target, runs, align=LEFT, size=None, sb=0, sa=0, indent=None,
          hanging=None, reuse=False, keep_next=False, line=1.0, color=None):
        """runs: str | list[(teks, bold)] | list[(teks, bold, italic)]"""
        if reuse and hasattr(target, "paragraphs") and target.paragraphs and not target.paragraphs[0].text \
                and not target.paragraphs[0].runs:
            para = target.paragraphs[0]
        else:
            para = target.add_paragraph()
        if isinstance(runs, str):
            runs = [(runs, False)]
        for r in runs:
            text, bold = r[0], r[1]
            italic = r[2] if len(r) > 2 else False
            run = para.add_run(text)
            _set_font(run, self.font, size or self.size, bold, italic)
            if color:
                run.font.color.rgb = RGBColor.from_string(color)
        pf = para.paragraph_format
        pf.alignment = align
        pf.space_before, pf.space_after = Pt(sb), Pt(sa)
        pf.line_spacing = line
        pf.keep_with_next = keep_next
        if indent is not None:
            pf.left_indent = Cm(indent)
        if hanging is not None:
            pf.first_line_indent = Cm(-hanging)
        return para

    def bullet(self, target, text, size=None, indent=0.55, reuse=False):
        para = self.p(target, [("•\t" + text, False)], size=size, indent=indent,
                      hanging=0.4, reuse=reuse, sa=0)
        pPr = para._element.get_or_add_pPr()
        tabs = OxmlElement("w:tabs")
        tab = OxmlElement("w:tab")
        tab.set(qn("w:val"), "left")
        tab.set(qn("w:pos"), str(int(indent * 567)))
        tabs.append(tab)
        pPr.append(tabs)
        return para


def _tbl_setup(table, widths_tw: list[int], borders: bool):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tblPr = table._tbl.tblPr
    # fixed layout
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    # lebar total
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(sum(widths_tw)))
    tblW.set(qn("w:type"), "dxa")
    # cell margin kecil
    mar = OxmlElement("w:tblCellMar")
    for side, v in (("top", 30), ("left", 80), ("bottom", 30), ("right", 80)):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:w"), str(v))
        e.set(qn("w:type"), "dxa")
        mar.append(e)
    tblPr.append(mar)
    if borders:
        b = OxmlElement("w:tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{side}")
            e.set(qn("w:val"), "single")
            e.set(qn("w:sz"), "4")
            e.set(qn("w:space"), "0")
            e.set(qn("w:color"), "000000")
            b.append(e)
        tblPr.append(b)
    grid = table._tbl.tblGrid
    for gc, wtw in zip(grid.findall(qn("w:gridCol")), widths_tw):
        gc.set(qn("w:w"), str(wtw))
    for row in table.rows:
        for cell, wtw in zip(row.cells, widths_tw):
            cell.width = Cm(wtw / 567)


def _cell_borders(cell, **sides):
    """sides: top/left/bottom/right = 'single'|'nil'"""
    tcPr = cell._tc.get_or_add_tcPr()
    b = tcPr.find(qn("w:tcBorders"))
    if b is None:
        b = OxmlElement("w:tcBorders")
        tcPr.append(b)
    for side, val in sides.items():
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:val"), val)
        e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "000000")
        b.append(e)


def _shade(cell, fill: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def _row_height(row, cm: float, exact=False):
    trPr = row._tr.get_or_add_trPr()
    h = OxmlElement("w:trHeight")
    h.set(qn("w:val"), str(int(cm * 567)))
    h.set(qn("w:hRule"), "exact" if exact else "atLeast")
    trPr.append(h)


def _no_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def _prepare_doc(kop_path: Path, m: dict, font: str, size: float) -> Document:
    doc = Document(str(kop_path))
    body = doc.element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(A4_W_CM), Cm(A4_H_CM)
    sec.top_margin, sec.bottom_margin = Cm(m["top"]), Cm(m["bottom"])
    sec.left_margin, sec.right_margin = Cm(m["left"]), Cm(m["right"])
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = font, Pt(size)
    normal.paragraph_format.space_after = Pt(0)
    return doc


def _content_width_tw(m: dict) -> int:
    return int((A4_W_CM - m["left"] - m["right"]) * 567)


def _split(total: int, ratios: list[float]) -> list[int]:
    s = sum(ratios)
    w = [int(total * r / s) for r in ratios]
    w[-1] += total - sum(w)
    return w


# --------------------------------------------------------------------------- #
# Surat Pesanan
# --------------------------------------------------------------------------- #
def build_sp(kop_path: Path, out_path: Path, m: dict, sz: float = 10) -> None:
    FONT, SZ = "Times New Roman", sz
    doc = _prepare_doc(kop_path, m, FONT, SZ)
    wr = Writer(FONT, SZ)
    W = _content_width_tw(m)

    # --- Kotak identitas ---------------------------------------------------
    t = doc.add_table(rows=3, cols=2)
    _tbl_setup(t, _split(W, [56, 44]), borders=True)
    c = t.rows[0].cells
    c[0].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    wr.p(c[0], "Surat Pesanan", size=14, reuse=True)
    wr.p(c[1], "Nama Madrasah Ibtidaiyah:", reuse=True)
    wr.p(c[1], [("{{ nama_mi }}", True)])
    _row_height(t.rows[0], 1.5)

    c = t.rows[1].cells
    wr.p(c[0], "Paket Pesanan:", size=9, reuse=True)
    wr.p(c[0], cc.NAMA_PAKET, size=11, sb=1)
    wr.p(c[1], "Nomor SP: {{ no_sp }}", reuse=True)
    wr.p(c[1], "Tanggal SP: {{ tanggal_sp }}", sb=2)
    wr.p(c[1], "Tanggal Negosiasi: {{ tanggal_nego }}", sb=2)

    merged = t.rows[2].cells[0].merge(t.rows[2].cells[1])
    wr.p(merged, "WAKTU PENGERJAAN PESANAN : {{ waktu_pengerjaan }}", reuse=True)
    wr.p(merged, "WAKTU PENYELESAIAN PESANAN : {{ waktu_penyelesaian }}", sb=2)

    wr.p(doc, "", size=4)

    # --- Rincian pekerjaan --------------------------------------------------
    widths = _split(W, [5, 31, 10, 10, 22, 22])
    t = doc.add_table(rows=5, cols=6)
    _tbl_setup(t, widths, borders=True)

    r0 = t.rows[0].cells[0].merge(t.rows[0].cells[5])
    wr.p(r0, "RINCIAN PEKERJAAN", size=9, reuse=True)

    heads = ["No", "Uraian Barang/Jasa", "Jumlah (QTY)", "Satuan Ukuran",
             "Harga Satuan Termasuk Pajak", "Total Harga Termasuk Pajak"]
    for cell, h in zip(t.rows[1].cells, heads):
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        wr.p(cell, h, size=9, align=LEFT if h == "Uraian Barang/Jasa" else CENTER, reuse=True)

    r = t.rows[2].cells
    wr.p(r[0], "1", align=CENTER, reuse=True)
    wr.p(r[1], cc.NAMA_PAKET, reuse=True)
    for item in cc.ITEM_PAKET:
        wr.bullet(r[1], item, size=SZ)
    wr.p(r[2], "{{ qty_paket }}", align=CENTER, reuse=True)
    wr.p(r[3], "Paket", align=CENTER, reuse=True)
    wr.p(r[4], "Rp. {{ harga_satuan }}", align=CENTER, reuse=True)
    wr.p(r[5], "Rp. {{ total_harga }}", align=CENTER, reuse=True)

    tot = t.rows[3].cells[0].merge(t.rows[3].cells[4])
    wr.p(tot, "Total Harga", align=RIGHT, reuse=True)
    wr.p(t.rows[3].cells[5], "Rp. {{ total_harga }}", align=CENTER, reuse=True)

    pay = t.rows[4].cells[0].merge(t.rows[4].cells[4])
    wr.p(pay, [("Total Pembayaran", True)], align=RIGHT, size=11, reuse=True)
    wr.p(t.rows[4].cells[5], [("Rp. {{ total_harga }}", True)], align=CENTER, size=11, reuse=True)
    for cell in list(t.rows[4].cells):
        _shade(cell, "DCE3EE")
    for row in t.rows:
        _no_split(row)

    # --- Terbilang -----------------------------------------------------------
    t2 = doc.add_table(rows=1, cols=1)
    _tbl_setup(t2, [W], borders=True)
    wr.p(t2.rows[0].cells[0], [("Terbilang: ", False), ("{{ terbilang }}", True)], reuse=True)

    wr.p(doc, "", size=8)

    # --- Tanda tangan (tabel tak terlihat: tanpa garis) ------------------------
    widths = _split(W, [42, 16, 42])
    t = doc.add_table(rows=4, cols=3)
    _tbl_setup(t, widths, borders=False)
    for row in t.rows:
        _no_split(row)
    wr.p(t.rows[0].cells[0], "Penyedia", align=CENTER, size=11, reuse=True)
    wr.p(t.rows[0].cells[2], "Pembeli", align=CENTER, size=11, reuse=True)
    _row_height(t.rows[1], 2.4)
    for ci in (0, 1, 2):
        wr.p(t.rows[1].cells[ci], "", reuse=True)
    wr.p(t.rows[2].cells[0], [("{{ nama_direktur }}", True)], align=CENTER, size=11, reuse=True)
    wr.p(t.rows[2].cells[2], [("{{ nama_kepala_mi }}", True)], align=CENTER, size=11, reuse=True)
    wr.p(t.rows[3].cells[0], "{{ jabatan_direktur }}", align=CENTER, size=11, reuse=True)
    wr.p(t.rows[3].cells[2], "NIP. {{ nip_kepala_mi }}", align=CENTER, size=11, reuse=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


# --------------------------------------------------------------------------- #
# BAST
# --------------------------------------------------------------------------- #
def build_bast(kop_path: Path, out_path: Path, m: dict, sz: float = 10) -> None:
    FONT, SZ = "Arial", sz
    doc = _prepare_doc(kop_path, m, FONT, SZ)
    wr = Writer(FONT, SZ)
    W = _content_width_tw(m)

    wr.p(doc, [("BERITA ACARA SERAH TERIMA", True)], align=CENTER, size=13)
    wr.p(doc, "NO: {{ no_bast }}", align=CENTER, sa=8)

    wr.p(doc, [("Pada hari ini, ", False),
               ("{{ hari_terima }} tanggal {{ tgl_terima_dd }} bulan {{ bulan_terima }} tahun {{ tahun_terima }}", True),
               (", sesuai dengan:", False)], sa=2)

    def kv_table(rows, label_ratio=30):
        t = doc.add_table(rows=len(rows), cols=2)
        _tbl_setup(t, _split(W, [label_ratio, 100 - label_ratio]), borders=False)
        for i, (k, v) in enumerate(rows):
            wr.p(t.rows[i].cells[0], k, reuse=True)
            wr.p(t.rows[i].cells[1], [(": ", False), (v, True)], reuse=True)
        return t

    kv_table([
        ("Nomor Surat Pesanan", "{{ no_sp }}"),
        ("Nama Pekerjaan", cc.NAMA_PAKET),
        ("Tanggal Pemesanan", "{{ tanggal_pesan_num }}"),
        ("Tanggal Barang diterima", "{{ tanggal_terima_num }}"),
    ])
    wr.p(doc, "Kami yang tercantum di bawah ini:", sb=6, sa=2)

    # Pihak pertama
    kv_table([
        ("1.  Nama", "{{ nama_direktur }}"),
        ("      Jabatan", "{{ jabatan_direktur }}"),
        ("      Nama Perusahaan", "{{ nama_perusahaan }}"),
        ("      Alamat Perusahaan", "{{ alamat_perusahaan }}"),
        ("      No. Telepon", "{{ telp_perusahaan }}"),
    ])
    wr.p(doc, [("Sebagai pihak yang menyerahkan, selanjutnya disebut ", False), ("PIHAK PERTAMA", True)], sb=2, sa=4)

    kv_table([
        ("2.  Nama", "{{ nama_kepala_mi }}"),
        ("      Jabatan", "Kepala Madrasah"),
        ("      Nama Satdik", "{{ nama_mi }}"),
        ("      Alamat Satdik", "{{ alamat_mi }}"),
        ("      No. Telepon", "{{ telp_mi }}"),
    ])
    wr.p(doc, [("Sebagai pihak yang menerima, selanjutnya disebut ", False), ("PIHAK KEDUA", True)], sb=2, sa=8)

    wr.p(doc, [
        ("PIHAK PERTAMA", True),
        (" menyerahkan hasil pekerjaan Pengadaan Barang/Jasa berupa ", False),
        (cc.NAMA_PAKET, True),
        (" kepada ", False), ("PIHAK KEDUA", True),
        (", dan ", False), ("PIHAK KEDUA", True),
        (" telah menerima hasil pekerjaan tersebut dalam jumlah yang lengkap dan kondisi yang baik "
         "sesuai dengan ", False), ("Lampiran Rincian Pekerjaan", True), (".", False),
    ], align=JUSTIFY, sa=5, line=1.1).paragraph_format.first_line_indent = Cm(1.0)

    wr.p(doc, [
        ("Berita Acara Serah Terima ini berfungsi sebagai bukti serah terima hasil pekerjaan kepada ", False),
        ("PIHAK KEDUA", True),
        (", untuk selanjutnya dicatat pada buku penerimaan barang sekolah. Demikian Berita Acara Serah "
         "Terima ini dibuat dengan sebenarnya untuk dipergunakan sebagaimana seharusnya.", False),
    ], align=JUSTIFY, sa=8, line=1.1).paragraph_format.first_line_indent = Cm(1.0)

    # Tanda tangan
    t = doc.add_table(rows=3, cols=2)
    _tbl_setup(t, _split(W, [50, 50]), borders=False)
    for row in t.rows:
        _no_split(row)
    # baris kosong di kiri agar "PIHAK PERTAMA" sejajar dengan "PIHAK KEDUA"
    wr.p(t.rows[0].cells[0], "", reuse=True)
    wr.p(t.rows[0].cells[1], "{{ tempat_tanggal_bast }}", align=CENTER, reuse=True)
    wr.p(t.rows[0].cells[0], "PIHAK PERTAMA", align=CENTER)
    wr.p(t.rows[0].cells[1], "PIHAK KEDUA", align=CENTER)
    _row_height(t.rows[1], 1.7)
    for ci in (0, 1):
        wr.p(t.rows[1].cells[ci], "", reuse=True)
    wr.p(t.rows[2].cells[0], [("{{ nama_direktur }}", True)], align=CENTER, reuse=True)
    wr.p(t.rows[2].cells[0], "{{ jabatan_direktur }}", align=CENTER)
    wr.p(t.rows[2].cells[1], [("{{ nama_kepala_mi }}", True)], align=CENTER, reuse=True)
    wr.p(t.rows[2].cells[1], "NIP. {{ nip_kepala_mi }}", align=CENTER)

    wr.p(doc, "PEMERIKSA BARANG", align=CENTER, sb=6, keep_next=True)
    spacer = wr.p(doc, "", keep_next=True, sb=22)
    wr.p(doc, [("{{ nama_kepala_mi }}", True)], align=CENTER)
    wr.p(doc, "{{ nip_kepala_mi }}", align=CENTER)

    # --- Halaman 2: lampiran ---
    br = doc.add_paragraph()
    br.add_run().add_break(WD_BREAK.PAGE)
    wr.p(doc, [("Lampiran Rincian Pekerjaan:", True)], sa=4)
    widths = _split(W, [6, 42, 17, 17, 18])
    t = doc.add_table(rows=2, cols=5)
    _tbl_setup(t, widths, borders=True)
    for cell, h in zip(t.rows[0].cells, ["No", "Barang/jasa", "Jumlah Dipesan",
                                         "Jumlah Diterima Kondisi Baik", "Jumlah Diterima Kondisi Rusak"]):
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        wr.p(cell, [(h, True)], align=CENTER, size=9.5, reuse=True)
    r = t.rows[1].cells
    wr.p(r[0], "1", align=CENTER, reuse=True)
    wr.p(r[1], cc.NAMA_PAKET, reuse=True)
    for item in cc.ITEM_PAKET:
        wr.bullet(r[1], item, size=min(SZ, 9.5))
    wr.p(r[2], "{{ qty_paket }} Paket", align=CENTER, reuse=True)
    wr.p(r[3], "{{ qty_paket }} Paket", align=CENTER, reuse=True)
    wr.p(r[4], "0", align=CENTER, reuse=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


# --------------------------------------------------------------------------- #
# Helper bersama untuk SHP / INV / KUI
# --------------------------------------------------------------------------- #
TEAL = "0F766E"   # hanya untuk garis/kotak, bukan untuk teks
TEXT = "000000"   # warna semua teks


def _kv(doc, wr, W, rows, label_ratio=30, bold_value=False):
    """Tabel 'label : nilai' tanpa garis. rows = [(label, nilai)]; nilai boleh berisi tag Jinja2."""
    t = doc.add_table(rows=len(rows), cols=2)
    _tbl_setup(t, _split(W, [label_ratio, 100 - label_ratio]), borders=False)
    for i, (k, v) in enumerate(rows):
        wr.p(t.rows[i].cells[0], k, reuse=True)
        wr.p(t.rows[i].cells[1], [(": ", False), (v, bold_value)], reuse=True)
    return t


def _box(cell, color=TEAL, sz=12, fill=None):
    _cell_borders(cell, top="single", left="single", bottom="single", right="single")
    b = cell._tc.get_or_add_tcPr().find(qn("w:tcBorders"))
    for e in b:
        e.set(qn("w:sz"), str(sz))
        e.set(qn("w:color"), color)
    if fill:
        _shade(cell, fill)


def _sign_block(doc, wr, W, kolom: list[tuple[str, str, list[str]]], tempat_tanggal: str | None = None):
    """Blok tanda tangan tanpa garis. kolom = [(peran, nama_tag, [baris jabatan/NIP])]."""
    if tempat_tanggal:
        wr.p(doc, tempat_tanggal, align=RIGHT, sb=8, sa=2, keep_next=True)
    n = len(kolom)
    t = doc.add_table(rows=3, cols=n)
    _tbl_setup(t, _split(W, [1] * n), borders=False)
    for row in t.rows:
        _no_split(row)
    _row_height(t.rows[1], 2.0)
    for i, (peran, nama, baris) in enumerate(kolom):
        wr.p(t.rows[0].cells[i], [(peran, True)], align=CENTER, reuse=True)
        wr.p(t.rows[1].cells[i], "", reuse=True)
        wr.p(t.rows[2].cells[i], [(nama, True)], align=CENTER, reuse=True)
        for b in baris:
            wr.p(t.rows[2].cells[i], b, align=CENTER)


# --------------------------------------------------------------------------- #
# Surat Hasil Pemeriksaan (SHP)
# --------------------------------------------------------------------------- #
def build_shp(kop_path: Path, out_path: Path, m: dict, sz: float = 10) -> None:
    FONT, SZ = "Arial", sz
    doc = _prepare_doc(kop_path, m, FONT, SZ)
    wr = Writer(FONT, SZ)
    W = _content_width_tw(m)

    wr.p(doc, [("SURAT HASIL PEMERIKSAAN", True)], align=CENTER, size=13)
    wr.p(doc, "NO: {{ no_shp }}", align=CENTER, sa=8)
    wr.p(doc, [("Pada hari ini, ", False),
               ("{{ hari_shp }} tanggal {{ tgl_shp_dd }} bulan {{ bulan_shp }} tahun {{ tahun_shp }}", True),
               (", sesuai dengan:", False)], sa=2)
    _kv(doc, wr, W, [
        ("Nomor Surat Pesanan", "{{ no_sp }}"),
        ("Tanggal", "{{ tanggal_sp_hari }}"),
        ("Nama Pekerjaan", cc.NAMA_PAKET),
        ("Tahun", "{{ tahun_sp }}"),
    ], label_ratio=32, bold_value=True)  # sama dengan tabel identitas agar ":" sejajar
    wr.p(doc, "Yang bertandatangan di bawah ini:", sb=6, sa=2)
    _kv(doc, wr, W, [
        ("Nama", "{{ nama_kepala_mi }}"),
        ("Jabatan", "Kepala Madrasah"),
        ("Nama Satuan Pendidikan", "{{ nama_mi }}"),
        ("Alamat Satuan Pendidikan", "{{ alamat_mi }}"),
        ("No. Telepon", "{{ telp_mi }}"),
    ], label_ratio=32, bold_value=True)
    wr.p(doc, [("Dengan ini menyatakan bahwa telah dilakukan pemeriksaan atas hasil pekerjaan yang diserahkan oleh ", False),
               ("{{ nama_perusahaan }}", True),
               (", dan hasil pekerjaan tersebut telah sesuai dengan pesanan sebagaimana rincian pekerjaan berikut.", False)],
         align=JUSTIFY, sb=8, sa=4, line=1.1)

    _sign_block(doc, wr, W, [
        ("PIHAK PERTAMA", "{{ nama_direktur }}", ["{{ jabatan_direktur }}"]),
        ("PIHAK KEDUA", "{{ nama_kepala_mi }}", ["NIP. {{ nip_kepala_mi }}"]),
    ], tempat_tanggal="{{ tempat_tanggal_shp }}")

    wr.p(doc, [("Rincian Pekerjaan:", True)], sb=10, sa=3, keep_next=True, color=TEXT)
    t = doc.add_table(rows=2, cols=5)
    _tbl_setup(t, _split(W, [6, 44, 16, 17, 17]), borders=True)
    for cell, h in zip(t.rows[0].cells, ["No", "Nama Barang/Jasa", "Jumlah", "Spesifikasi", "Kondisi"]):
        wr.p(cell, [(h, True)], align=CENTER, size=min(SZ, 9.5), reuse=True)
    r = t.rows[1].cells
    wr.p(r[0], "1", align=CENTER, reuse=True)
    wr.p(r[1], cc.NAMA_PAKET, reuse=True, size=min(SZ, 9.5))
    for item in cc.ITEM_PAKET:
        wr.bullet(r[1], item, size=min(SZ, 9))
    wr.p(r[2], "{{ qty_paket }} Paket", align=CENTER, reuse=True)
    wr.p(r[3], "Sesuai", align=CENTER, reuse=True)
    wr.p(r[4], "Baik", align=CENTER, reuse=True)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


# --------------------------------------------------------------------------- #
# Berita Acara Pengiriman (BAP)
# --------------------------------------------------------------------------- #
def build_bap(kop_path: Path, out_path: Path, m: dict, sz: float = 10) -> None:
    FONT, SZ = "Arial", sz
    doc = _prepare_doc(kop_path, m, FONT, SZ)
    wr = Writer(FONT, SZ)
    W = _content_width_tw(m)

    wr.p(doc, [("BERITA ACARA PENGIRIMAN", True)], align=CENTER, size=13)
    wr.p(doc, "NO: {{ no_bap }}", align=CENTER, sa=8)
    wr.p(doc, [("Pada hari ini, ", False),
               ("{{ hari_terima }} tanggal {{ tgl_terima_dd }} bulan {{ bulan_terima }} tahun {{ tahun_terima }}", True),
               (", sesuai dengan:", False)], sa=2)
    _kv(doc, wr, W, [
        ("Nomor Surat Pesanan", "{{ no_sp }}"),
        ("Nama Pekerjaan", cc.NAMA_PAKET),
        ("Tanggal Pemesanan", "{{ tanggal_pesan_num }}"),
        ("Tanggal Pengiriman", "{{ tanggal_terima_num }}"),
        ("Metode Pengiriman", "{{ metode_pengiriman }}"),
    ], label_ratio=32, bold_value=True)

    wr.p(doc, "Kami yang tercantum di bawah ini:", sb=6, sa=2)
    _kv(doc, wr, W, [
        ("1.  Nama", "{{ nama_direktur }}"),
        ("      Jabatan", "{{ jabatan_direktur }}"),
        ("      Nama Perusahaan", "{{ nama_perusahaan }}"),
        ("      Alamat Perusahaan", "{{ alamat_perusahaan }}"),
        ("      No. Telepon", "{{ telp_perusahaan }}"),
    ], label_ratio=32, bold_value=True)
    wr.p(doc, [("Sebagai pihak yang mengirimkan, selanjutnya disebut ", False), ("PIHAK PERTAMA", True)], sb=2, sa=4)
    _kv(doc, wr, W, [
        ("2.  Nama", "{{ nama_kepala_mi }}"),
        ("      Jabatan", "Kepala Madrasah"),
        ("      Nama Satdik", "{{ nama_mi }}"),
        ("      Alamat Satdik", "{{ alamat_mi }}"),
        ("      No. Telepon", "{{ telp_mi }}"),
    ], label_ratio=32, bold_value=True)
    wr.p(doc, [("Sebagai pihak yang menerima, selanjutnya disebut ", False), ("PIHAK KEDUA", True)], sb=2, sa=6)

    wr.p(doc, [
        ("PIHAK PERTAMA", True),
        (" telah mengirimkan hasil pekerjaan Pengadaan Barang/Jasa berupa ", False),
        (cc.NAMA_PAKET, True),
        (" kepada ", False), ("PIHAK KEDUA", True),
        (" melalui metode pengiriman ", False), ("{{ metode_pengiriman }}", True),
        (", dan barang telah sampai di alamat satuan pendidikan ", False), ("PIHAK KEDUA", True),
        (" dalam jumlah yang lengkap dan kondisi yang baik sesuai dengan rincian berikut.", False),
    ], align=JUSTIFY, sa=4, line=1.1).paragraph_format.first_line_indent = Cm(1.0)

    wr.p(doc, [("Rincian Pengiriman:", True)], sb=4, sa=3, keep_next=True, color=TEXT)
    t = doc.add_table(rows=2, cols=5)
    _tbl_setup(t, _split(W, [6, 44, 16, 17, 17]), borders=True)
    for cell, h in zip(t.rows[0].cells, ["No", "Nama Barang/Jasa", "Jumlah Dikirim", "Jumlah Diterima", "Kondisi"]):
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        wr.p(cell, [(h, True)], align=CENTER, size=min(SZ, 9.5), reuse=True)
    r = t.rows[1].cells
    wr.p(r[0], "1", align=CENTER, reuse=True)
    wr.p(r[1], cc.NAMA_PAKET, reuse=True, size=min(SZ, 9.5))
    for item in cc.ITEM_PAKET:
        wr.bullet(r[1], item, size=min(SZ, 9))
    wr.p(r[2], "{{ qty_paket }} Paket", align=CENTER, reuse=True)
    wr.p(r[3], "{{ qty_paket }} Paket", align=CENTER, reuse=True)
    wr.p(r[4], "Baik", align=CENTER, reuse=True)
    for row in t.rows:
        _no_split(row)

    wr.p(doc, [("Demikian Berita Acara Pengiriman ini dibuat dengan sebenarnya untuk dipergunakan sebagaimana "
                "seharusnya.", False)], align=JUSTIFY, sb=6, line=1.1).paragraph_format.first_line_indent = Cm(1.0)

    _sign_block(doc, wr, W, [
        ("PIHAK PERTAMA", "{{ nama_direktur }}", ["{{ jabatan_direktur }}"]),
        ("PIHAK KEDUA", "{{ nama_kepala_mi }}", ["NIP. {{ nip_kepala_mi }}"]),
    ], tempat_tanggal="{{ tempat_tanggal_bast }}")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


# --------------------------------------------------------------------------- #
# Invoice
# --------------------------------------------------------------------------- #
def build_inv(kop_path: Path, out_path: Path, m: dict, sz: float = 10) -> None:
    FONT, SZ = "Arial", sz
    doc = _prepare_doc(kop_path, m, FONT, SZ)
    wr = Writer(FONT, SZ)
    W = _content_width_tw(m)
    tbl_sz = min(SZ, 9.5)

    # Judul + nomor
    t = doc.add_table(rows=1, cols=2)
    _tbl_setup(t, _split(W, [50, 50]), borders=False)
    wr.p(t.rows[0].cells[0], [("INVOICE", True)], size=14, reuse=True)
    wr.p(t.rows[0].cells[1], [("NO: {{ no_inv }}", True)], align=RIGHT, reuse=True)
    wr.p(t.rows[0].cells[1], "Tanggal Dokumen : {{ tanggal_inv_num }}", align=RIGHT)
    wr.p(doc, "", size=4)

    # Dari / Untuk
    t = doc.add_table(rows=1, cols=2)
    _tbl_setup(t, _split(W, [50, 50]), borders=False)
    l, r = t.rows[0].cells
    wr.p(l, [("Dari", True)], size=SZ + 0.5, reuse=True, color=TEXT)
    wr.p(l, [("{{ nama_perusahaan }}", True)])
    wr.p(l, "{{ alamat_perusahaan }}")
    wr.p(l, "Kontak: {{ telp_perusahaan }}")
    wr.p(l, "NPWP: {{ npwp_perusahaan }}")
    wr.p(l, [("Pembayaran", True)], sb=6, color=TEXT, size=SZ + 0.5)
    wr.p(l, [("Nama Bank: ", False), ("{{ nama_bank_va }}", True)])
    wr.p(l, [("No. Rekening: ", False), ("{{ nomor_va }}", True)])
    wr.p(r, [("Untuk", True)], size=SZ + 0.5, reuse=True, color=TEXT)
    wr.p(r, [("{{ nama_mi }}", True)])
    wr.p(r, "NPSN: {{ npsn_mi }}")
    wr.p(r, "{{ alamat_mi }}")
    wr.p(r, "Kontak: {{ telp_mi }}")
    wr.p(r, "Perwakilan: {{ nama_kepala_mi }}")

    wr.p(doc, [("Metode Pengiriman: ", True), ("{{ metode_pengiriman }}", False)], sb=8)
    wr.p(doc, [("Catatan Pesanan: ", True), ("{{ catatan_pesanan }}", False)], sa=6)

    # Tabel barang
    t = doc.add_table(rows=2, cols=6)
    _tbl_setup(t, _split(W, [5, 29, 16, 19, 11, 20]), borders=True)
    heads = ["No", "Barang/jasa", "Harga sebelum PPN", "PPN per Item", "Kuantitas",
             "Total Harga sebelum PPN"]
    for cell, h in zip(t.rows[0].cells, heads):
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        wr.p(cell, [(h, True)], align=CENTER, size=tbl_sz, reuse=True)
    r = t.rows[1].cells
    wr.p(r[0], "1", align=CENTER, size=tbl_sz, reuse=True)
    wr.p(r[1], [(cc.NAMA_PAKET, True)], size=tbl_sz, reuse=True)
    wr.p(r[1], "{{ qty_paket }} X Rp. {{ harga_satuan_inv }} = Rp. {{ total_harga_inv }}", size=tbl_sz - 1, sb=2)
    wr.p(r[2], "Rp. {{ harga_sblm_ppn_satuan }}", align=RIGHT, size=tbl_sz, reuse=True)
    wr.p(r[3], "Rp. {{ ppn_satuan }}", align=RIGHT, size=tbl_sz, reuse=True)
    wr.p(r[4], "{{ qty_paket }}", align=CENTER, size=tbl_sz, reuse=True)
    wr.p(r[5], "Rp. {{ total_sblm_ppn }}", align=RIGHT, size=tbl_sz, reuse=True)
    for row in t.rows:
        _no_split(row)

    wr.p(doc, "", size=4)
    # Ringkasan pajak (rata kanan, tanpa garis kecuali grand total)
    rows = [
        ("Total Harga", "{{ total_sblm_ppn }}", False),  # Total Harga sebelum PPN
        ("DPP Nilai Lain (Barang/Jasa)", "{{ dpp_lain }}", False),
        ("PPN (12%)", "{{ ppn_total }}", False),
        ("DPP Nilai Lain (Ongkos Kirim)", "{{ ong_dpp }}", False),
        ("PPN (12%)", "{{ ong_ppn }}", False),
        ("GRAND TOTAL", "{{ grand_total }}", True),
    ]
    t = doc.add_table(rows=len(rows), cols=2)
    _tbl_setup(t, _split(int(W * 0.62), [62, 38]), borders=False)
    t.alignment = WD_TABLE_ALIGNMENT.RIGHT
    for row, (k, v, tebal) in zip(t.rows, rows):
        wr.p(row.cells[0], [(k, tebal)], size=tbl_sz, reuse=True)
        wr.p(row.cells[1], [("Rp. " + v, tebal)], align=RIGHT, size=tbl_sz, reuse=True)
        if tebal:
            for c in row.cells:
                _cell_borders(c, top="single", bottom="single")
                _shade(c, "F0FDFA")
        _no_split(row)
    wr.p(doc, "*PPN yang dikenakan telah menggunakan perhitungan terbaru sesuai dengan PMK No. 131 Tahun 2024.",
         size=8, sb=4, sa=8)

    # Kotak tagihan
    t = doc.add_table(rows=1, cols=1)
    _tbl_setup(t, [W], borders=False)
    c = t.rows[0].cells[0]
    _box(c, fill="F0FDFA")
    wr.p(c, [("Tagihan Sekolah", True)], reuse=True)
    wr.p(c, [("Rp. {{ grand_total }}", True)], size=16, color=TEXT, sb=2)
    wr.p(c, [("{{ grand_terbilang }}", False, True)], sb=2)
    wr.p(c, "Catatan: biaya transfer antar bank (jika ada) tidak termasuk dalam nominal tagihan dan menjadi "
            "tanggungan pengirim.", size=8, sb=4)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


# --------------------------------------------------------------------------- #
# Kuitansi / Bukti Pembayaran
# --------------------------------------------------------------------------- #
def build_kui(kop_path: Path, out_path: Path, m: dict, sz: float = 10) -> None:
    FONT, SZ = "Arial", sz
    doc = _prepare_doc(kop_path, m, FONT, SZ)
    wr = Writer(FONT, SZ)
    W = _content_width_tw(m)

    wr.p(doc, [("Kuitansi/Bukti Pembayaran", True)], size=14, sa=8)
    t = _kv(doc, wr, W, [
        ("Nomor", "{{ no_kui }}"),
        ("Satuan Pendidikan", "{{ nama_mi }}"),
        ("Total Tagihan", "Rp. {{ grand_total }}"),
        ("Terbilang", "{{ grand_terbilang }}"),
        ("Tanggal Pemesanan", "{{ tanggal_pesan_num }}"),
        ("Tanggal Pembayaran", "{{ tanggal_bayar_num }}"),
        ("Untuk Pembayaran", "Pembayaran Barang/Jasa berupa " + cc.NAMA_PAKET + " dengan nomor pesanan {{ no_sp }}"),
    ], label_ratio=30)
    for row in t.rows:
        _no_split(row)

    wr.p(doc, "", size=14)
    t = doc.add_table(rows=1, cols=2)
    _tbl_setup(t, _split(W, [45, 55]), borders=False)
    c = t.rows[0].cells[0]
    wr.p(c, "Diterbitkan Atas Nama", reuse=True)
    wr.p(c, [("{{ nama_perusahaan_upper }}", True)])
    _spacer = wr.p(c, "", sb=0)
    _spacer.paragraph_format.space_before = Pt(46)
    wr.p(c, [("{{ nama_direktur_upper }}", True)])
    wr.p(c, "{{ jabatan_direktur_upper }}")
    wr.p(t.rows[0].cells[1], "", reuse=True)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


BUILDERS = {"SP": build_sp, "SHP": build_shp, "BAST": build_bast, "BAP": build_bap, "INV": build_inv, "KUI": build_kui}
MAX_HALAMAN = {"SP": 1, "SHP": 1, "BAST": 2, "BAP": 1, "INV": 1, "KUI": 1}
BUILD_VERSION = "3-banper-8"  # naikkan bila tata letak template berubah -> template otomatis dibangun ulang (dengan backup)


# --------------------------------------------------------------------------- #
# Kop dummy (bila file kop asli belum ada)
# --------------------------------------------------------------------------- #
def make_dummy_kop(path: Path, nama_resmi: str, alamat: str = "") -> None:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(A4_W_CM), Cm(A4_H_CM)
    hdr = sec.header
    p = hdr.paragraphs[0]
    p.alignment = CENTER
    r = p.add_run(nama_resmi.upper())
    _set_font(r, "Arial", 16, bold=True)
    if alamat:
        p2 = hdr.add_paragraph()
        p2.alignment = CENTER
        _set_font(p2.add_run(alamat), "Arial", 9)
    pPr = (hdr.paragraphs[-1])._element.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    bt = OxmlElement("w:bottom")
    for k, v in (("val", "single"), ("sz", "12"), ("space", "4"), ("color", "000000")):
        bt.set(qn(f"w:{k}"), v)
    bdr.append(bt)
    pPr.append(bdr)
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


# --------------------------------------------------------------------------- #
# API publik
# --------------------------------------------------------------------------- #
def _sample_context(perusahaan: str | None = None) -> dict:
    """Data contoh terpanjang yang masuk akal, untuk menguji muat-tidaknya halaman."""
    from datetime import date

    import order_logic as ol

    inp = dict(
        nama_mi="Madrasah Ibtidaiyah Negeri 1 Kabupaten Sidoarjo", tanggal_sp=date(2026, 12, 11),
        waktu_pengerjaan="7 (tujuh) hari kalender", waktu_penyelesaian="18 Desember 2026",
        qty_paket=120, nama_kepala_mi="Drs. H. Ahmad Fauzi, M.Pd.", nip_kepala_mi="196609161988031003",
        alamat_mi="Jl. Raya Waru No. 10, Kec. Waru, Kab. Sidoarjo, Prov. Jawa Timur",
        telp_mi="081234567890", kota_mi="Kab. Sidoarjo", npsn_mi="20215764", npwp_mi="00.000.000.0-000.000",
        tanggal_bayar="20/12/2026", nama_bank_va="Bank Jateng", nomor_va="0201900000003052",
        batas_waktu_bayar="31/12/2026 10:30:29", catatan_pesanan="Barang dikirim sebelum jam 12.00 ke ruang guru",
        ongkir=50000,
    )
    rec = ol.buat_record(inp, perusahaan or next(iter(cc.load_companies())), 1)
    return ol.build_context(rec)


def _jumlah_halaman(docx_path: Path, ctx: dict) -> int:
    import pymupdf

    from doc_engine import docx_to_pdf, render_docx

    pdf = docx_to_pdf(render_docx(docx_path, ctx))
    return len(pymupdf.open(stream=pdf, filetype="pdf"))


def build_documents_from_letterhead(kop_path: Path, outputs: dict[str, Path], perusahaan: str | None = None) -> dict:
    """Bangun dokumen (kode -> path keluaran) di atas kop. Font diturunkan bertahap sampai muat."""
    m = detect_margins(kop_path)
    ctx = _sample_context(perusahaan)
    sizes = (10, 9.5, 9, 8.5, 8)
    for kode, target in outputs.items():
        builder, max_pages = BUILDERS[kode], MAX_HALAMAN[kode]
        for sz in sizes:
            builder(kop_path, target, m, sz)
            try:
                if _jumlah_halaman(target, ctx) <= max_pages:
                    break
            except Exception as exc:  # pragma: no cover
                print(f"[peringatan] cek halaman {kode} gagal ({exc}); pakai ukuran {sz}")
                break
        m[f"font_{kode.lower()}"] = sz
    return m


def build_templates_from_letterhead(kop_path: Path, sp_out: Path, bast_out: Path,
                                    perusahaan: str | None = None) -> dict:
    """Kompatibilitas lama: hanya SP & BAST."""
    return build_documents_from_letterhead(kop_path, {"SP": sp_out, "BAST": bast_out}, perusahaan)


def _versi_file() -> Path:
    return cc.TEMPLATE_DIR / ".build_version"


def ensure_templates(force: bool = False) -> list[str]:
    """Pastikan template semua dokumen (SP, SHP, BAST, BAP, INV, KUI) semua perusahaan ada & sesuai versi.

    * Dokumen yang diunggah manual (custom_docs) tidak pernah ditimpa.
    * Bila BUILD_VERSION berubah, template hasil bangun otomatis dibuat ulang; file lama
      dicadangkan dulu ke templates/backup_<waktu>/.
    """
    import shutil
    from datetime import datetime

    log = []
    vf = _versi_file()
    usang = (vf.read_text().strip() if vf.exists() else "") != BUILD_VERSION
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    for nama, c in cc.load_companies().items():
        custom = set(c.get("custom_docs", []))
        paths = {k: cc.BASE_DIR / c[f"{k.lower()}_template"] for k in cc.DOKUMEN}
        todo = {k: p for k, p in paths.items()
                if k not in custom and (force or usang or not p.exists())}
        if not todo:
            continue
        kop = cc.BASE_DIR / c.get("kop_template", "")
        if not (c.get("kop_template") and kop.exists()):
            kop = cc.KOP_DIR / f"kop_dummy_{cc.slugify(nama)}.docx"
            make_dummy_kop(kop, c["nama_resmi"], c.get("alamat", ""))
            log.append(f"{nama}: kop asli tidak ditemukan -> memakai kop dummy")
        for p in todo.values():  # cadangkan file lama sebelum ditimpa
            if p.exists():
                bk = cc.TEMPLATE_DIR / f"backup_{stamp}"
                bk.mkdir(exist_ok=True)
                shutil.copy(p, bk / p.name)
        m = build_documents_from_letterhead(kop, todo, nama)
        log.append(f"{nama}: dibuat {', '.join(todo)} (area body {m['top']} cm dari atas, {m['bottom']} cm dari bawah)")
    vf.parent.mkdir(exist_ok=True)
    vf.write_text(BUILD_VERSION)
    return log


if __name__ == "__main__":
    for line in ensure_templates(force="--force" in sys.argv) or ["Semua template sudah ada."]:
        print(line)