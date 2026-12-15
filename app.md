"""Generator Dokumen Pengadaan (SP, SHP, BAST, BAP, Invoice, Kuitansi) multi-perusahaan.

Jalankan:  streamlit run app.py
"""
from __future__ import annotations

import hashlib
import inspect
import io
import json
import re
import shutil
import tempfile
from datetime import date, timedelta
from html import escape as esc
from pathlib import Path

import pandas as pd
import streamlit as st

import batch_excel
import config_companies as cc
import create_dummy_templates as cdt
import doc_engine as de
import order_logic as ol
from sheets_db import NomorBentrok, get_db
from utils import format_ribuan, safe_filename

st.set_page_config(
    page_title="Generator Dokumen Pengadaan",
    page_icon="🧾",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# =========================================================================== #
# TAMPILAN — mengikuti gaya tools lama (DocGen Pengadaan):
# font Poppins, hero teal, kartu putih bersudut membulat, tombol outline teal,
# tombol utama oranye. CSS + HTML helper digabung di satu tempat.
# =========================================================================== #
CSS = """
<link href="https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700&display=swap" rel="stylesheet">
<style>
html, body, .stApp, .stApp *:not([data-testid="stIconMaterial"]):not([class*="material"]):not(svg):not(path) {font-family:'Poppins',sans-serif;}
[data-testid="stIconMaterial"], [class*="material-symbols"], [class*="material-icons"] {font-family:'Material Symbols Rounded','Material Icons' !important;}
.stApp {background:#f8fafc;}
.block-container {padding-top: 1.6rem; max-width: 1280px;}
#MainMenu, footer {visibility: hidden;}
header[data-testid="stHeader"] {background: transparent;}

/* Hero */
.hero {display:flex;align-items:center;gap:22px;background:linear-gradient(120deg,#0f766e,#14b8a6);color:#fff;padding:26px 32px;border-radius:16px;margin-bottom:16px;box-shadow:0 4px 16px rgba(15,118,110,.28);}
.hero .ico {flex:0 0 auto;width:82px;height:82px;border-radius:20px;background:rgba(255,255,255,.2);display:flex;align-items:center;justify-content:center;}
.hero .ico svg {width:52px;height:52px;}
.hero h1 {margin:0;padding:0;font-weight:700;color:#fff;font-size:2.5rem;line-height:1.15;letter-spacing:-.5px;}
.hero span {opacity:.95;font-size:1.05rem;display:block;margin-top:4px;}

/* Kartu putih */
div[data-testid="stMetric"], div[data-testid="stExpander"], div[data-testid="stForm"] {background:#fff;border-radius:12px;padding:10px 14px;box-shadow:0 1px 6px rgba(15,23,42,.08);border:none;}
div[data-testid="stForm"] {padding:18px 22px;}
div[data-testid="stExpander"] summary p {font-weight:600;font-size:1rem;color:#0f172a;}
div[data-testid="stMetricLabel"] p {font-size:.72rem !important;} div[data-testid="stMetricValue"] {font-size:1.05rem !important;color:#111;font-weight:600;}
div[data-testid="stAlert"] {border-radius:12px;}
div[data-testid="stDataFrame"] {border-radius:12px;overflow:hidden;box-shadow:0 1px 6px rgba(15,23,42,.08);}
section[data-testid="stFileUploaderDropzone"] {border:2px dashed #99f6e4;border-radius:14px;background:#f0fdfa;}

/* Tombol */
.stButton>button, .stDownloadButton>button, [data-testid="stFormSubmitButton"]>button {border-radius:10px;border:1.5px solid #0f766e;color:#111;font-weight:500;background:#fff;}
.stButton>button:hover, .stDownloadButton>button:hover, [data-testid="stFormSubmitButton"]>button:hover {border-color:#14b8a6;color:#111;}
.stButton>button[kind="primary"], .stDownloadButton>button[kind="primary"], [data-testid="stFormSubmitButton"]>button[kind="primaryFormSubmit"],
button[data-testid="stBaseButton-primary"], button[data-testid="stBaseButton-primaryFormSubmit"] {background:#f54601 !important;border-color:#f54601 !important;color:#fff !important;}
button[data-testid="stBaseButton-primary"]:hover, button[data-testid="stBaseButton-primaryFormSubmit"]:hover {background:#d93d00 !important;border-color:#d93d00 !important;}
button[data-testid="stBaseButton-primary"]:disabled {background:#cbd5e1 !important;border-color:#cbd5e1 !important;}

/* Tab & navigasi */
.stTabs [aria-selected="true"], .stTabs [aria-selected="true"] p {color:#111 !important;}
button[data-testid="stBaseButton-segmented_controlActive"], button[data-testid="stBaseButton-segmented_controlActive"] p, button[data-testid="stBaseButton-segmented_controlActive"] span {color:#111 !important;}
div[data-testid="stAlert"] p, div[data-testid="stAlert"] li {color:#111 !important;}
div[data-baseweb="tab-highlight"] {background-color:#0f766e !important;}
.st-key-nav {margin-bottom:8px;}
.st-key-nav button {font-weight:500;padding:.45rem 1.3rem;}

input::placeholder, textarea::placeholder {color:#a8b0bd !important;opacity:1 !important;font-style:italic;}
.hint {background:#f1f5f9;border:1px dashed #cbd5e1;color:#64748b;border-radius:10px;padding:8px 14px;font-size:.85rem;margin-bottom:10px;}

/* Komponen khusus aplikasi */
.kartu {display:flex;gap:14px;align-items:center;background:#f8fafc;border-radius:12px;padding:12px 16px;margin:6px 0 4px 0;border-left:5px solid #14b8a6;}
.kartu .av {width:42px;height:42px;border-radius:12px;background:#ccfbf1;color:#111;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:1.15rem;flex:none;}
.kartu .n {font-weight:600;font-size:.98rem;color:#0f172a;}
.kartu .d {color:#64748b;font-size:.82rem;margin-top:2px;line-height:1.55;}
.nomor-grid {display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:10px;margin:4px 0 12px 0;}
.nomor {background:#f0fdfa;border:1.5px dashed #5eead4;border-radius:12px;padding:8px 14px;}
.nomor small {display:block;color:#64748b;font-size:.7rem;text-transform:uppercase;letter-spacing:.04em;}
.nomor code {font-family:ui-monospace,Menlo,Consolas,monospace !important;font-size:.85rem;background:none;padding:0;color:#0f172a;word-break:break-all;}
.judul {font-weight:600;font-size:1.08rem;color:#0f172a;margin:14px 0 6px 0;}

@media (max-width: 640px) {
  .hero {padding:18px 20px;gap:14px;} .hero .ico {width:56px;height:56px;border-radius:14px;} .hero .ico svg {width:34px;height:34px;}
  .hero h1 {font-size:1.6rem;} .block-container {padding-left:1rem;padding-right:1rem;}
}
</style>
"""
# Baris kosong di dalam blok HTML memutus parser Markdown -> CSS tampil sebagai teks. Buang semuanya.
st.markdown("\n".join(l.strip() for l in CSS.strip().splitlines() if l.strip()), unsafe_allow_html=True)


def html(s: str) -> None:
    """Tulis blok HTML (tanpa indentasi/baris kosong agar tidak dianggap kode oleh Markdown)."""
    st.markdown("\n".join(line.strip() for line in s.strip().splitlines() if line.strip()), unsafe_allow_html=True)


def hero_global() -> None:
    html("""
<div class="hero">
<div class="ico"><svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/><path d="M8 13h8M8 17h8M8 9h2"/></svg></div>
<div><h1>Generator Dokumen Pengadaan</h1><span>SP • SHP • BAST • BAP • Invoice • Kuitansi — Banper Menulis Siswa Kelas I dan II MI</span></div>
</div>""")


def hint(teks: str) -> None:
    html(f'<div class="hint">{teks}</div>')


def judul(teks: str) -> None:
    html(f'<div class="judul">{teks}</div>')


def tampilkan_peringatan() -> None:
    """Pesan sekali-tampil yang diset sebelum st.rerun()."""
    flash = st.session_state.pop("flash", None)
    if flash:
        st.success(flash)
    msg = st.session_state.pop("peringatan", None)
    if msg:
        st.warning(msg)


ADD_OPT = "+ Tambah / custom perusahaan baru"


# --------------------------------------------------------------------------- #
# Resource bersama
# --------------------------------------------------------------------------- #
@st.cache_resource(show_spinner="Menyiapkan template…")
def _siapkan_template() -> list[str]:
    return cdt.ensure_templates()


@st.cache_resource(show_spinner="Menghubungkan ke database…")
def _db():
    return get_db(st.secrets, cc.DATA_DIR)


_siapkan_template()
try:
    DB = _db()
    DB_ERROR = None
except Exception as exc:  # kredensial salah, spreadsheet tidak dibagikan, dll.
    DB, DB_ERROR = None, str(exc)

COMPANIES = cc.load_companies()


# --------------------------------------------------------------------------- #
# Kode perusahaan pada nomor dokumen (mis. 001/SP/SP001/SJM/XII/2026)
# Kode diset langsung per perusahaan, tidak dibuat otomatis dari nama.
# Isi di sini untuk perusahaan yang sudah ada: "Nama pendek di dropdown": "KODE".
# Perusahaan yang ditambah lewat aplikasi mengisi kodenya sendiri pada formulir.
# --------------------------------------------------------------------------- #
KODE_PERUSAHAAN: dict[str, str] = {
    "Ladang Artha Raya": "LAR",
    "GKS": "GKS",
    "Danadyaksa": "DW",
    "Abyakta": "ABP",
}


_BADAN_USAHA = {"cv", "pt", "ud", "pd", "fa", "po", "tb", "firma", "koperasi", "kop", "yayasan", "toko"}
_PENGHUBUNG = {"dan", "and", "of", "the", "untuk"}


def singkatan_perusahaan(nama: str) -> str:
    """'CV Sinar Jaya Makmur' -> 'SJM'; satu kata -> 3 huruf pertama. Hanya cadangan bila kode belum diset."""
    kata = re.findall(r"[A-Za-z0-9]+", str(nama))
    inti = [k for k in kata if k.lower() not in _BADAN_USAHA | _PENGHUBUNG] or kata
    if not inti:
        return ""
    if len(inti) == 1:
        return inti[0][:3].upper()
    return "".join(k[0] for k in inti[:4]).upper()


def kode_diset_manual(nama: str) -> bool:
    """True bila kode perusahaan sengaja diatur (KODE_PERUSAHAAN, atau disimpan lewat menu Perusahaan & Template)."""
    c = COMPANIES.get(nama, {})
    tersimpan = str(c.get("kode_nomor", "")).strip()
    bawaan = str(cc.KODE_NOMOR_DEFAULT).strip()
    return nama in KODE_PERUSAHAAN or bool(tersimpan and (tersimpan.upper() != bawaan.upper() or c.get("kode_manual")))


def kode_perusahaan(nama: str) -> str:
    """Urutan: KODE_PERUSAHAAN -> kode yang diatur sendiri -> singkatan nama perusahaan (bukan lagi SKS untuk semua)."""
    if nama in KODE_PERUSAHAAN:
        return KODE_PERUSAHAAN[nama].strip().upper()
    c = COMPANIES.get(nama, {})
    if kode_diset_manual(nama):
        return str(c.get("kode_nomor", "")).strip().upper()
    return singkatan_perusahaan(c.get("nama_resmi") or nama) or str(cc.KODE_NOMOR_DEFAULT).strip().upper()


def buat_record(inp: dict, perusahaan: str, seq: int) -> dict:
    """ol.buat_record + (1) rekening tujuan diambil dari data perusahaan, bukan isian pesanan,
    (2) segmen kode pada semua nomor dokumen = kode perusahaan yang dipilih."""
    c = COMPANIES.get(perusahaan, {})
    bank, rekening = str(c.get("bank", "")).strip(), str(c.get("no_rekening", "")).strip()
    if bank or rekening:
        inp = {**inp, "nama_bank_va": bank, "nomor_va": rekening}
    rec = ol.buat_record(inp, perusahaan, seq)
    kode = kode_perusahaan(perusahaan)
    usang = {str(cc.KODE_NOMOR_DEFAULT).strip(), str(c.get("kode_nomor", "")).strip()} - {"", kode}
    if usang:
        for k, v in list(rec.items()):
            if k.startswith(("no_", "nomor")) and isinstance(v, str) and "/" in v:
                rec[k] = "/".join(kode if p in usang else p for p in v.split("/"))
    return rec


# Kolom tanda tangan yang datanya kosong dicetak titik-titik supaya bisa diisi tangan.
TITIK_ISI = "." * 25
_KUNCI_TTD = re.compile(r"^(nama|nip)_(kepala|direktur|pemeriksa|penerima|ttd|petugas|pembeli|penyedia)")


def build_context(rec: dict) -> dict:
    rec = {**rec, "kota_mi": kapital_awal(rec.get("kota_mi", ""))}  # Kota/Kab. selalu: huruf awal besar, sisanya kecil
    ctx = ol.build_context(rec)
    # Rekening dipasang langsung dari config (juga untuk preview & cetak ulang pesanan lama).
    c = COMPANIES.get(rec.get("perusahaan"), {})
    for tag, kunci in (("nama_bank_va", "bank"), ("nomor_va", "no_rekening")):
        nilai = str(c.get(kunci, "")).strip()
        if nilai:
            ctx[tag] = nilai
    for k, v in list(ctx.items()):
        if _KUNCI_TTD.match(k) and (v is None or str(v).strip() in ("", "-")):
            ctx[k] = TITIK_ISI
    return ctx


@st.cache_data(ttl=30, show_spinner=False)
def seq_preview() -> int:
    """Nomor urut berikutnya untuk preview (di-cache singkat agar Sheets tidak dipanggil tiap ketikan)."""
    return DB.next_sequence()


# --------------------------------------------------------------------------- #
# Helper
# --------------------------------------------------------------------------- #
def generate_files(record: dict, with_docx: bool = True, gabung: bool = True) -> dict[str, bytes]:
    """Render 6 dokumen (SP, SHP, BAST, BAP, INV, KUI) -> {nama_file: bytes}. Melempar exception bila gagal."""
    ctx = build_context(record)
    kode_list = list(cc.DOKUMEN)
    docx_list = [de.render_docx(cc.template_path(record["perusahaan"], k), ctx) for k in kode_list]
    pdfs = de.docx_to_pdfs(docx_list)  # satu kali jalan LibreOffice untuk semua dokumen
    out: dict[str, bytes] = {}
    for k, d, pdf in zip(kode_list, docx_list, pdfs):
        base = ol.nama_file(record, k)
        out[f"{base}.pdf"] = pdf
        if with_docx:
            out[f"{base}.docx"] = d
    if gabung:
        out[f"Semua_{record['id_pesanan']}_{safe_filename(str(record['nama_mi']))}.pdf"] = de.merge_pdfs(pdfs)
    return out


@st.cache_data(show_spinner="Memperbarui preview…", max_entries=60)
def preview_images(record_json: str, jenis: str) -> list[bytes]:
    """Render SATU dokumen (SP/SHP/BAST/BAP/INV/KUI) menjadi gambar per halaman."""
    import pymupdf

    record = json.loads(record_json)
    ctx = build_context(record)
    pdf = de.docx_to_pdf(de.render_docx(cc.template_path(record["perusahaan"], jenis), ctx))
    doc = pymupdf.open(stream=pdf, filetype="pdf")
    return [p.get_pixmap(dpi=85).tobytes("png") for p in doc]


def kartu_perusahaan(nama: str) -> None:
    c = COMPANIES[nama]
    inisial = esc((c["nama_resmi"].strip() or nama)[:1].upper())
    html(f"""
<div class="kartu"><div class="av">{inisial}</div><div>
<div class="n">{esc(c['nama_resmi'])}</div>
<div class="d">{esc(c['jabatan'])}: <b>{esc(c['direktur'])}</b> &nbsp;•&nbsp; {esc(c['alamat'])} &nbsp;•&nbsp; Telp: {esc(c['telp'])}</div>
</div></div>""")
    if not kode_diset_manual(nama):
        st.caption(f"Kode nomor dokumen: **{kode_perusahaan(nama)}** (singkatan otomatis dari nama perusahaan). "
                   "Bisa diatur sendiri di menu Perusahaan & Template.")
    if c["direktur"].strip() in ("", "-"):
        st.warning(
            f"Nama direktur **{nama}** belum diisi — dokumen akan tercetak “-”. "
            "Lengkapi di menu **Perusahaan & Template**."
        )


def kotak_nomor(rec: dict) -> None:
    kotak = [("ID Pesanan", rec["id_pesanan"])] + [
        (f"Nomor {k}", rec.get(f"no_{k.lower()}", "")) for k in cc.DOKUMEN]
    isi = "".join(f'<div class="nomor"><small>{esc(l)}</small><code>{esc(str(v))}</code></div>' for l, v in kotak)
    html(f'<div class="nomor-grid">{isi}</div>')


def _fmt_tgl(d) -> str:
    return d.strftime("%d/%m/%Y") if d else ""


def input_dari_form(v: dict) -> dict:
    return {
        "nama_mi": v["nama_mi"], "tanggal_sp": v["tanggal_sp"], "tanggal_nego": _fmt_tgl(v["tanggal_nego"]),
        "waktu_pengerjaan": v["waktu_pengerjaan"], "waktu_penyelesaian": v["waktu_penyelesaian"],
        "qty_paket": v["qty_paket"], "harga_satuan": v["harga_satuan"],
        "nama_kepala_mi": v["nama_kepala_mi"], "nip_kepala_mi": v["nip_kepala_mi"],
        "alamat_mi": v["alamat_mi"], "telp_mi": v["telp_mi"], "kota_mi": v["kota_mi"],
        "tanggal_terima": _fmt_tgl(v["tanggal_terima"]),
        # dokumen lanjutan
        "npsn_mi": v.get("npsn_mi", ""), "npwp_mi": v.get("npwp_mi", ""),
        "tanggal_shp": _fmt_tgl(v.get("tanggal_shp")), "tanggal_invoice": _fmt_tgl(v.get("tanggal_invoice")),
        "tanggal_bayar": _fmt_tgl(v.get("tanggal_bayar")),
        "nama_bank_va": v.get("nama_bank_va", ""), "nomor_va": v.get("nomor_va", ""),
        "batas_waktu_bayar": v.get("batas_waktu_bayar", ""), "metode_pengiriman": v.get("metode_pengiriman", ""),
        "catatan_pesanan": v.get("catatan_pesanan", ""), "ongkir": v.get("ongkir", 0),
        "kena_ppn": "Ya" if v.get("kena_ppn", True) else "Tidak", "tarif_pph22": v.get("tarif_pph22", ol.TARIF_PPH22_DEFAULT),
    }


def tombol_unduh(files: dict[str, bytes], key: str) -> None:
    """Satu tombol PDF per dokumen + gabungan 1 PDF + ZIP DOCX."""
    pdfs = {n: b for n, b in files.items() if n.endswith(".pdf") and not n.startswith("Semua_")}
    gabungan = {n: b for n, b in files.items() if n.startswith("Semua_")}
    docxs = {n: b for n, b in files.items() if n.endswith(".docx")}
    cols = st.columns(len(pdfs))
    for col, (n, b) in zip(cols, pdfs.items()):
        col.download_button(f"{n.split('_')[0]} (PDF)", b, file_name=n, mime="application/pdf",
                            key=f"{key}_{n}", width="stretch", type="primary")
    extra = [("gab", n, b, "application/pdf", "Semua dokumen (1 PDF)") for n, b in gabungan.items()]
    if docxs:
        extra.append(("zip", f"{key}_docx.zip", de.make_zip(docxs), "application/zip", "Semua DOCX (ZIP)"))
    if extra:
        cols2 = st.columns(len(extra))
        for col, (tipe, n, b, mime, label) in zip(cols2, extra):
            col.download_button(label, b, file_name=n, mime=mime, key=f"{key}_{tipe}", width="stretch")


DOK_PREVIEW = {"Surat Pesanan": "SP", "SHP": "SHP", "BAST": "BAST", "BAP": "BAP", "Invoice": "INV", "Kuitansi": "KUI"}
DOK_PREVIEW = {k: v for k, v in DOK_PREVIEW.items() if v in cc.DOKUMEN}  # tab hanya untuk dokumen yang terdaftar di config


def segmen(label: str, opsi: list[str], key: str) -> str:
    """Tombol pilihan bergaya tab; selalu mengembalikan satu nilai."""
    if hasattr(st, "segmented_control"):
        v = st.segmented_control(label, opsi, default=opsi[0], key=key, label_visibility="collapsed")
        v = v or st.session_state.get("_seg_" + key, opsi[0])  # None = tombol aktif diklik ulang
    else:
        v = st.radio(label, opsi, horizontal=True, key=key, label_visibility="collapsed")
    st.session_state["_seg_" + key] = v
    return v


def tampil_preview(rec: dict, key: str, tinggi: int = 640) -> None:
    """Preview satu dokumen (dipilih lewat tombol); dokumen lain baru dirender saat dipilih."""
    pilih = segmen("Dokumen", list(DOK_PREVIEW), key=f"{key}_dok")
    jenis = DOK_PREVIEW[pilih]
    try:
        imgs = preview_images(json.dumps({k: v for k, v in rec.items() if k != "timestamp"}, ensure_ascii=False), jenis)
    except Exception as exc:
        st.warning(f"Preview tidak dapat dibuat: {exc}")
        return
    with st.container(height=tinggi):
        for img in imgs:
            st.image(img, width="stretch")


# --------------------------------------------------------------------------- #
# Simpan + generate
# --------------------------------------------------------------------------- #
def proses_konfirmasi(pending: dict) -> None:
    """Simpan + generate. Nomor dicek ulang agar tidak duplikat."""
    seq_sekarang = DB.next_sequence()
    if seq_sekarang != pending["seq_awal"]:
        # ada pesanan baru dari user lain -> nomor berubah, minta periksa lagi
        seq_preview.clear()
        st.session_state["peringatan"] = ("Nomor diperbarui karena ada pesanan baru yang tersimpan. "
                                          "Periksa nomor pada preview, lalu simpan lagi.")
        st.rerun()

    records = pending["records"]
    hasil_files: dict[str, bytes] = {}
    bar = st.progress(0.0, text="Membuat dokumen…")
    try:
        for i, rec in enumerate(records):
            files = generate_files(rec, with_docx=True, gabung=len(records) == 1)
            folder = safe_filename(rec["perusahaan"]) + "/" if len(records) > 1 else ""
            hasil_files.update({folder + n: b for n, b in files.items()})
            bar.progress((i + 1) / len(records), text=f"Membuat dokumen {i + 1}/{len(records)}…")
    except Exception as exc:
        bar.empty()
        st.error(f"Gagal membuat dokumen, **data belum disimpan**: {exc}")
        return
    try:
        DB.append(records)
    except NomorBentrok:
        bar.empty()
        seq_preview.clear()
        st.error("Nomor bentrok dengan pesanan yang baru disimpan user lain. Silakan simpan ulang.")
        return
    except Exception as exc:
        bar.empty()
        st.error(f"Gagal menyimpan ke {DB.mode}: {exc}")
        return
    bar.empty()
    seq_preview.clear()
    st.session_state["hasil"] = {"records": records, "files": hasil_files}
    st.rerun()


def panel_hasil() -> None:
    h = st.session_state["hasil"]
    recs, files = h["records"], h["files"]
    st.success(f"Selesai. {len(recs)} pesanan tersimpan di {DB.mode} dan dokumen siap diunduh.")
    if len(recs) == 1:
        r = recs[0]
        st.markdown(f"**{r['id_pesanan']}** — {r['nama_mi']}")
        kotak_nomor(r)
        tombol_unduh(files, key=r["id_pesanan"])
    else:
        pdfs = {n: b for n, b in files.items() if n.endswith(".pdf")}
        d1, d2 = st.columns(2)
        d1.download_button(f"Unduh semua PDF ({len(pdfs)} file, ZIP)", de.make_zip(pdfs),
                           file_name="Dokumen_batch_pdf.zip", mime="application/zip", type="primary",
                           key="zip_pdf", width="stretch")
        d2.download_button("Unduh semua DOCX (ZIP)", de.make_zip({n: b for n, b in files.items() if n.endswith('.docx')}),
                           file_name="Dokumen_batch_docx.zip", mime="application/zip", key="zip_docx",
                           width="stretch")
        st.dataframe(pd.DataFrame(recs)[["id_pesanan", "perusahaan", "nama_mi", "no_sp", "no_shp", "no_bast", "no_inv", "no_kui", "total_harga"]],
                     width="stretch", hide_index=True)
    st.write("")
    if st.button("Buat pesanan baru"):
        st.session_state.pop("hasil", None)
        for k in [k for k in st.session_state if str(k).startswith("f_")]:  # kosongkan isian form
            del st.session_state[k]
        st.rerun()


# --------------------------------------------------------------------------- #
# Tambah / kelola perusahaan
# --------------------------------------------------------------------------- #
TAG_BANTUAN = """**Umum:** `{{ nama_mi }}` `{{ id_pesanan }}` `{{ no_sp }}` `{{ no_shp }}` `{{ no_bast }}` `{{ no_bap }}` `{{ no_inv }}` `{{ no_kui }}`
`{{ tanggal_sp }}` `{{ tanggal_nego }}` `{{ waktu_pengerjaan }}` `{{ waktu_penyelesaian }}` `{{ qty_paket }}`
`{{ harga_satuan }}` `{{ total_harga }}` `{{ terbilang }}` `{{ nama_kepala_mi }}` `{{ nip_kepala_mi }}`
`{{ alamat_mi }}` `{{ telp_mi }}` `{{ kota_mi }}` `{{ npsn_mi }}`

**Perusahaan:** `{{ nama_perusahaan }}` `{{ alamat_perusahaan }}` `{{ telp_perusahaan }}` `{{ npwp_perusahaan }}`
`{{ nama_direktur }}` `{{ jabatan_direktur }}` (+ varian `_upper`)

**BAST & BAP:** `{{ hari_terima }}` `{{ tgl_terima_dd }}` `{{ bulan_terima }}` `{{ tahun_terima }}` `{{ tanggal_pesan_num }}`
`{{ tanggal_terima_num }}` `{{ tempat_tanggal_bast }}`  •  **SHP:** `{{ hari_shp }}` `{{ tgl_shp_dd }}` `{{ bulan_shp }}`
`{{ tahun_shp }}` `{{ tanggal_sp_hari }}` `{{ tahun_sp }}` `{{ tempat_tanggal_shp }}`

**Invoice:** `{{ tanggal_inv_num }}` `{{ nama_bank_va }}` `{{ nomor_va }}` `{{ metode_pengiriman }}`
`{{ catatan_pesanan }}` `{{ harga_sblm_ppn_satuan }}` `{{ ppn_satuan }}` `{{ total_sblm_ppn }}` `{{ dpp_lain }}` `{{ ppn_total }}`
`{{ ong_dpp }}` `{{ ong_ppn }}` `{{ dpp_pph }}` `{{ pph22 }}` `{{ ong_dpp_pph }}` `{{ ong_pph22 }}` `{{ grand_total }}` `{{ harga_satuan_inv }}` `{{ total_harga_inv }}`
`{{ grand_terbilang }}`  •  **Kuitansi:** `{{ tanggal_bayar_num }}` `{{ status_bayar }}` `{{ r badge_status }}` (tanpa spasi: `{{r badge_status }}`)"""

KOP_ATAU_SENDIRI = ["Unggah kop surat saja (semua dokumen dibuat otomatis)",
                    "Unggah template dokumen sendiri (sudah bertag)"]


def _validasi_docx(file, label: str) -> None:
    try:
        from docx import Document
        Document(io.BytesIO(file.getvalue()))
    except Exception:
        raise ValueError(f"File {label} bukan dokumen .docx yang valid.")


def pasang_template(nama: str, mode: str, kop_file, doc_files: dict | None = None) -> str:
    """Simpan & validasi template perusahaan `nama` (harus sudah terdaftar di COMPANIES).

    mode "kop"    : kop diunggah -> semua dokumen dibuat otomatis di atasnya.
    mode "sendiri": dokumen yang diunggah dipakai apa adanya; sisanya dibuat dari kop yang ada.
    Mengembalikan pesan sukses; raise ValueError bila gagal.
    """
    c = COMPANIES.get(nama)
    if c is None:
        raise ValueError("Perusahaan belum terdaftar.")
    doc_files = {k: f for k, f in (doc_files or {}).items() if f is not None}
    paths = {k: cc.BASE_DIR / c[f"{k.lower()}_template"] for k in cc.DOKUMEN}
    kop_path = cc.BASE_DIR / c["kop_template"]
    kop_path.parent.mkdir(parents=True, exist_ok=True)
    for pth in paths.values():
        pth.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        kop_tmp = tmp / "kop.docx"
        if kop_file is not None:
            _validasi_docx(kop_file, "kop surat")
            kop_tmp.write_bytes(kop_file.getvalue())

        if mode == "kop":
            if kop_file is None:
                raise ValueError("Unggah file kop surat (.docx) terlebih dahulu.")
            outs = {k: tmp / f"{k}.docx" for k in cc.DOKUMEN}
            m = cdt.build_documents_from_letterhead(kop_tmp, outs, nama)
            shutil.copy(kop_tmp, kop_path)
            for k, tmp_out in outs.items():
                shutil.copy(tmp_out, paths[k])
            cc.save_company(nama, {"custom_docs": []})
            return f"Kop surat terpasang. {len(outs)} dokumen dibuat otomatis."

        # ---- mode "sendiri" ----
        if not doc_files and kop_file is None:
            raise ValueError("Unggah minimal satu template dokumen (atau kop surat).")
        ctx = cdt._sample_context(nama)
        for kode, f in doc_files.items():
            _validasi_docx(f, f"template {kode}")
            t = tmp / f"{kode}.docx"
            t.write_bytes(f.getvalue())
            try:
                de.validate_template(t, ctx)
            except Exception as exc:
                raise ValueError(f"Template {kode} tidak valid — periksa tag Jinja2 `{{{{ ... }}}}`. Detail: {exc}")
        # kop sumber untuk dokumen yang tidak diunggah
        if kop_file is not None:
            shutil.copy(kop_tmp, kop_path)
        elif not kop_path.exists():
            cdt.make_dummy_kop(kop_path, c["nama_resmi"], c.get("alamat", ""))
        lama = set(c.get("custom_docs", []))
        auto = {k: tmp / f"auto_{k}.docx" for k in cc.DOKUMEN if k not in doc_files and k not in lama}
        if auto:
            cdt.build_documents_from_letterhead(kop_path, auto, nama)
            for k, tmp_out in auto.items():
                shutil.copy(tmp_out, paths[k])
        for k in doc_files:
            shutil.copy(tmp / f"{k}.docx", paths[k])
        cc.save_company(nama, {"custom_docs": sorted(lama | set(doc_files))})
        return (f"Template kustom terpasang: {', '.join(doc_files) or '-'}."
                + (f" Dokumen lain dibuat otomatis dari kop: {', '.join(auto)}." if auto else ""))


def form_template_upload(nama: str, key: str) -> tuple[str, object, dict]:
    """Widget unggah template. Mengembalikan (mode, file_kop, {kode: file})."""
    mode_label = st.radio("Cara menyediakan template", KOP_ATAU_SENDIRI, key=f"mode_{key}")
    docs: dict = {}
    if mode_label == KOP_ATAU_SENDIRI[0]:
        mode = "kop"
        kop = st.file_uploader("Kop surat (.docx) — halaman kosong yang berisi kop/header perusahaan", type=["docx"],
                               key=f"kop_{key}")
        st.caption("Sama seperti file `korp_surat_*.docx`. Area kop dideteksi otomatis, lalu Surat Pesanan, SHP, "
                   "BAST, BAP, Invoice, dan Kuitansi disusun di bawahnya.")
    else:
        mode = "sendiri"
        st.caption("Unggah hanya dokumen yang ingin Anda ganti. Yang tidak diunggah dibuat otomatis dari kop surat.")
        cols = st.columns(3)
        for i, (kode, label) in enumerate(cc.DOKUMEN.items()):
            docs[kode] = cols[i % 3].file_uploader(f"{label} (.docx)", type=["docx"], key=f"{kode.lower()}_{key}")
        kop = st.file_uploader("Kop surat (opsional, untuk dokumen yang dibuat otomatis)", type=["docx"],
                               key=f"kop_{key}")
        with st.expander("Daftar tag Jinja2 yang bisa dipakai"):
            st.markdown(TAG_BANTUAN)
    return mode, kop, docs


def form_tambah_perusahaan(key: str = "baru", select_key: str | None = None) -> None:
    """Form perusahaan baru. `select_key` = key dropdown yang harus otomatis memilih perusahaan baru."""
    st.markdown("Isi data perusahaan, lalu unggah template-nya.")
    c1, c2 = st.columns(2)
    nama = c1.text_input(f"Nama pendek (tampil di dropdown){WAJIB}", key=f"n_{key}", placeholder="mis. Sinar Jaya")
    resmi = c2.text_input(f"Nama resmi perusahaan{WAJIB}", key=f"r_{key}", placeholder="mis. CV Sinar Jaya Makmur")
    c3, c4 = st.columns(2)
    direktur = c3.text_input("Nama direktur (penandatangan penyedia)", key=f"d_{key}")
    jabatan = c4.text_input("Jabatan", value="Direktur", key=f"j_{key}")
    alamat = st.text_input("Alamat perusahaan (untuk BAST, BAP & Invoice)", key=f"a_{key}")
    c5, c6, c7 = st.columns(3)
    telp = c5.text_input("No. telepon", key=f"t_{key}")
    npwp = c6.text_input("NPWP", key=f"w_{key}")
    kode = c7.text_input(f"Kode pada nomor dokumen{WAJIB}", key=f"k_{key}", placeholder="mis. SJM",
                         help="Singkatan perusahaan yang muncul pada nomor, mis. 001/SP/SP001/**SJM**/XII/2026")
    mode, kop, docs = form_template_upload("baru", key)

    if st.button("Simpan perusahaan & pasang template", type="primary", key=f"simpan_{key}"):
        nama = nama.strip()
        if not nama or not resmi.strip() or not kode.strip():
            st.error("Nama pendek, nama resmi, dan kode nomor wajib diisi.")
            return
        if nama in COMPANIES:
            st.error(f"Perusahaan “{nama}” sudah ada. Gunakan nama lain atau ubah lewat menu Perusahaan & Template.")
            return
        data = dict(nama_resmi=resmi.strip(), direktur=direktur.strip() or "-", jabatan=jabatan.strip() or "Direktur",
                    alamat=alamat.strip() or "-", telp=telp.strip() or "-", npwp=npwp.strip() or "-",
                    kode_nomor=kode.strip().upper(), custom_docs=[], **cc.new_company_paths(nama))
        data.update(kode_manual=True)
        cc.save_company(nama, data)
        COMPANIES.clear(); COMPANIES.update(cc.load_companies())
        try:
            with st.spinner("Memasang template…"):
                pesan = pasang_template(nama, mode, kop, docs)
        except ValueError as exc:
            cc.delete_company(nama)  # batalkan pendaftaran agar tidak ada perusahaan tanpa template
            COMPANIES.clear(); COMPANIES.update(cc.load_companies())
            st.error(str(exc))
            return
        if select_key:  # dipilih otomatis pada run berikutnya (key widget tidak boleh diubah setelah dibuat)
            st.session_state["_next_" + select_key] = nama
        st.session_state["flash"] = f"Perusahaan **{nama}** ditambahkan. {pesan}"
        st.rerun()


def pilih_otomatis(select_key: str) -> None:
    nxt = st.session_state.pop("_next_" + select_key, None)
    if nxt in COMPANIES:
        st.session_state[select_key] = nxt


# --------------------------------------------------------------------------- #
# Data madrasah (dropdown cari + isi alamat otomatis)
# --------------------------------------------------------------------------- #
FILE_MADRASAH = "data-penerima-banpem-kemenag"  # .xlsx / .xls / .csv, taruh di folder app atau folder data/
WAJIB = " :red[\\*]"  # tanda bintang merah pada label kolom wajib
# selectbox versi baru bisa menerima ketikan yang tidak ada di daftar
_BISA_KETIK_BARU = "accept_new_options" in inspect.signature(st.selectbox).parameters


def cari_file_madrasah() -> Path | None:
    app_dir = Path(__file__).resolve().parent
    for base in (app_dir, app_dir / "data", Path(cc.DATA_DIR), Path(cc.BASE_DIR)):
        for ext in ("xlsx", "xls", "csv"):
            hit = sorted(Path(base).glob(f"{FILE_MADRASAH}*.{ext}"))
            if hit:
                return hit[0]
    return None


def _kolom(df: pd.DataFrame, *nama: str) -> str | None:
    peta = {str(c).strip().lower(): c for c in df.columns}
    for n in nama:
        if n.lower() in peta:
            return peta[n.lower()]
    return None


def kapital_awal(teks: str) -> str:
    """Huruf pertama tiap kata besar, selebihnya kecil: 'KAB. SIDOARJO' / 'kota surabaya' -> 'Kab. Sidoarjo' / 'Kota Surabaya'."""
    return re.sub(r"[A-Za-z]+", lambda m: m.group(0).capitalize(), str(teks or "").strip())


def gabung_alamat(*bagian: str) -> str:
    """Gabungkan alamat, desa, kecamatan, kab/kota; bagian yang sudah tercakup di teks sebelumnya dilewati."""
    hasil: list[str] = []
    for teks in bagian:
        t = str(teks).strip()
        if t and t != "-" and t.lower() not in ", ".join(hasil).lower():
            hasil.append(t)
    return ", ".join(hasil)


@st.cache_data(show_spinner="Memuat data madrasah…")
def muat_madrasah(path_str: str, mtime: float) -> dict[str, dict]:
    """{label dropdown: {nama, alamat}}. `mtime` hanya agar cache diperbarui saat file diganti."""
    p = Path(path_str)
    df = pd.read_csv(p, dtype=str) if p.suffix.lower() == ".csv" else pd.read_excel(p, dtype=str)
    df = df.fillna("")
    k_nama = _kolom(df, "Nama Madrasah", "Nama")
    if k_nama is None:
        raise ValueError("kolom “Nama Madrasah” tidak ditemukan di file.")
    k = {x: _kolom(df, x) for x in ("NPSN", "Kabupaten/Kota", "Kecamatan", "Desa/Kelurahan", "Alamat")}
    hasil: dict[str, dict] = {}
    for r in df.to_dict("records"):
        nama = str(r[k_nama]).strip()
        if not nama:
            continue
        g = lambda x: str(r[k[x]]).strip() if k[x] else ""
        lokasi = ", ".join(x for x in (g("Kecamatan"), g("Kabupaten/Kota")) if x)
        label = nama + (f" — {lokasi}" if lokasi else "") + (f" (NPSN {g('NPSN')})" if g("NPSN") else "")
        if label in hasil:  # label kembar -> beri nomor agar tetap unik
            n = 2
            while f"{label} #{n}" in hasil:
                n += 1
            label = f"{label} #{n}"
        hasil[label] = {"nama": nama, "npsn": g("NPSN"),
                        "kota": kapital_awal(g("Kabupaten/Kota")),
                        "alamat": gabung_alamat(g("Alamat"), g("Desa/Kelurahan"), g("Kecamatan"), g("Kabupaten/Kota"))}
    return hasil


_FILE_MI = cari_file_madrasah()
MADRASAH: dict[str, dict] = {}
MADRASAH_ERR: str | None = None
if _FILE_MI:
    try:
        MADRASAH = muat_madrasah(str(_FILE_MI), _FILE_MI.stat().st_mtime)
    except Exception as exc:
        MADRASAH_ERR = str(exc)


def isi_alamat_madrasah() -> None:
    """Callback dropdown: isi alamat, NPSN, dan Kota/Kab. dari data madrasah yang dipilih."""
    rec = MADRASAH.get(st.session_state.get("f_madrasah"))
    if rec:
        st.session_state["f_alamat_mi"] = rec["alamat"]
        st.session_state["f_npsn_mi"] = rec.get("npsn", "")
        st.session_state["f_kota_mi"] = rec.get("kota", "")


def input_nama_madrasah() -> str:
    label = f"Nama Madrasah Ibtidaiyah{WAJIB}"
    manual_ph = "mis. MI Negeri 1 Sidoarjo"
    if not MADRASAH:
        if MADRASAH_ERR:
            st.warning(f"Data madrasah gagal dimuat: {MADRASAH_ERR}")
        else:
            st.caption(f"File {FILE_MADRASAH}.xlsx belum ditemukan, jadi nama diisi manual. "
                       "Simpan file itu di folder aplikasi agar nama madrasah muncul sebagai dropdown.")
        return st.text_input(label, key="f_nama_mi", placeholder=manual_ph)
    if not _BISA_KETIK_BARU and st.checkbox("Madrasah tidak ada di daftar (isi manual)", key="f_manual"):
        return st.text_input(label, key="f_nama_mi", placeholder=manual_ph)
    opsi = dict(options=list(MADRASAH), index=None, key="f_madrasah", on_change=isi_alamat_madrasah,
                placeholder="Ketik nama madrasah untuk mencari")
    if _BISA_KETIK_BARU:
        opsi["accept_new_options"] = True
    pilih = st.selectbox(label, **opsi)
    rec = MADRASAH.get(pilih)
    return rec["nama"] if rec else (pilih or "")


# --------------------------------------------------------------------------- #
# Waktu pengerjaan (angka -> "7 (tujuh) hari") & waktu penyelesaian (dropdown tanggal; semua hari dihitung)
# --------------------------------------------------------------------------- #
_SATUAN = ["nol", "satu", "dua", "tiga", "empat", "lima", "enam", "tujuh", "delapan", "sembilan", "sepuluh", "sebelas"]
_BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober",
          "November", "Desember"]
_HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]


def terbilang_angka(n: int) -> str:
    """0-999 -> kata ('7' -> 'tujuh', '14' -> 'empat belas', '21' -> 'dua puluh satu')."""
    if n < 12:
        return _SATUAN[n]
    if n < 20:
        return f------------------------------------------------- #
def proses_konfirmasi(pending: dict) -> None:
    """Simpan + generate. Nomor dicek ulang agar tidak duplikat."""
    seq_sekarang = DB.next_sequence()
    if seq_sekarang != pending["seq_awal"]:
        # ada pesanan baru dari user lain -> nomor berubah, minta periksa lagi
        seq_preview.clear()
        st.session_state["peringatan"] = ("Nomor diperbarui karena ada pesanan baru yang tersimpan. "
                                          "Periksa nomor pada preview, lalu simpan lagi.")
        st.rerun()

    records = pending["records"]
    hasil_files: dict[str, bytes] = {}
    bar = st.progress(0.0, text="Membuat dokumen…")
    try:
        for i, rec in enumerate(records):
            files = generate_files(rec, with_docx=True, gabung=len(records) == 1)
            folder = safe_filename(rec["perusahaan"]) + "/" if len(records) > 1 else ""
            hasil_files.update({folder + n: b for n, b in files.items()})
            bar.progress((i + 1) / len(records), text=f"Membuat dokumen {i + 1}/{len(records)}…")
    except Exception as exc:
        bar.empty()
        st.error(f"Gagal membuat dokumen, **data belum disimpan**: {exc}")
        return
    try:
        DB.append(records)
    except NomorBentrok:
        bar.empty()
        seq_preview.clear()
        st.error("Nomor bentrok dengan pesanan yang baru disimpan user lain. Silakan simpan ulang.")
        return
    except Exception as exc:
        bar.empty()
        st.error(f"Gagal menyimpan ke {DB.mode}: {exc}")
        return
    bar.empty()
    seq_preview.clear()
    st.session_state["hasil"] = {"records": records, "files": hasil_files}
    st.rerun()


def panel_hasil() -> None:
    h = st.session_state["hasil"]
    recs, files = h["records"], h["files"]
    st.success(f"Selesai. {len(recs)} pesanan tersimpan di {DB.mode} dan dokumen siap diunduh.")
    if len(recs) == 1:
        r = recs[0]
        st.markdown(f"**{r['id_pesanan']}** — {r['nama_mi']}")
        kotak_nomor(r)
        tombol_unduh(files, key=r["id_pesanan"])
    else:
        pdfs = {n: b for n, b in files.items() if n.endswith(".pdf")}
        d1, d2 = st.columns(2)
        d1.download_button(f"Unduh semua PDF ({len(pdfs)} file, ZIP)", de.make_zip(pdfs),
                           file_name="Dokumen_batch_pdf.zip", mime="application/zip", type="primary",
                           key="zip_pdf", width="stretch")
        d2.download_button("Unduh semua DOCX (ZIP)", de.make_zip({n: b for n, b in files.items() if n.endswith('.docx')}),
                           file_name="Dokumen_batch_docx.zip", mime="application/zip", key="zip_docx",
                           width="stretch")
        st.dataframe(pd.DataFrame(recs)[[c for c in ["id_pesanan", "perusahaan", "nama_mi", "no_sp", "no_shp", "no_bast", "no_bap", "no_inv", "no_kui", "total_harga"] if c in recs[0]]],
                     width="stretch", hide_index=True)
    st.write("")
    if st.button("Buat pesanan baru"):
        st.session_state.pop("hasil", None)
        for k in [k for k in st.session_state if str(k).startswith("f_")]:  # kosongkan isian form
            del st.session_state[k]
        st.rerun()


# --------------------------------------------------------------------------- #
# Tambah / kelola perusahaan
# --------------------------------------------------------------------------- #
TAG_BANTUAN = """**Umum:** `{{ nama_mi }}` `{{ id_pesanan }}` `{{ no_sp }}` `{{ no_shp }}` `{{ no_bast }}` `{{ no_bap }}` `{{ no_inv }}` `{{ no_kui }}`
`{{ tanggal_sp }}` `{{ tanggal_nego }}` `{{ waktu_pengerjaan }}` `{{ waktu_penyelesaian }}` `{{ qty_paket }}`
`{{ harga_satuan }}` `{{ total_harga }}` `{{ terbilang }}` `{{ nama_kepala_mi }}` `{{ nip_kepala_mi }}`
`{{ alamat_mi }}` `{{ telp_mi }}` `{{ kota_mi }}` `{{ npsn_mi }}`

**Perusahaan:** `{{ nama_perusahaan }}` `{{ alamat_perusahaan }}` `{{ telp_perusahaan }}` `{{ npwp_perusahaan }}`
`{{ nama_direktur }}` `{{ jabatan_direktur }}` (+ varian `_upper`)

**BAST:** `{{ hari_terima }}` `{{ tgl_terima_dd }}` `{{ bulan_terima }}` `{{ tahun_terima }}` `{{ tanggal_pesan_num }}`
`{{ tanggal_terima_num }}` `{{ tempat_tanggal_bast }}`  •  **BAP:** `{{ no_bap }}` `{{ metode_pengiriman }}` (tanggal & tempat sama dengan BAST)  •  **SHP:** `{{ hari_shp }}` `{{ tgl_shp_dd }}` `{{ bulan_shp }}`
`{{ tahun_shp }}` `{{ tanggal_sp_hari }}` `{{ tahun_sp }}` `{{ tempat_tanggal_shp }}`

**Invoice:** `{{ tanggal_inv_num }}` `{{ nama_bank_va }}` `{{ nomor_va }}` `{{ metode_pengiriman }}`
`{{ catatan_pesanan }}` `{{ harga_sblm_ppn_satuan }}` `{{ ppn_satuan }}` `{{ total_sblm_ppn }}` `{{ dpp_lain }}` `{{ ppn_total }}`
`{{ ong_dpp }}` `{{ ong_ppn }}` `{{ dpp_pph }}` `{{ pph22 }}` `{{ ong_dpp_pph }}` `{{ ong_pph22 }}` `{{ grand_total }}`
`{{ grand_terbilang }}`  •  **Kuitansi:** `{{ tanggal_bayar_num }}` `{{ status_bayar }}` `{{ r badge_status }}` (tanpa spasi: `{{r badge_status }}`)"""

KOP_ATAU_SENDIRI = ["Unggah kop surat saja (semua dokumen dibuat otomatis)",
                    "Unggah template dokumen sendiri (sudah bertag)"]


def _validasi_docx(file, label: str) -> None:
    try:
        from docx import Document
        Document(io.BytesIO(file.getvalue()))
    except Exception:
        raise ValueError(f"File {label} bukan dokumen .docx yang valid.")


def pasang_template(nama: str, mode: str, kop_file, doc_files: dict | None = None) -> str:
    """Simpan & validasi template perusahaan `nama` (harus sudah terdaftar di COMPANIES).

    mode "kop"    : kop diunggah -> semua dokumen dibuat otomatis di atasnya.
    mode "sendiri": dokumen yang diunggah dipakai apa adanya; sisanya dibuat dari kop yang ada.
    Mengembalikan pesan sukses; raise ValueError bila gagal.
    """
    c = COMPANIES.get(nama)
    if c is None:
        raise ValueError("Perusahaan belum terdaftar.")
    doc_files = {k: f for k, f in (doc_files or {}).items() if f is not None}
    paths = {k: cc.BASE_DIR / c[f"{k.lower()}_template"] for k in cc.DOKUMEN}
    kop_path = cc.BASE_DIR / c["kop_template"]
    kop_path.parent.mkdir(parents=True, exist_ok=True)
    for pth in paths.values():
        pth.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        kop_tmp = tmp / "kop.docx"
        if kop_file is not None:
            _validasi_docx(kop_file, "kop surat")
            kop_tmp.write_bytes(kop_file.getvalue())

        if mode == "kop":
            if kop_file is None:
                raise ValueError("Unggah file kop surat (.docx) terlebih dahulu.")
            outs = {k: tmp / f"{k}.docx" for k in cc.DOKUMEN}
            m = cdt.build_documents_from_letterhead(kop_tmp, outs, nama)
            shutil.copy(kop_tmp, kop_path)
            for k, tmp_out in outs.items():
                shutil.copy(tmp_out, paths[k])
            cc.save_company(nama, {"custom_docs": []})
            return f"Kop surat terpasang. {len(outs)} dokumen dibuat otomatis."

        # ---- mode "sendiri" ----
        if not doc_files and kop_file is None:
            raise ValueError("Unggah minimal satu template dokumen (atau kop surat).")
        ctx = cdt._sample_context(nama)
        for kode, f in doc_files.items():
            _validasi_docx(f, f"template {kode}")
            t = tmp / f"{kode}.docx"
            t.write_bytes(f.getvalue())
            try:
                de.validate_template(t, ctx)
            except Exception as exc:
                raise ValueError(f"Template {kode} tidak valid — periksa tag Jinja2 `{{{{ ... }}}}`. Detail: {exc}")
        # kop sumber untuk dokumen yang tidak diunggah
        if kop_file is not None:
            shutil.copy(kop_tmp, kop_path)
        elif not kop_path.exists():
            cdt.make_dummy_kop(kop_path, c["nama_resmi"], c.get("alamat", ""))
        lama = set(c.get("custom_docs", []))
        auto = {k: tmp / f"auto_{k}.docx" for k in cc.DOKUMEN if k not in doc_files and k not in lama}
        if auto:
            cdt.build_documents_from_letterhead(kop_path, auto, nama)
            for k, tmp_out in auto.items():
                shutil.copy(tmp_out, paths[k])
        for k in doc_files:
            shutil.copy(tmp / f"{k}.docx", paths[k])
        cc.save_company(nama, {"custom_docs": sorted(lama | set(doc_files))})
        return (f"Template kustom terpasang: {', '.join(doc_files) or '-'}."
                + (f" Dokumen lain dibuat otomatis dari kop: {', '.join(auto)}." if auto else ""))


def form_template_upload(nama: str, key: str) -> tuple[str, object, dict]:
    """Widget unggah template. Mengembalikan (mode, file_kop, {kode: file})."""
    mode_label = st.radio("Cara menyediakan template", KOP_ATAU_SENDIRI, key=f"mode_{key}")
    docs: dict = {}
    if mode_label == KOP_ATAU_SENDIRI[0]:
        mode = "kop"
        kop = st.file_uploader("Kop surat (.docx) — halaman kosong yang berisi kop/header perusahaan", type=["docx"],
                               key=f"kop_{key}")
        st.caption("Sama seperti file `korp_surat_*.docx`. Area kop dideteksi otomatis, lalu Surat Pesanan, SHP, "
                   "BAST, BAP, Invoice, dan Kuitansi disusun di bawahnya.")
    else:
        mode = "sendiri"
        st.caption("Unggah hanya dokumen yang ingin Anda ganti. Yang tidak diunggah dibuat otomatis dari kop surat.")
        cols = st.columns(3)
        for i, (kode, label) in enumerate(cc.DOKUMEN.items()):
            docs[kode] = cols[i % 3].file_uploader(f"{label} (.docx)", type=["docx"], key=f"{kode.lower()}_{key}")
        kop = st.file_uploader("Kop surat (opsional, untuk dokumen yang dibuat otomatis)", type=["docx"],
                               key=f"kop_{key}")
        with st.expander("Daftar tag Jinja2 yang bisa dipakai"):
            st.markdown(TAG_BANTUAN)
    return mode, kop, docs


def form_tambah_perusahaan(key: str = "baru", select_key: str | None = None) -> None:
    """Form perusahaan baru. `select_key` = key dropdown yang harus otomatis memilih perusahaan baru."""
    st.markdown("Isi data perusahaan, lalu unggah template-nya.")
    c1, c2 = st.columns(2)
    nama = c1.text_input(f"Nama pendek (tampil di dropdown){WAJIB}", key=f"n_{key}", placeholder="mis. Sinar Jaya")
    resmi = c2.text_input(f"Nama resmi perusahaan{WAJIB}", key=f"r_{key}", placeholder="mis. CV Sinar Jaya Makmur")
    c3, c4 = st.columns(2)
    direktur = c3.text_input("Nama direktur (penandatangan penyedia)", key=f"d_{key}")
    jabatan = c4.text_input("Jabatan", value="Direktur", key=f"j_{key}")
    alamat = st.text_input("Alamat perusahaan (untuk BAST & Invoice)", key=f"a_{key}")
    c5, c6, c7 = st.columns(3)
    telp = c5.text_input("No. telepon", key=f"t_{key}")
    npwp = c6.text_input("NPWP", key=f"w_{key}")
    kode = c7.text_input(f"Kode pada nomor dokumen{WAJIB}", key=f"k_{key}", placeholder="mis. SJM",
                         help="Singkatan perusahaan yang muncul pada nomor, mis. 001/SP/SP001/**SJM**/XII/2026")
    mode, kop, docs = form_template_upload("baru", key)

    if st.button("Simpan perusahaan & pasang template", type="primary", key=f"simpan_{key}"):
        nama = nama.strip()
        if not nama or not resmi.strip() or not kode.strip():
            st.error("Nama pendek, nama resmi, dan kode nomor wajib diisi.")
            return
        if nama in COMPANIES:
            st.error(f"Perusahaan “{nama}” sudah ada. Gunakan nama lain atau ubah lewat menu Perusahaan & Template.")
            return
        data = dict(nama_resmi=resmi.strip(), direktur=direktur.strip() or "-", jabatan=jabatan.strip() or "Direktur",
                    alamat=alamat.strip() or "-", telp=telp.strip() or "-", npwp=npwp.strip() or "-",
                    kode_nomor=kode.strip().upper(), custom_docs=[], **cc.new_company_paths(nama))
        data.update(kode_manual=True)
        cc.save_company(nama, data)
        COMPANIES.clear(); COMPANIES.update(cc.load_companies())
        try:
            with st.spinner("Memasang template…"):
                pesan = pasang_template(nama, mode, kop, docs)
        except ValueError as exc:
            cc.delete_company(nama)  # batalkan pendaftaran agar tidak ada perusahaan tanpa template
            COMPANIES.clear(); COMPANIES.update(cc.load_companies())
            st.error(str(exc))
            return
        if select_key:  # dipilih otomatis pada run berikutnya (key widget tidak boleh diubah setelah dibuat)
            st.session_state["_next_" + select_key] = nama
        st.session_state["flash"] = f"Perusahaan **{nama}** ditambahkan. {pesan}"
        st.rerun()


def pilih_otomatis(select_key: str) -> None:
    nxt = st.session_state.pop("_next_" + select_key, None)
    if nxt in COMPANIES:
        st.session_state[select_key] = nxt


# --------------------------------------------------------------------------- #
# Data madrasah (dropdown cari + isi alamat otomatis)
# --------------------------------------------------------------------------- #
FILE_MADRASAH = "data-penerima-banpem-kemenag"  # .xlsx / .xls / .csv, taruh di folder app atau folder data/
WAJIB = " :red[\\*]"  # tanda bintang merah pada label kolom wajib
# selectbox versi baru bisa menerima ketikan yang tidak ada di daftar
_BISA_KETIK_BARU = "accept_new_options" in inspect.signature(st.selectbox).parameters


def cari_file_madrasah() -> Path | None:
    app_dir = Path(__file__).resolve().parent
    for base in (app_dir, app_dir / "data", Path(cc.DATA_DIR), Path(cc.BASE_DIR)):
        for ext in ("xlsx", "xls", "csv"):
            hit = sorted(Path(base).glob(f"{FILE_MADRASAH}*.{ext}"))
            if hit:
                return hit[0]
    return None


def _kolom(df: pd.DataFrame, *nama: str) -> str | None:
    peta = {str(c).strip().lower(): c for c in df.columns}
    for n in nama:
        if n.lower() in peta:
            return peta[n.lower()]
    return None


def kapital_awal(teks: str) -> str:
    """Huruf pertama tiap kata besar, selebihnya kecil: 'KAB. SIDOARJO' / 'kota surabaya' -> 'Kab. Sidoarjo' / 'Kota Surabaya'."""
    return re.sub(r"[A-Za-z]+", lambda m: m.group(0).capitalize(), str(teks or "").strip())


def gabung_alamat(*bagian: str) -> str:
    """Gabungkan alamat, desa, kecamatan, kab/kota; bagian yang sudah tercakup di teks sebelumnya dilewati."""
    hasil: list[str] = []
    for teks in bagian:
        t = str(teks).strip()
        if t and t != "-" and t.lower() not in ", ".join(hasil).lower():
            hasil.append(t)
    return ", ".join(hasil)


@st.cache_data(show_spinner="Memuat data madrasah…")
def muat_madrasah(path_str: str, mtime: float) -> dict[str, dict]:
    """{label dropdown: {nama, alamat}}. `mtime` hanya agar cache diperbarui saat file diganti."""
    p = Path(path_str)
    df = pd.read_csv(p, dtype=str) if p.suffix.lower() == ".csv" else pd.read_excel(p, dtype=str)
    df = df.fillna("")
    k_nama = _kolom(df, "Nama Madrasah", "Nama")
    if k_nama is None:
        raise ValueError("kolom “Nama Madrasah” tidak ditemukan di file.")
    k = {x: _kolom(df, x) for x in ("NPSN", "Kabupaten/Kota", "Kecamatan", "Desa/Kelurahan", "Alamat")}
    hasil: dict[str, dict] = {}
    for r in df.to_dict("records"):
        nama = str(r[k_nama]).strip()
        if not nama:
            continue
        g = lambda x: str(r[k[x]]).strip() if k[x] else ""
        lokasi = ", ".join(x for x in (g("Kecamatan"), g("Kabupaten/Kota")) if x)
        label = nama + (f" — {lokasi}" if lokasi else "") + (f" (NPSN {g('NPSN')})" if g("NPSN") else "")
        if label in hasil:  # label kembar -> beri nomor agar tetap unik
            n = 2
            while f"{label} #{n}" in hasil:
                n += 1
            label = f"{label} #{n}"
        hasil[label] = {"nama": nama, "npsn": g("NPSN"),
                        "kota": kapital_awal(g("Kabupaten/Kota")),
                        "alamat": gabung_alamat(g("Alamat"), g("Desa/Kelurahan"), g("Kecamatan"), g("Kabupaten/Kota"))}
    return hasil


_FILE_MI = cari_file_madrasah()
MADRASAH: dict[str, dict] = {}
MADRASAH_ERR: str | None = None
if _FILE_MI:
    try:
        MADRASAH = muat_madrasah(str(_FILE_MI), _FILE_MI.stat().st_mtime)
    except Exception as exc:
        MADRASAH_ERR = str(exc)


def isi_alamat_madrasah() -> None:
    """Callback dropdown: isi alamat, NPSN, dan Kota/Kab. dari data madrasah yang dipilih."""
    rec = MADRASAH.get(st.session_state.get("f_madrasah"))
    if rec:
        st.session_state["f_alamat_mi"] = rec["alamat"]
        st.session_state["f_npsn_mi"] = rec.get("npsn", "")
        st.session_state["f_kota_mi"] = rec.get("kota", "")


def input_nama_madrasah() -> str:
    label = f"Nama Madrasah Ibtidaiyah{WAJIB}"
    manual_ph = "mis. MI Negeri 1 Sidoarjo"
    if not MADRASAH:
        if MADRASAH_ERR:
            st.warning(f"Data madrasah gagal dimuat: {MADRASAH_ERR}")
        else:
            st.caption(f"File {FILE_MADRASAH}.xlsx belum ditemukan, jadi nama diisi manual. "
                       "Simpan file itu di folder aplikasi agar nama madrasah muncul sebagai dropdown.")
        return st.text_input(label, key="f_nama_mi", placeholder=manual_ph)
    if not _BISA_KETIK_BARU and st.checkbox("Madrasah tidak ada di daftar (isi manual)", key="f_manual"):
        return st.text_input(label, key="f_nama_mi", placeholder=manual_ph)
    opsi = dict(options=list(MADRASAH), index=None, key="f_madrasah", on_change=isi_alamat_madrasah,
                placeholder="Ketik nama madrasah untuk mencari")
    if _BISA_KETIK_BARU:
        opsi["accept_new_options"] = True
    pilih = st.selectbox(label, **opsi)
    rec = MADRASAH.get(pilih)
    return rec["nama"] if rec else (pilih or "")


# --------------------------------------------------------------------------- #
# Waktu pengerjaan (angka -> "7 (tujuh) hari") & waktu penyelesaian (dropdown tanggal)
# Semua hari dihitung: Rabu + 5 hari = Senin (akhir pekan & tanggal merah tidak dilewati).
# --------------------------------------------------------------------------- #
_SATUAN = ["nol", "satu", "dua", "tiga", "empat", "lima", "enam", "tujuh", "delapan", "sembilan", "sepuluh", "sebelas"]
_BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober",
          "November", "Desember"]
_HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]


def terbilang_angka(n: int) -> str:
    """0-999 -> kata ('7' -> 'tujuh', '14' -> 'empat belas', '21' -> 'dua puluh satu')."""
    if n < 12:
        return _SATUAN[n]
    if n < 20:
        return f"{_SATUAN[n - 10]} belas"
    if n < 100:
        puluh, sisa = divmod(n, 10)
        return f"{_SATUAN[puluh]} puluh" + (f" {_SATUAN[sisa]}" if sisa else "")
    if n < 1000:
        ratus, sisa = divmod(n, 100)
        awal = "seratus" if ratus == 1 else f"{_SATUAN[ratus]} ratus"
        return awal + (f" {terbilang_angka(sisa)}" if sisa else "")
    return str(n)


def teks_hari_kerja(n: int) -> str:
    """7 -> '7 (tujuh) hari'."""
    return f"{n} ({terbilang_angka(n)}) hari"


def tambah_hari_kerja(mulai: date, n: int) -> date:
    """Tanggal setelah n hari berturut-turut dari `mulai` (semua hari dihitung)."""
    return mulai + timedelta(days=int(n))


def daftar_hari_kerja(mulai: date, n: int) -> list[date]:
    """Pilihan dropdown tanggal penyelesaian: hari-hari setelah `mulai`, cukup panjang untuk memuat mulai + n hari."""
    return [mulai + timedelta(days=i) for i in range(1, max(60, n + 15) + 1)]


def fmt_tgl_panjang(d: date) -> str:
    return f"{d.day} {_BULAN[d.month - 1]} {d.year}"


def fmt_tgl_hari(d: date) -> str:
    return f"{_HARI[d.weekday()]}, {fmt_tgl_panjang(d)}"


# --------------------------------------------------------------------------- #
# Halaman 1: Buat Dokumen (kiri = input per blok, kanan = preview)
# --------------------------------------------------------------------------- #
def halaman_form() -> None:
    tampilkan_peringatan()
    if "hasil" in st.session_state:
        panel_hasil()
        return
    if DB is None:
        st.error(f"Database belum terhubung: {DB_ERROR}")
        return

    pilih_otomatis("sel_perusahaan")
    hint("Isi data di sebelah kiri. Preview dokumen diperbarui otomatis di sebelah kanan. "
         "Kolom bertanda <span style=\"color:#dc2626;font-weight:700\">*</span> wajib diisi.")
    kiri, kanan = st.columns([1, 1.2], gap="large")

    # ---------------- KIRI: input ----------------
    with kiri:
        with st.expander("1. Perusahaan Penyedia", expanded=True):
            perusahaan = st.selectbox("Perusahaan penyedia", list(COMPANIES) + [ADD_OPT], key="sel_perusahaan")
            mode_tambah = perusahaan == ADD_OPT
            if mode_tambah:
                form_tambah_perusahaan("dropdown", "sel_perusahaan")
            else:
                kartu_perusahaan(perusahaan)
        if not mode_tambah:
            # Urutan blok mengikuti alur pengisian: siapa pembelinya -> apa yang dibeli -> kapan -> bagaimana dikirim -> pembayaran
            with st.expander("2. Data Madrasah (Pembeli)", expanded=True):
                nama_mi = input_nama_madrasah()
                npsn_mi = st.text_input("NPSN", key="f_npsn_mi", help="Dipakai pada Invoice")
                npwp_mi = ""  # NPWP madrasah tidak dipakai
                alamat_mi = st.text_input("Alamat madrasah", key="f_alamat_mi")
                a1, a2 = st.columns(2)
                telp_mi = a1.text_input("No. telepon madrasah", key="f_telp_mi")
                kota_mi = a2.text_input("Kota/Kab. tempat dokumen dibuat", key="f_kota_mi")
            with st.expander("3. Penandatangan Pembeli", expanded=True):
                st.caption("Opsional. Bila dikosongkan, kolom tanda tangan mencetak titik-titik untuk diisi tangan.")
                p1, p2 = st.columns(2)
                kepala = p1.text_input("Nama Kepala Madrasah", key="f_kepala")
                nip = p2.text_input("NIP Kepala Madrasah", key="f_nip")
            with st.expander("4. Barang, Harga dan Pajak", expanded=True):
                b1, b2 = st.columns(2)
                qty = b1.number_input(f"Jumlah paket{WAJIB}", min_value=1, value=1, step=1, key="f_qty")
                ongkir = b2.number_input("Ongkos kirim (Rp)", min_value=0, value=0, step=1000, key="f_ongkir")
                harga = cc.HARGA_SATUAN_DEFAULT  # harga satuan tetap, tidak diubah dari form
                kena_ppn = st.checkbox("Harga sudah termasuk PPN 12%", value=True, key="f_ppn")
            with st.expander("5. Tanggal Dokumen", expanded=True):
                d1, d2 = st.columns(2)
                tanggal_sp = d1.date_input(f"Tanggal SP{WAJIB}", value=date.today(), format="DD/MM/YYYY", key="f_tgl_sp")
                tanggal_nego = d2.date_input("Tanggal negosiasi", value=None, format="DD/MM/YYYY", key="f_tgl_nego")
                d3, d4 = st.columns(2)
                tgl_terima = d3.date_input("Tanggal barang diterima", value=None, format="DD/MM/YYYY", key="f_tgl_terima")
                tgl_shp = d4.date_input("Tanggal SHP", value=None, format="DD/MM/YYYY", key="f_tgl_shp")
                d5, d6 = st.columns(2)
                tgl_inv = d5.date_input("Tanggal invoice", value=None, format="DD/MM/YYYY", key="f_tgl_inv")
                tgl_bayar = d6.date_input("Tanggal pembayaran", value=None, format="DD/MM/YYYY", key="f_tgl_bayar")
            with st.expander("6. Pelaksanaan dan Pengiriman", expanded=True):
                w1, w2 = st.columns(2)
                hari = int(w1.number_input(f"Waktu pengerjaan pesanan (hari){WAJIB}", min_value=1, max_value=365,
                                           value=7, step=1, key="f_wp_hari"))
                wp = teks_hari_kerja(hari)
                tsp = tanggal_sp or date.today()
                opsi_selesai = daftar_hari_kerja(tsp, hari)
                # key memuat tanggal SP & jumlah hari -> pilihan otomatis kembali ke SP + n hari saat keduanya berubah
                tgl_selesai = w2.selectbox(f"Waktu penyelesaian pesanan{WAJIB}", opsi_selesai,
                                           index=opsi_selesai.index(tambah_hari_kerja(tsp, hari)),
                                           format_func=fmt_tgl_hari, key=f"f_wps_{tsp:%Y%m%d}_{hari}")
                wps = fmt_tgl_panjang(tgl_selesai)
                st.caption(f"Tertulis di dokumen: **{wp}**, selesai **{wps}**. Semua hari dihitung, termasuk akhir pekan dan tanggal merah.")
                metode = st.selectbox("Metode pengiriman", ol.METODE_KIRIM, key="f_metode")
                catatan = st.text_area("Catatan pesanan", key="f_catatan", height=70,
                                       placeholder="mis. Barang dikirim sebelum jam 12.00")
            batas = ""  # batas waktu bayar tidak lagi dicetak

    # ---------------- KANAN: preview ----------------
    with kanan:
        if mode_tambah:
            hint("Isi data perusahaan baru di sebelah kiri. Setelah disimpan, perusahaan langsung terpilih "
                 "dan preview dokumen muncul di sini.")
            return

        inp = input_dari_form(dict(
            nama_mi=nama_mi, tanggal_sp=tanggal_sp, tanggal_nego=tanggal_nego, waktu_pengerjaan=wp,
            waktu_penyelesaian=wps, qty_paket=qty, harga_satuan=harga, nama_kepala_mi=kepala, nip_kepala_mi=nip,
            alamat_mi=alamat_mi, telp_mi=telp_mi, kota_mi=kota_mi, tanggal_terima=tgl_terima,
            npsn_mi=npsn_mi, npwp_mi=npwp_mi, tanggal_shp=tgl_shp, tanggal_invoice=tgl_inv, tanggal_bayar=tgl_bayar,
            batas_waktu_bayar=batas, metode_pengiriman=metode,
            catatan_pesanan=catatan, ongkir=ongkir, kena_ppn=kena_ppn))
        errors = ol.validasi_input(inp)
        seq = seq_preview()

        # kolom wajib yang masih kosong diberi penanda agar preview tetap tampil sambil mengetik
        inp_prev = dict(inp)
        for k, pengganti in (("nama_mi", "(nama madrasah)"), ("waktu_pengerjaan", "(waktu pengerjaan)"),
                             ("waktu_penyelesaian", "(waktu penyelesaian)")):
            if not str(inp_prev.get(k, "")).strip():
                inp_prev[k] = pengganti
        try:
            rec = buat_record(inp_prev, perusahaan, seq)
        except Exception as exc:
            rec = None
            hint(f"Preview belum bisa dibuat: {esc(str(exc))}")

        if rec is not None:
            kotak_nomor(rec)
            m1, m2, m3 = st.columns(3)
            m1.metric("Jumlah paket", rec["qty_paket"])
            m2.metric("Total harga", f"Rp {rec['total_harga']}")
            m3.metric("Tagihan invoice", f"Rp {build_context(rec)['grand_total']}")
            st.caption(f"Terbilang: {rec['terbilang']}")
            tampil_preview(rec, key="prev_form")

        if errors:
            hint("Lengkapi dulu: " + "; ".join(esc(str(e)) for e in errors))
        if st.button("Simpan dan Buat PDF", type="primary", width="stretch", disabled=bool(errors) or rec is None,
                     key="btn_simpan"):
            seq_now = DB.next_sequence()
            if seq_now != seq:
                seq_preview.clear()
                st.session_state["peringatan"] = ("Nomor diperbarui karena ada pesanan baru yang tersimpan. "
                                                  "Periksa nomor pada preview, lalu simpan lagi.")
                st.rerun()
            rec_final = buat_record(inp, perusahaan, seq_now)
            proses_konfirmasi({"kind": "single", "seq_awal": seq_now, "inputs": [(perusahaan, inp)],
                               "records": [rec_final]})


# --------------------------------------------------------------------------- #
# Halaman 2: Batch Excel (kiri = unggah, kanan = hasil cek & preview)
# --------------------------------------------------------------------------- #
def halaman_batch() -> None:
    tampilkan_peringatan()
    if "hasil" in st.session_state:
        panel_hasil()
        return

    hint("Unduh template Excel, isi data pesanan, lalu unggah di sebelah kiri. Hasil pengecekan tampil di sebelah kanan.")
    kiri, kanan = st.columns([1, 1.6], gap="large")

    ok, errors, lewati = [], [], True
    with kiri:
        with st.expander("Template dan Perusahaan", expanded=True):
            st.download_button("Unduh template Excel", batch_excel.make_template_bytes(list(COMPANIES)),
                               file_name="template_batch_pesanan.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               width="stretch")
        with st.expander("Unggah File Excel", expanded=True):
            up = st.file_uploader("File Excel yang sudah diisi (.xlsx)", type=["xlsx"])
        if up is None:
            st.session_state.pop("pending", None)
        else:
            try:
                ok, errors = batch_excel.parse_upload(up)
            except Exception as exc:
                st.error(f"File tidak dapat dibaca: {exc}")
                ok, errors = [], []
            if errors:
                with st.expander(f"Baris bermasalah ({len(errors)})", expanded=True):
                    st.dataframe(pd.DataFrame(errors), hide_index=True, width="stretch")
                    lewati = st.checkbox("Lewati baris yang bermasalah dan proses sisanya")

    with kanan:
        if up is None:
            hint("Belum ada file. Hasil pengecekan dan preview akan tampil di sini setelah file diunggah.")
            return
        if not ok:
            hint("Belum ada baris valid yang bisa diproses.")
            return
        if not lewati:
            hint("Ada baris bermasalah. Centang “Lewati baris yang bermasalah” di sebelah kiri untuk melanjutkan.")
            return
        if DB is None:
            st.error(f"Database belum terhubung: {DB_ERROR}")
            return

        seq = DB.next_sequence()
        inputs = [(p, inp) for _, p, inp in ok]
        records = [buat_record(inp, p, seq + i) for i, (p, inp) in enumerate(inputs)]
        pending = {"kind": "batch", "seq_awal": seq, "inputs": inputs, "records": records}

        judul("Hasil pengecekan")
        total = sum(int(r["total_harga"].replace(".", "")) for r in records)
        m1, m2, m3 = st.columns(3)
        m1.metric("Jumlah pesanan", len(records))
        m2.metric("Total nilai", f"Rp {format_ribuan(total)}")
        m3.metric("Rentang nomor", f"{records[0]['id_pesanan']} – {records[-1]['id_pesanan']}")
        df = pd.DataFrame(records)[["id_pesanan", "perusahaan", "nama_mi", "tanggal_sp", "qty_paket",
                                    "harga_satuan", "total_harga", "terbilang", "no_sp", "no_bast"]]
        st.dataframe(df, hide_index=True, width="stretch")
        belum = sorted({r["perusahaan"] for r in records if COMPANIES[r["perusahaan"]]["direktur"].strip() in ("", "-")})
        if belum:
            st.warning(f"Nama direktur belum diisi untuk: {', '.join(belum)}. Dokumen akan tercetak “-”.")
        judul("Preview pesanan pertama")
        tampil_preview(records[0], key="prev_batch", tinggi=520)
        st.caption("Membuat PDF butuh sekitar 3–6 detik per pesanan.")
        if st.button(f"Simpan dan Buat PDF ({len(records)} pesanan)", type="primary", width="stretch"):
            proses_konfirmasi(pending)


# --------------------------------------------------------------------------- #
# Halaman 3: Riwayat
# --------------------------------------------------------------------------- #
FILE_RIWAYAT_LAMA = Path(cc.DATA_DIR) / "riwayat_dihapus.json"  # sisa mekanisme lama (sembunyikan saja)


def kunci_riwayat(r) -> str:
    return f"{r['id_pesanan']}|{r['timestamp']}"


def hapus_riwayat(r) -> None:
    """Hapus PERMANEN satu pesanan dari database (Google Sheets / CSV lokal). Tidak bisa dibatalkan.

    Nomor urut dihitung dari nomor SP tertinggi yang masih ada (max + 1), jadi bila yang dihapus
    pesanan terakhir, nomornya kosong lagi dan dipakai pesanan berikutnya."""
    DB.delete_order(str(r["id_pesanan"]), str(r["timestamp"]))
    seq_preview.clear()  # preview nomor langsung memakai urutan terbaru


def migrasi_riwayat_lama() -> None:
    """Pesanan yang dulu 'dihapus' (hanya disembunyikan lewat riwayat_dihapus.json) dihapus permanen sekali saja."""
    if not FILE_RIWAYAT_LAMA.exists():
        return
    try:
        kunci = json.loads(FILE_RIWAYAT_LAMA.read_text(encoding="utf-8"))
        for k in kunci:
            id_, _, ts = str(k).partition("|")
            DB.delete_order(id_, ts or None)
        FILE_RIWAYAT_LAMA.rename(FILE_RIWAYAT_LAMA.with_suffix(".json.bak"))
        seq_preview.clear()
    except Exception as exc:
        st.warning(f"Pesanan yang dulu disembunyikan belum bisa dihapus permanen: {exc}")


def halaman_riwayat() -> None:
    tampilkan_peringatan()
    hint("Cari pesanan lama dan cetak ulang dokumennya kapan saja. Bisa memilih banyak baris sekaligus.")
    if DB is None:
        st.error(f"Database belum terhubung: {DB_ERROR}")
        return
    c1, c2, c3 = st.columns([3, 2, 1])
    cari = c1.text_input("Cari (madrasah, nomor, ID…)", placeholder="ketik untuk menyaring")
    filter_p = c2.multiselect("Perusahaan", list(COMPANIES))
    c3.write("")
    if c3.button("Muat ulang", width="stretch"):
        st.rerun()

    migrasi_riwayat_lama()
    df = DB.get_all()
    if df.empty:
        st.info("Belum ada pesanan tersimpan.")
        return
    df = df.iloc[::-1].reset_index(drop=True)  # terbaru di atas
    if filter_p:
        df = df[df["perusahaan"].isin(filter_p)]
    if cari.strip():
        q = cari.strip().lower()
        df = df[df.apply(lambda r: q in " ".join(map(str, r.values)).lower(), axis=1)]
    st.caption(f"{len(df)} pesanan • sumber data: {DB.mode}")
    tampil = ["timestamp", "id_pesanan", "perusahaan", "nama_mi", "tanggal_sp", "qty_paket", "total_harga", "no_sp"]
    # Pilihan tabel disimpan sebagai nomor urut baris, jadi harus dikosongkan bila isi tabel berubah
    # (pencarian, filter perusahaan, jumlah data) agar tidak menunjuk baris yang sudah tidak ada.
    tanda = hashlib.md5(f"{cari}|{sorted(filter_p)}|{len(df)}".encode()).hexdigest()[:8]
    ev = st.dataframe(df[tampil], hide_index=True, width="stretch", on_select="rerun",
                      selection_mode="multi-row",
                      key=f"tabel_riwayat_{st.session_state.get('versi_riwayat', 0)}_{tanda}")
    idx = [i for i in (ev.selection.rows if ev and ev.selection else []) if 0 <= i < len(df)]
    if not idx:
        st.info("Pilih satu atau beberapa baris pada tabel untuk mencetak ulang atau menghapus.")
        return
    recs = [df.iloc[i].to_dict() for i in idx]
    banyak = len(recs) > 1
    if banyak:
        judul(f"{len(recs)} pesanan dipilih")
        st.caption(", ".join(f"{r['id_pesanan']} ({r['nama_mi']})" for r in recs))
    else:
        judul(f"{esc(str(recs[0]['id_pesanan']))} — {esc(str(recs[0]['nama_mi']))}")
    kunci = hashlib.md5("|".join(sorted(kunci_riwayat(r) for r in recs)).encode()).hexdigest()[:12]
    hilang = sorted({str(r["perusahaan"]) for r in recs if r["perusahaan"] not in COMPANIES})
    if hilang:
        st.error("Perusahaan tidak ada lagi di konfigurasi: " + ", ".join(f"“{p}”" for p in hilang)
                 + ". Dokumen pesanan tersebut tidak bisa disiapkan.")

    yakin = st.checkbox(
        f"Saya yakin ingin menghapus {len(recs)} pesanan ini secara permanen (tidak bisa dibatalkan)" if banyak
        else "Saya yakin ingin menghapus pesanan ini secara permanen (tidak bisa dibatalkan)",
        key=f"yakin_{kunci}")
    b1, b2 = st.columns(2)
    siapkan = b1.button("Siapkan dokumen", key=f"siapkan_{kunci}", disabled=bool(hilang), width="stretch")
    hapus = b2.button("Hapus permanen", key=f"hapus_{kunci}", type="primary", disabled=not yakin, width="stretch")

    if hapus:
        for r in recs:
            hapus_riwayat(r)
        st.session_state.pop("reprint", None)
        st.session_state["versi_riwayat"] = st.session_state.get("versi_riwayat", 0) + 1  # kosongkan pilihan tabel
        st.session_state["flash"] = (f"{len(recs)} pesanan dihapus permanen." if banyak
                                     else f"Pesanan {recs[0]['id_pesanan']} dihapus permanen.")
        st.rerun()
    if siapkan:
        try:
            with st.spinner(f"Membuat dokumen… ({len(recs)} pesanan)" if banyak else "Membuat dokumen…"):
                hasil = {}
                for r in recs:
                    hasil.update(generate_files(r))
            st.session_state["reprint"] = (kunci, hasil)
        except Exception as exc:
            st.error(f"Gagal: {exc}")
    rp = st.session_state.get("reprint")
    if rp and rp[0] == kunci:
        if not banyak:
            tombol_unduh(rp[1], key=f"re_{kunci}")
        else:
            st.success(f"Dokumen {len(recs)} pesanan siap diunduh.")
            d1, d2 = st.columns(2)
            d1.download_button("Unduh semua PDF (ZIP)", de.make_zip({n: b for n, b in rp[1].items() if n.endswith(".pdf")}),
                               file_name="Dokumen_riwayat_pdf.zip", mime="application/zip", key=f"re_pdf_{kunci}",
                               width="stretch")
            d2.download_button("Unduh semua DOCX (ZIP)", de.make_zip({n: b for n, b in rp[1].items() if n.endswith(".docx")}),
                               file_name="Dokumen_riwayat_docx.zip", mime="application/zip", key=f"re_docx_{kunci}",
                               width="stretch")


# --------------------------------------------------------------------------- #
# Halaman 4: Perusahaan & Template
# --------------------------------------------------------------------------- #
def halaman_perusahaan() -> None:
    tampilkan_peringatan()
    pilih_otomatis("edit_pilih")
    hint("Kelola data perusahaan penyedia, direktur, dan template dokumennya. "
         "Untuk menambah perusahaan, pilih opsi paling bawah pada dropdown.")

    status = pd.DataFrame([{
        "Perusahaan": n, "Nama resmi": c["nama_resmi"], "Direktur": c["direktur"],
        "NPWP": c.get("npwp", "-"), "Kode nomor": kode_perusahaan(n),
        "Rekening": (f"{c.get('bank', '')} {c.get('no_rekening', '')}".strip() or "-"),
        "Template": f"{sum((cc.BASE_DIR / c[f'{k.lower()}_template']).exists() for k in cc.DOKUMEN)}/{len(cc.DOKUMEN)} dokumen",
        "Diunggah manual": ", ".join(c.get("custom_docs", [])) or "-",
    } for n, c in COMPANIES.items()])
    st.dataframe(status, hide_index=True, width="stretch")

    nama = st.selectbox("Pilih perusahaan", list(COMPANIES) + [ADD_OPT], key="edit_pilih")
    if nama == ADD_OPT:
        with st.expander("Perusahaan Baru", expanded=True):
            form_tambah_perusahaan("tab", "edit_pilih")
        return

    c = COMPANIES[nama]
    with st.expander("Data Perusahaan", expanded=True):
        with st.form(f"edit_{nama}", border=False):
            e1, e2 = st.columns(2)
            resmi = e1.text_input("Nama resmi", c["nama_resmi"])
            direktur = e2.text_input("Nama direktur", "" if c["direktur"] == "-" else c["direktur"])
            e3, e4, e5 = st.columns(3)
            jabatan = e3.text_input("Jabatan", c["jabatan"])
            npwp = e4.text_input("NPWP", "" if c.get("npwp", "-") == "-" else c["npwp"])
            kode = e5.text_input("Kode pada nomor dokumen", kode_perusahaan(nama), disabled=nama in KODE_PERUSAHAAN,
                                 help="Muncul pada semua nomor dokumen. Bila dikunci, kode diatur di KODE_PERUSAHAAN pada app.py.")
            alamat = st.text_input("Alamat", c["alamat"])
            telp = st.text_input("No. telepon", "" if c["telp"] == "-" else c["telp"])
            if st.form_submit_button("Simpan perubahan", type="primary"):
                if not kode.strip():
                    st.error("Kode nomor dokumen wajib diisi.")
                    st.stop()
                cc.save_company(nama, dict(nama_resmi=resmi.strip(), direktur=direktur.strip() or "-",
                                           jabatan=jabatan.strip() or "Direktur", kode_nomor=kode.strip().upper(),
                                           npwp=npwp.strip() or "-", alamat=alamat.strip() or "-", telp=telp.strip() or "-",
                                           kode_manual=True))
                st.session_state["flash"] = f"Data **{nama}** disimpan. Berlaku untuk dokumen berikutnya."
                st.rerun()
        st.caption("Nama direktur & data perusahaan dibaca saat dokumen dibuat, jadi tidak perlu mengubah template.")

    with st.expander("Template", expanded=True):
        unduhan = [("Kop surat", "kop_template")] + [(lbl, f"{k.lower()}_template") for k, lbl in cc.DOKUMEN.items()]
        for baris in range(0, len(unduhan), 3):
            cols = st.columns(3)
            for col, (label, key) in zip(cols, unduhan[baris:baris + 3]):
                pth = cc.BASE_DIR / c.get(key, "")
                if pth.exists():
                    col.download_button(f"Unduh {label}", pth.read_bytes(), file_name=pth.name, key=f"dl_{nama}_{key}",
                                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                        width="stretch")
        st.markdown("**Ganti / perbarui template perusahaan ini**")
        mode, kop, docs = form_template_upload(nama, f"ganti_{nama}")
        if st.button("Pasang template", key=f"pasang_{nama}", type="primary"):
            try:
                with st.spinner("Memasang template…"):
                    pesan = pasang_template(nama, mode, kop, docs)
                st.session_state["flash"] = f"{nama}: {pesan}"
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))

    with st.expander("Hapus Data Perusahaan", expanded=False):
        if len(COMPANIES) <= 1:
            st.info("Perusahaan terakhir tidak bisa dihapus.")
        else:
            yakin = st.checkbox(f"Saya yakin ingin menghapus data “{nama}”", key=f"yakin_{nama}")
            if st.button(f"Hapus perusahaan “{nama}”", key=f"hapus_{nama}", type="primary", disabled=not yakin):
                cc.delete_company(nama)
                st.session_state.pop("edit_pilih", None)
                st.session_state.pop("sel_perusahaan", None)
                st.session_state.pop(f"yakin_{nama}", None)
                st.session_state["flash"] = f"Perusahaan {nama} dihapus."
                st.rerun()


# --------------------------------------------------------------------------- #
# Navigasi (tombol bergaya tab)
# --------------------------------------------------------------------------- #
hero_global()

MENU = ["Buat Dokumen", "Batch Excel", "Riwayat", "Perusahaan & Template"]
with st.container(key="nav"):
    if hasattr(st, "segmented_control"):
        pilihan = st.segmented_control("Menu", MENU, default=MENU[0], key="menu_utama",
                                       label_visibility="collapsed")
    else:  # Streamlit lama
        pilihan = st.radio("Menu", MENU, horizontal=True, key="menu_utama", label_visibility="collapsed")
menu = pilihan or st.session_state.get("_menu_terakhir", MENU[0])  # None = tombol aktif diklik ulang
st.session_state["_menu_terakhir"] = menu

{
    "Buat Dokumen": halaman_form,
    "Batch Excel": halaman_batch,
    "Riwayat": halaman_riwayat,
    "Perusahaan & Template": halaman_perusahaan,
}[menu]()