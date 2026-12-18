"""Konfigurasi perusahaan penyedia.

4 perusahaan bawaan didefinisikan di DEFAULT_COMPANIES. Perubahan (mis. nama direktur)
dan perusahaan baru yang ditambahkan lewat aplikasi disimpan di data/companies.json,
sehingga permanen dan tidak perlu mengubah kode.
"""
from __future__ import annotations

import json
from pathlib import Path

from utils import slugify

BASE_DIR = Path(__file__).parent
TEMPLATE_DIR = BASE_DIR / "templates"
KOP_DIR = TEMPLATE_DIR / "kop"
DATA_DIR = BASE_DIR / "data"
COMPANIES_JSON = DATA_DIR / "companies.json"
EKSTRA_LAMA = DATA_DIR / "perusahaan_ekstra.json"  # format lama, hanya dibaca

# Kode tetap pada nomor dokumen, mis. 001/SP/SKS/XII/2026
KODE_NOMOR_DEFAULT = "SKS"

# Detail paket (sama untuk semua perusahaan)
NAMA_PAKET = "Banper Menulis Siswa Kelas I dan II MI"
HARGA_SATUAN_DEFAULT = 100_000

# Harga satuan khusus per perusahaan. Kunci = potongan nama (huruf kecil) yang dicocokkan
# ke nama di dropdown atau nama resmi. Perusahaan lain memakai HARGA_SATUAN_DEFAULT.
HARGA_KHUSUS: dict[str, int] = {
    "global gemilang": 91_000,
}


def harga_satuan_untuk(nama: str, nama_resmi: str = "") -> int:
    """Harga satuan bawaan untuk satu perusahaan."""
    for teks in (nama, nama_resmi):
        t = str(teks).lower()
        for kunci, harga in HARGA_KHUSUS.items():
            if kunci in t:
                return harga
    return HARGA_SATUAN_DEFAULT

ITEM_PAKET = [
    "Buku Bergaris Dua (Reguler) - 3 unit",
    "Buku Bergaris Tiga Atau Lima (Buku Halus Besar) - 3 Unit",
    "Buku Tulis Polos Atau Buku Gambar - 1 Unit",
    "Buku Kotak Sedang - 1 Unit",
    "Buku Berlatih Menulis Huruf Dan Angka - 1 Unit",
    "Buku Berlatih Menulis Suku Kata - 1 Unit",
    "Buku Berlatih Menulis Kata - 1 Unit",
    "Buku Berlatih Menulis Kalimat - 1 Unit",
    "Pensil Grafit Segitiga - 3 Unit",
    "Penghapus - 2 Unit",
    "Rautan Pensil - 1 Unit",
    "Penggaris Anak - 1 Unit",
    "Pensil Warna - 1 Unit",
]

# Jenis dokumen (urutan = urutan tampil). Kunci template di data perusahaan: "<kode>_template".
DOKUMEN = {
    "SP": "Surat Pesanan",
    "SHP": "Surat Hasil Pemeriksaan",
    "BAST": "Berita Acara Serah Terima",
    "BAP": "Berita Acara Pengiriman",
    "INV": "Invoice",
    "KUI": "Kuitansi",
}

PERLU_DILENGKAPI = "-"  # penanda data yang belum diisi (bisa diedit di menu Kelola Perusahaan)

# =========================================================================== #
# ISI NAMA BANK DAN NOMOR REKENING DI SINI (dicetak di Invoice).
# Tulis di antara tanda kutip. Perusahaan tambahan: buat baris baru dengan
# nama pendek yang sama persis dengan yang tampil di dropdown.
# =========================================================================== #
REKENING: dict[str, dict[str, str]] = {
    "Ladang Artha Raya": {"bank": "BSI a.n. PT Ladang Artha Raya", "no_rekening": "7399314784"},
    "GKS":               {"bank": "BSI a.n. CV Garuda Karya Surabaya", "no_rekening": "7399314873"},
    "Danadyaksa":        {"bank": "BSI Jemursari a.n. CV Danadyaksa Wiratama", "no_rekening": "7399618635"},
    "Abyakta":           {"bank": "BSI Jemursari a.n. CV Abyakta Bumi Perkasa", "no_rekening": "7399790788"},
}

DEFAULT_COMPANIES: dict[str, dict] = {
    "Ladang Artha Raya": {
        "nama_resmi": "PT Ladang Artha Raya",
        "kode_nomor": KODE_NOMOR_DEFAULT,
        "direktur": "Muhammad Damar Ersyah",
        "jabatan": "Direktur",
        "alamat": "Ascom Saharjo, Menteng Dalam, Kec. Tebet, Kota Jakarta Selatan, DKI Jakarta 12960",
        "telp": "(021) 2784-3216",
        "kop_template": "templates/kop/kop_ladang_artha_raya.docx",
        "sp_template": "templates/sp_ladang_artha_raya.docx",
        "bast_template": "templates/bast_ladang_artha_raya.docx",
    },
    "GKS": {
        "nama_resmi": "CV Garuda Karya Surabaya",
        "kode_nomor": KODE_NOMOR_DEFAULT,
        "direktur": "Ratna Wulaningsih, S.Psi.",
        "jabatan": "Direktur",
        "alamat": "Pakuwon Tower (Tunjungan Plaza 6) Lt. 22 OT 18, Jl. Embong Malang No. 21-31, "
                  "Kel. Kedungdoro, Kec. Tegalsari, Kota Surabaya, Jawa Timur 60261",
        "telp": PERLU_DILENGKAPI,
        "kop_template": "templates/kop/kop_gks.docx",
        "sp_template": "templates/sp_gks.docx",
        "bast_template": "templates/bast_gks.docx",
    },
    "Danadyaksa": {
        "nama_resmi": "CV Danadyaksa Wiratama",
        "kode_nomor": KODE_NOMOR_DEFAULT,
        "direktur": "Arik Ade Prasetyo",
        "jabatan": "Direktur",
        "alamat": "Ruko Ngelom Regency Blok B-5, Kel. Ngelom, Kec. Taman, Sidoarjo",
        "telp": PERLU_DILENGKAPI,
        "kop_template": "templates/kop/kop_danadyaksa.docx",
        "sp_template": "templates/sp_danadyaksa.docx",
        "bast_template": "templates/bast_danadyaksa.docx",
    },
    "Abyakta": {
        "nama_resmi": "CV Abyakta Bumi Perkasa",
        "kode_nomor": KODE_NOMOR_DEFAULT,
        "direktur": "Ali Dwi Mustova",
        "jabatan": "Direktur",
        "alamat": "Jl. Wedoro Novena Blok 3 No. 15B, Wedoro, Waru, Sidoarjo",
        "telp": PERLU_DILENGKAPI,
        "kop_template": "templates/kop/kop_abyakta.docx",
        "sp_template": "templates/sp_abyakta.docx",
        "bast_template": "templates/bast_abyakta.docx",
    },
}


for _c in DEFAULT_COMPANIES.values():
    _c.setdefault("npwp", "-")


def _lengkapi(c: dict) -> dict:
    """Pastikan semua kunci template dokumen ada (data lama hanya punya sp/bast)."""
    sp = Path(c.get("sp_template", ""))
    slug = sp.stem[3:] if sp.stem.startswith("sp_") else sp.stem
    for kode in DOKUMEN:
        c.setdefault(f"{kode.lower()}_template", f"templates/{kode.lower()}_{slug}.docx")
    c.setdefault("npwp", "-")
    c.setdefault("custom_docs", [])  # dokumen yang diunggah manual (tidak ditimpa saat template dibangun ulang)
    return c


def _baca_json(path: Path) -> dict:
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            return {}
    return {}


def _load_overrides() -> dict:
    return _baca_json(COMPANIES_JSON)


def _tulis_overrides(overrides: dict) -> None:
    DATA_DIR.mkdir(exist_ok=True)
    COMPANIES_JSON.write_text(json.dumps(overrides, indent=2, ensure_ascii=False), encoding="utf-8")


def load_companies() -> dict[str, dict]:
    """Gabungan perusahaan bawaan + perubahan/penambahan dari data/companies.json."""
    merged = {k: dict(v, builtin=True) for k, v in DEFAULT_COMPANIES.items()}
    ekstra, overrides = _baca_json(EKSTRA_LAMA), _load_overrides()
    for nama, data in ekstra.items():  # data yang tersimpan di versi lama
        if nama in merged:
            merged[nama].update(data)
    for nama, data in overrides.items():
        if nama in merged:
            merged[nama].update(data)
        else:
            merged[nama] = dict(ekstra.get(nama, {}), **data, builtin=False)
    for nama, c in merged.items():  # rekening hanya diambil dari REKENING di atas
        r = REKENING.get(nama, {})
        c.update(bank=r.get("bank", ""), no_rekening=r.get("no_rekening", ""))
    return {n: _lengkapi(c) for n, c in merged.items() if not c.get("dihapus")}


def save_company(nama: str, data: dict) -> None:
    """Simpan/ubah satu perusahaan ke data/companies.json."""
    overrides = _load_overrides()
    if overrides.get(nama, {}).get("dihapus"):  # nama yang pernah dihapus didaftarkan lagi
        overrides[nama] = {"custom_docs": [], "kode_manual": False}
    overrides.setdefault(nama, {}).update({k: v for k, v in data.items() if k != "builtin"})
    _tulis_overrides(overrides)


def delete_company(nama: str) -> None:
    """Hapus perusahaan. Perusahaan bawaan ditandai "dihapus" karena datanya ada di kode."""
    overrides = _load_overrides()
    if nama in DEFAULT_COMPANIES:
        overrides[nama] = {"dihapus": True}
    else:
        overrides.pop(nama, None)
    _tulis_overrides(overrides)


def template_path(nama: str, kode: str) -> Path:
    """Path template .docx untuk jenis dokumen `kode` (SP/SHP/BAST/BAP/INV/KUI)."""
    return BASE_DIR / load_companies()[nama][f"{kode.lower()}_template"]


def template_paths(nama: str) -> tuple[Path, Path]:  # kompatibilitas
    return template_path(nama, "SP"), template_path(nama, "BAST")


def new_company_paths(nama: str) -> dict[str, str]:
    """Path relatif template untuk perusahaan baru."""
    s = slugify(nama)
    d = {"kop_template": f"templates/kop/kop_{s}.docx"}
    d.update({f"{k.lower()}_template": f"templates/{k.lower()}_{s}.docx" for k in DOKUMEN})
    return d