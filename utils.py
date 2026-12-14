"""Utilitas: format Rupiah, bulan Romawi, terbilang, tanggal Indonesia."""
from __future__ import annotations

import re
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal

from num2words import num2words

BULAN_ID = [
    "", "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember",
]
HARI_ID = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
ROMAWI = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"]


def format_ribuan(angka: int | float) -> str:
    """100000 -> '100.000' (pemisah ribuan titik)."""
    return f"{int(angka):,}".replace(",", ".")


def format_rupiah_desimal(angka: int | float | Decimal) -> str:
    """1234567 -> '1.234.567,00'; Decimal('90090.09') -> '90.090,09' (titik ribuan, koma desimal, 2 digit)."""
    d = Decimal(str(angka)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return f"{d:,.2f}".replace(",", "\x00").replace(".", ",").replace("\x00", ".")


def parse_ribuan(teks: str | int | float) -> int:
    """'100.000' / 'Rp 100.000' / 100000 -> 100000."""
    if isinstance(teks, (int, float)):
        return int(teks)
    digits = re.sub(r"[^\d]", "", str(teks))
    return int(digits) if digits else 0


def bulan_romawi(bulan: int) -> str:
    return ROMAWI[bulan]


def terbilang_rupiah(angka: int) -> str:
    """1000000 -> 'Satu Juta Rupiah'."""
    if int(angka) == 0:
        return "Nol Rupiah"
    kata = num2words(int(angka), lang="id")
    return kata.title() + " Rupiah"


def tanggal_indonesia(tgl: date) -> str:
    """date(2026,12,11) -> '11 Desember 2026'."""
    return f"{tgl.day} {BULAN_ID[tgl.month]} {tgl.year}"


def hari_indonesia(tgl: date) -> str:
    return HARI_ID[tgl.weekday()]


_FORMAT_TGL = (
    "%d %B %Y", "%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d.%m.%Y",
    "%Y-%m-%d %H:%M:%S",  # hasil baca Excel sebagai teks
)


def parse_tanggal(nilai) -> date:
    """Terima date/datetime/Timestamp/teks (mis. '11 Desember 2026', '11/12/2026')."""
    if nilai is None or (isinstance(nilai, float) and nilai != nilai):
        raise ValueError("tanggal kosong")
    if isinstance(nilai, datetime):
        return nilai.date()
    if isinstance(nilai, date):
        return nilai
    if hasattr(nilai, "to_pydatetime"):  # pandas Timestamp
        return nilai.to_pydatetime().date()
    teks = str(nilai).strip()
    # Ganti nama bulan Indonesia -> angka agar bisa di-parse
    m = re.match(r"^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})$", teks)
    if m:
        nama = m.group(2).capitalize()
        if nama in BULAN_ID:
            return date(int(m.group(3)), BULAN_ID.index(nama), int(m.group(1)))
    for fmt in _FORMAT_TGL:
        try:
            return datetime.strptime(teks, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Format tanggal tidak dikenali: {nilai!r}")


def slugify(teks: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", teks.lower()).strip("_")


def safe_filename(teks: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', "-", teks).strip()