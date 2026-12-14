"""Pengisian tag Jinja2 via docxtpl + konversi DOCX -> PDF.

Konversi PDF:
  * Linux/Cloud/Mac : LibreOffice headless (`soffice --headless --convert-to pdf`)
  * Windows lokal   : Microsoft Word via COM (pywin32) bila LibreOffice tidak ditemukan
"""
from __future__ import annotations

import io
import platform
import shutil
import subprocess
import tempfile
import threading
import zipfile
from pathlib import Path

from docxtpl import DocxTemplate

_WORD_LOCK = threading.Lock()
_LO_LOCK = threading.Lock()
# Profil LibreOffice dipakai ulang antar konversi -> tidak perlu membangun profil baru tiap kali (jauh lebih cepat).
_LO_PROFILE = Path(tempfile.gettempdir()) / "docgen_lo_profile"


# --------------------------------------------------------------------------- #
# Render DOCX
# --------------------------------------------------------------------------- #
def render_docx(template_path: str | Path, context: dict) -> bytes:
    """Isi template .docx dengan context, kembalikan bytes .docx."""
    tpl = DocxTemplate(str(template_path))
    tpl.render(context)
    buf = io.BytesIO()
    tpl.save(buf)
    return buf.getvalue()


# --------------------------------------------------------------------------- #
# DOCX -> PDF
# --------------------------------------------------------------------------- #
def _find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if Path(p).exists():
            return p
    return None


def _word_ke_pdf(pasangan: list[tuple[Path, Path]]) -> None:
    """Konversi lewat Microsoft Word (COM langsung, tanpa docx2pdf) agar path file tidak disalahartikan sebagai folder."""
    import pythoncom  # type: ignore  (terpasang bersama pywin32)
    import win32com.client  # type: ignore

    # Streamlit menjalankan skrip di thread terpisah -> COM diinisialisasi per thread.
    # Word cukup satu instance, jadi panggilan diserialkan dengan lock.
    with _WORD_LOCK:
        pythoncom.CoInitialize()
        word = None
        try:
            word = win32com.client.DispatchEx("Word.Application")  # instance baru, Word milik user tidak tersentuh
            word.Visible = False
            word.DisplayAlerts = 0
            for src, pdf in pasangan:
                doc = word.Documents.Open(str(src.resolve()), ReadOnly=True, AddToRecentFiles=False)
                try:
                    doc.SaveAs2(str(pdf.resolve()), FileFormat=17)  # 17 = wdFormatPDF
                finally:
                    doc.Close(False)
        finally:
            if word is not None:
                word.Quit()
            pythoncom.CoUninitialize()


def _konversi(sumber: list) -> list[bytes]:
    """Konversi beberapa .docx (bytes atau path) -> list bytes PDF dengan SATU kali jalan LibreOffice/Word."""
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        srcs: list[Path] = []
        for i, s in enumerate(sumber):
            f = tmp_path / f"dokumen{i}.docx"
            if isinstance(s, (bytes, bytearray)):
                f.write_bytes(s)
            else:
                shutil.copy(s, f)
            srcs.append(f)

        soffice = _find_soffice()
        if soffice:
            def _jalankan(profile: Path) -> None:
                cmd = [
                    soffice, f"-env:UserInstallation={profile.as_uri()}",
                    "--headless", "--convert-to", "pdf", "--outdir", str(tmp_path), *map(str, srcs),
                ]
                subprocess.run(cmd, check=True, capture_output=True, timeout=300)

            try:
                # satu profil bersama -> konversi diserialkan dengan lock
                with _LO_LOCK:
                    _LO_PROFILE.mkdir(parents=True, exist_ok=True)
                    _jalankan(_LO_PROFILE)
            except Exception:
                # profil bersama rusak/terkunci -> ulangi dengan profil baru
                _jalankan(tmp_path / "lo_profile")
        elif platform.system() == "Windows":
            _word_ke_pdf([(f, f.with_suffix(".pdf")) for f in srcs])
        else:
            raise RuntimeError(
                "LibreOffice tidak ditemukan. Install LibreOffice (apt install libreoffice) "
                "atau jalankan di Windows dengan Microsoft Word."
            )

        hasil: list[bytes] = []
        for f in srcs:
            pdf = f.with_suffix(".pdf")
            if not pdf.exists():
                raise RuntimeError("Konversi PDF gagal: file hasil tidak ditemukan.")
            hasil.append(pdf.read_bytes())
        return hasil


def docx_to_pdf(docx_bytes_or_path: bytes | str | Path) -> bytes:
    """Konversi satu .docx (bytes atau path) menjadi bytes PDF."""
    return _konversi([docx_bytes_or_path])[0]


def docx_to_pdfs(docx_list: list) -> list[bytes]:
    """Konversi banyak .docx sekaligus (satu kali jalan LibreOffice/Word) -> list bytes PDF, urutan sama."""
    return _konversi(list(docx_list))


def merge_pdfs(pdfs: list[bytes]) -> bytes:
    """Gabungkan beberapa PDF (bytes) menjadi satu PDF."""
    import pymupdf

    out = pymupdf.open()
    for data in pdfs:
        with pymupdf.open(stream=data, filetype="pdf") as d:
            out.insert_pdf(d)
    return out.tobytes()


# --------------------------------------------------------------------------- #
# Validasi template (untuk template yang diunggah user)
# --------------------------------------------------------------------------- #
def validate_template(path: str | Path, context: dict) -> None:
    """Coba render; lempar exception bila tag Jinja2 rusak."""
    render_docx(path, context)


# --------------------------------------------------------------------------- #
# Paket ZIP (batch)
# --------------------------------------------------------------------------- #
def make_zip(files: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
    return buf.getvalue()