"""Pengisian tag Jinja2 via docxtpl + konversi DOCX -> PDF.

Konversi PDF:
  * Linux/Cloud/Mac : LibreOffice headless (`soffice --headless --convert-to pdf`)
  * Windows lokal   : docx2pdf (butuh Microsoft Word) bila LibreOffice tidak ditemukan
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


def docx_to_pdf(docx_bytes_or_path: bytes | str | Path) -> bytes:
    """Konversi .docx (bytes atau path) menjadi bytes PDF."""
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        src = tmp_path / "dokumen.docx"
        if isinstance(docx_bytes_or_path, (bytes, bytearray)):
            src.write_bytes(docx_bytes_or_path)
        else:
            shutil.copy(docx_bytes_or_path, src)

        soffice = _find_soffice()
        if soffice:
            def _jalankan(profile: Path) -> None:
                cmd = [
                    soffice, f"-env:UserInstallation={profile.as_uri()}",
                    "--headless", "--convert-to", "pdf", "--outdir", str(tmp_path), str(src),
                ]
                subprocess.run(cmd, check=True, capture_output=True, timeout=180)

            try:
                # satu profil bersama -> konversi diserialkan dengan lock
                with _LO_LOCK:
                    _LO_PROFILE.mkdir(parents=True, exist_ok=True)
                    _jalankan(_LO_PROFILE)
            except Exception:
                # profil bersama rusak/terkunci -> ulangi dengan profil baru
                _jalankan(tmp_path / "lo_profile")
        elif platform.system() == "Windows":
            from docx2pdf import convert  # type: ignore

            # Streamlit menjalankan skrip di thread terpisah -> COM harus diinisialisasi
            # per thread. Word juga satu instance, jadi panggilan diserialkan dengan lock.
            import pythoncom  # type: ignore  (terpasang bersama pywin32 dari docx2pdf)

            with _WORD_LOCK:
                pythoncom.CoInitialize()
                try:
                    convert(str(src), str(tmp_path / "dokumen.pdf"))
                finally:
                    pythoncom.CoUninitialize()
        else:
            raise RuntimeError(
                "LibreOffice tidak ditemukan. Install LibreOffice (apt install libreoffice) "
                "atau jalankan di Windows dengan Microsoft Word + docx2pdf."
            )
        pdf = tmp_path / "dokumen.pdf"
        if not pdf.exists():
            raise RuntimeError("Konversi PDF gagal: file hasil tidak ditemukan.")
        return pdf.read_bytes()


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