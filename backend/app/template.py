"""Pembuat template .xlsx Office Quest (openpyxl).

Port dari ``unduhTemplate`` di ``index.html`` (SheetJS):
data AOA dari generator -> satu sheet bernama "Data" -> file .xlsx.
Tidak ada rumus, format, atau kolom tambahan — isi sel dan nama sheet
harus identik dengan template browser (lihat tes paritas 3.3).
"""

import io

from openpyxl import Workbook

from app.generator import buat_data_tugas
from app.registri import ambil_jenis

NAMA_SHEET = "Data"


def buat_template(tugas_id, seed, tier=1):
    """Workbook openpyxl berisi satu sheet "Data" dari data tugas."""
    aoa = buat_data_tugas(tugas_id, seed, tier)
    wb = Workbook()
    ws = wb.active
    ws.title = NAMA_SHEET
    for baris in aoa:
        ws.append(list(baris))
    return wb


def template_ke_bytes(tugas_id, seed, tier=1):
    """Template .xlsx sebagai bytes (siap diunduh / dikirim API)."""
    wb = buat_template(tugas_id, seed, tier)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def nama_file_template(tugas_id):
    """Nama file template untuk jenis tugas (dari registri)."""
    return ambil_jenis(tugas_id)["nama_file_template"]
