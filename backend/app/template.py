"""Pembuat template .xlsx Office Quest (openpyxl).

Port dari ``unduhTemplate`` di ``index.html`` (SheetJS):
data AOA dari generator -> satu sheet bernama "Data" -> file .xlsx.
Tidak ada rumus, format, atau kolom tambahan — isi sel dan nama sheet
harus identik dengan template browser (lihat tes paritas 3.3).
"""

import io

from openpyxl import Workbook

from app.checker import alamat_sasaran, muat_aturan
from app.generator import buat_data_tugas, buat_rng_dari_seed
from app.registri import ambil_jenis

NAMA_SHEET = "Data"

# 8.11: header kolom yang menandakan uang — sel angka di kolom ini
# ditulis sebagai teks "Rp..." (bukan angka polos) supaya rumus
# pemain (B*C) ikut gagal, bukan cuma SUM.
_HEADER_UANG = ("harga", "biaya", "penjualan", "bonus", "upah")
# 8.11: sel error yang disisipkan ke satu sel jawaban kosong.
_SEL_ERROR = "#DIV/0!"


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


def _format_ribuan(nilai):
    """Bilangan bulat dengan pemisah ribuan titik ('410.000')."""
    return f"{nilai:,}".replace(",", ".")


def _baris_data(ws):
    """Baris data (bukan header, bukan baris jawaban): baris >= 2
    yang punya nilai di luar kolom label (A). Baris jawaban
    (Total/Rata-rata/dll.) kosong di semua kolom nilai."""
    akhir = 1
    for baris in range(2, ws.max_row + 1):
        if any(ws.cell(row=baris, column=kolom).value is not None for kolom in range(2, ws.max_column + 1)):
            akhir = baris
    return akhir


def _rusakkan(wb, tugas_id, seed, tier=1):
    """Sisipkan cacat ke template (8.11, perbaiki_file_rusak).

    Cacatnya deterministik dari seed tugas (unduh ulang = cacat
    yang sama): (1) satu baris data digandakan — disisipkan
    sesudah aslinya, jadi semua baris di bawahnya bergeser;
    (2) dua sel angka ditulis sebagai teks (kolom uang pakai
    "Rp...", sisanya ribuan titik); (3) dua label diberi spasi
    liar di ujung; (4) satu sel error di sel jawaban kosong.
    Semua cacat bisa dibersihkan pemain dari isi file itu
    sendiri; cacat yang tertinggal dihukum cek yang sudah ada
    (data_diubah, no_errors, nilai jawaban) — tidak ada cek baru.
    Bila suatu cacat tidak bisa diterapkan (tidak ada sel yang
    cocok), cacat itu dilewati saja, tidak pernah galat.
    """
    ws = wb[NAMA_SHEET]
    rng = buat_rng_dari_seed(seed + "|rusak")
    akhir = _baris_data(ws)
    if akhir < 2:
        return wb
    # (1) Baris ganda: gandakan satu baris data, sisipkan
    # sesudah aslinya (baris jawaban di bawah ikut bergeser).
    sumber = 2 + int(rng() * (akhir - 1))
    ws.insert_rows(sumber + 1)
    for kolom in range(1, ws.max_column + 1):
        ws.cell(row=sumber + 1, column=kolom, value=ws.cell(row=sumber, column=kolom).value)
    akhir += 1
    # (4) Sel error di sel jawaban kosong pertama (cek "value"
    # pertama yang sasarannya masih kosong sesudah sisipan).
    # Bila aturan tidak bisa dibaca, cacat ini dilewati saja.
    try:
        aturan = muat_aturan(tugas_id, tier)
        for cek in aturan.get("checks") or []:
            if cek.get("type") != "value":
                continue
            sasaran = alamat_sasaran(cek)
            if not sasaran:
                continue
            kolom, baris = sasaran[0]["kolom"], sasaran[0]["baris"] + 1
            sel = ws.cell(row=baris, column=kolom + 1)
            if sel.value is None:
                sel.value = _SEL_ERROR
            break
    except Exception:
        pass
    # (2) Angka bertipe teks: dua sel angka bulat di baris data.
    angka = []
    for baris in range(2, akhir + 1):
        for kolom in range(2, ws.max_column + 1):
            nilai = ws.cell(row=baris, column=kolom).value
            if isinstance(nilai, int) and not isinstance(nilai, bool):
                angka.append((baris, kolom))
    for i in range(len(angka) - 1, 0, -1):
        j = int(rng() * (i + 1))
        angka[i], angka[j] = angka[j], angka[i]
    for baris, kolom in angka[:2]:
        nilai = ws.cell(row=baris, column=kolom).value
        tajuk = ws.cell(row=1, column=kolom).value
        uang = isinstance(tajuk, str) and any(k in tajuk.lower() for k in _HEADER_UANG)
        teks = _format_ribuan(nilai)
        ws.cell(row=baris, column=kolom, value=("Rp" + teks) if uang else teks)
    # (3) Spasi liar: dua label baris data diberi spasi ujung.
    label = []
    for baris in range(2, akhir + 1):
        nilai = ws.cell(row=baris, column=1).value
        if isinstance(nilai, str) and nilai:
            label.append(baris)
    for i in range(len(label) - 1, 0, -1):
        j = int(rng() * (i + 1))
        label[i], label[j] = label[j], label[i]
    for baris in label[:2]:
        sel = ws.cell(row=baris, column=1)
        sel.value = sel.value + " "
    return wb


def buat_template_rusak(tugas_id, seed, tier=1):
    """Workbook template dengan cacat 8.11 (lihat _rusakkan)."""
    wb = buat_template(tugas_id, seed, tier)
    return _rusakkan(wb, tugas_id, seed, tier)


def template_ke_bytes_rusak(tugas_id, seed, tier=1):
    """Template rusak .xlsx sebagai bytes (siap diunduh)."""
    wb = buat_template_rusak(tugas_id, seed, tier)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def nama_file_template(tugas_id):
    """Nama file template untuk jenis tugas (dari registri)."""
    return ambil_jenis(tugas_id)["nama_file_template"]
