#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-08 Office Quest (xlsx).

Rekonsiliasi pajak: PPN Keluaran vs penjualan (kena PPN / tidak kena PPN /
ekspor 0%), PPN Masukan yang bisa dan tidak bisa dikreditkan, PPN kurang
bayar dan selisih kurang setor, lalu ekualisasi koreksi fiskal positif dan
negatif sampai laba fiskal terbukti (selisih 0).
"""
import json
import math
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-08-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

GREEN = "2E5A3D"; GREEN_DARK = "1F4030"; CREAM = "FFF8E7"; CREAM2 = "FDF0D5"
GOLD = "C9A227"; YELLOW = "FFF3B0"; GREY = "666666"; WHITE = "FFFFFF"; BLACK = "222222"
thin = Side(style="thin", color="D9C9A3")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
title_font = Font(name="Calibri", size=16, bold=True, color=WHITE)
sub_font = Font(name="Calibri", size=10, color=WHITE)
head_font = Font(name="Calibri", size=11, bold=True, color=WHITE)
label_font = Font(name="Calibri", size=11, bold=True, color=GREEN_DARK)
body_font = Font(name="Calibri", size=11, color=BLACK)
small_font = Font(name="Calibri", size=10, color=GREY)
section_font = Font(name="Calibri", size=12, bold=True, color=GREEN)
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

# ---------- Data (semua dalam rupiah; kelipatan 1.000.000) ----------
# Penjualan 2026 per kelompok (TERISI di sheet Data Penjualan & Biaya).
PENJUALAN_KENA_PPN = 2400000000
PENJUALAN_TIDAK_KENA_PPN = 600000000
EKSPOR = 400000000
TOTAL_LAPORAN = 3400000000
# PPN Masukan dan setoran (TERISI).
PPN_MASUKAN_KREDIT = 154000000
PPN_MASUKAN_TIDAK_KREDIT = 22000000
PPN_SUDAH_DISETOR = 100000000
# Laba (TERISI).
LABA_KOMERSIAL = 800000000
# Daftar biaya untuk ekualisasi: (nama, jumlah komersial, aturan).
# Penyusutan punya dua baris: komersial dan fiskal.
BIAYA = [
    ("Biaya Entertainment", 60000000, "Hanya 50% boleh dibiayakan — koreksi positif 50%"),
    ("Sumbangan", 40000000, "Tidak boleh dibiayakan — koreksi positif 100%"),
    ("Denda Pajak", 25000000, "Tidak boleh dibiayakan — koreksi positif 100%"),
    ("Penyusutan Komersial", 120000000, "Fiskal memakai masa manfaat berbeda (lihat baris berikut)"),
    ("Penyusutan Fiskal", 150000000, "Selisih fiskal − komersial — koreksi negatif"),
    ("Dividen dari Anak Perusahaan", 50000000, "Bukan objek pajak — koreksi negatif 100%"),
    ("Gaji Karyawan", 500000000, "Boleh dibiayakan penuh — koreksi 0 (jangan dikoreksi)"),
]

# ---------- Hitungan harapan (satu sumber kebenaran) ----------
ppn_keluaran = Fraction(PENJUALAN_KENA_PPN) * Fraction(11, 100)
total_penjualan = (PENJUALAN_KENA_PPN + PENJUALAN_TIDAK_KENA_PPN + EKSPOR)
selisih_penjualan = total_penjualan - TOTAL_LAPORAN
ppn_kurang_bayar = ppn_keluaran - PPN_MASUKAN_KREDIT
selisih_kurang_setor = ppn_kurang_bayar - PPN_SUDAH_DISETOR

koreksi = {
    "Biaya Entertainment": Fraction(BIAYA[0][1]) * Fraction(1, 2),
    "Sumbangan": Fraction(BIAYA[1][1]),
    "Denda Pajak": Fraction(BIAYA[2][1]),
    "Gaji Karyawan": Fraction(0),
    "Penyusutan": -(Fraction(BIAYA[4][1]) - Fraction(BIAYA[3][1])),
    "Dividen dari Anak Perusahaan": -Fraction(BIAYA[5][1]),
}
total_positif = (koreksi["Biaya Entertainment"] + koreksi["Sumbangan"]
                 + koreksi["Denda Pajak"] + koreksi["Gaji Karyawan"])
total_negatif = koreksi["Penyusutan"] + koreksi["Dividen dari Anak Perusahaan"]
laba_fiskal = Fraction(LABA_KOMERSIAL) + total_positif + total_negatif
LABA_FISKAL_SPT = int(laba_fiskal)
selisih_fiskal = laba_fiskal - LABA_FISKAL_SPT

# Asersi rancangan (gagal keras bila angka melanggar syarat).
assert ppn_keluaran == 264000000, ppn_keluaran
assert ppn_keluaran % 1000000 == 0
assert selisih_penjualan == 0
assert ppn_kurang_bayar == 110000000
assert ppn_kurang_bayar > 0 and ppn_kurang_bayar > PPN_SUDAH_DISETOR
assert selisih_kurang_setor == 10000000 and selisih_kurang_setor > 0
assert all(v % 1000000 == 0 for v in [PENJUALAN_KENA_PPN, PENJUALAN_TIDAK_KENA_PPN,
                                       EKSPOR, TOTAL_LAPORAN, PPN_MASUKAN_KREDIT,
                                       PPN_MASUKAN_TIDAK_KREDIT, PPN_SUDAH_DISETOR,
                                       LABA_KOMERSIAL] + [b[1] for b in BIAYA])
assert total_positif == 95000000 and total_positif != 0
assert total_negatif == -80000000 and total_negatif != 0
assert laba_fiskal == 815000000 and laba_fiskal > 0
assert selisih_fiskal == 0
assert all(v % 1000000 == 0 for v in list(koreksi.values())
           + [total_positif, total_negatif, laba_fiskal])

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-08 Office Quest"
wb.properties.creator = "Office Quest"

# ---------- Sheet 1: Instruksi ----------
ws = wb.active
ws.title = "Instruksi"
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.orientation = "portrait"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
ws.print_title_rows = "1:2"
for col, w in zip("ABCDEF", [22, 22, 22, 22, 22, 22]):
    ws.column_dimensions[col].width = w

ws.merge_cells("A1:F1")
c = ws["A1"]; c.value = "X-08 — Rekonsiliasi Pajak: PPN dan Ekualisasi Fiskal"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-08"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Studi Kasus — Perpajakan"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 85"),
    ("Perkiraan", "Daftar biaya mana yang dikoreksi ditulis di brief; yang diuji penyusunan rekonsiliasinya sampai balance."),
]
r = 4
for label, val in info:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    a = ws.cell(row=r, column=1, value=label); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    b = ws.cell(row=r, column=3, value=val); b.font = body_font; b.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 18
    r += 1

r += 1
cerita = ("Menjelang pemeriksaan pajak, perusahaan harus membuktikan dua hal: PPN yang "
          "dilaporkan cocok dengan penjualan di laporan keuangan, dan selisih antara laba "
          "komersial dan laba fiskal bisa dijelaskan satu per satu. Pak Bima minta kedua "
          "rekonsiliasi itu disusun sampai balance — tidak boleh ada selisih yang tidak "
          "bisa dijelaskan.")
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Cerita"); c.font = section_font; r += 1
tinggi_cerita = max(32, math.ceil(len(cerita) / 125) * 15 + 4)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita); c.font = body_font; c.alignment = wrap
ws.row_dimensions[r].height = math.ceil(tinggi_cerita / 2)
ws.row_dimensions[r + 1].height = math.ceil(tinggi_cerita / 2)
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = section_font; r += 1
steps = [
    "1.  Buka sheet \u201cData Penjualan & Biaya\u201d. Di sana sudah terisi penjualan 2026 per kelompok, PPN Masukan, setoran menurut SPT, laba komersial dan laba fiskal menurut SPT, serta daftar biaya untuk ekualisasi lengkap dengan aturan perlakuan fiskalnya.",
    "2.  Isi PPN Keluaran = 11% × Penjualan Kena PPN \u2014 contoh: =11%*B7. Penjualan Tidak Kena PPN dan Ekspor 0% TIDAK kena PPN, jadi jangan dihitung.",
    "3.  Isi Total Penjualan = Kena PPN + Tidak Kena PPN + Ekspor \u2014 contoh: =B7+B9+B10 \u2014 lalu Selisih Penjualan = Total Penjualan \u2212 Total menurut Laporan Keuangan \u2014 contoh: =B11-B12. Selisihnya HARUS 0; bila tidak 0, ada penjualan yang belum masuk salah satu kelompok.",
    "4.  Isi PPN Kurang Bayar = PPN Keluaran \u2212 PPN Masukan Bisa Dikreditkan \u2014 contoh: =B8-B14. PERHATIAN: PPN Masukan Tidak Bisa Dikreditkan TIDAK mengurangi \u2014 itu jebakannya. Lalu isi Selisih Kurang Setor = PPN Kurang Bayar \u2212 PPN Sudah Disetor \u2014 contoh: =B16-B17. Angka positif ini yang masih harus dibayar.",
    "5.  Isi Koreksi Fiskal Positif dari daftar biaya: Entertainment = 50% × biaya \u2014 contoh: =50%*'Data Penjualan & Biaya'!B25; Sumbangan = 100% \u2014 contoh: ='Data Penjualan & Biaya'!B26; Denda Pajak = 100% \u2014 contoh: ='Data Penjualan & Biaya'!B27; Gaji Karyawan = 0 (boleh dibiayakan penuh \u2014 jangan dikoreksi). Lalu isi Total Koreksi Fiskal Positif \u2014 contoh: =SUM(B24:B27).",
    "6.  Isi Koreksi Fiskal Negatif: Penyusutan = \u2212(Fiskal \u2212 Komersial) \u2014 contoh: =-('Data Penjualan & Biaya'!B29-'Data Penjualan & Biaya'!B28); Dividen = \u2212100% \u2014 contoh: =-'Data Penjualan & Biaya'!B30. Tulis keduanya sebagai angka NEGATIF. Lalu isi Total Koreksi Fiskal Negatif \u2014 contoh: =SUM(B30:B31).",
    "7.  Isi Laba Fiskal = Laba Komersial + Total Koreksi Positif + Total Koreksi Negatif \u2014 contoh: =B22+B28+B32 \u2014 lalu Selisih = Laba Fiskal \u2212 Laba Fiskal menurut SPT \u2014 contoh: =B33-B34. Selisihnya HARUS 0. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 85 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, math.ceil(len(s) / 125) * 15 + 4); r += 1
r += 1
catatan = ("Catatan penilaian: yang diperiksa adalah semua sel kuning di sheet Rekonsiliasi: "
           "PPN Keluaran, Total Penjualan, Selisih Penjualan, PPN Kurang Bayar, Selisih Kurang "
           "Setor, tiap koreksi fiskal, kedua total koreksi, Laba Fiskal, dan Selisih. Kedua "
           "selisih rekonsiliasi harus 0; Selisih Kurang Setor harus positif. Satu sel salah "
           "mengurangi skor; syarat lulus skor ≥ 85.")
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan); c.font = small_font; c.alignment = wrap
tinggi_catatan = max(32, math.ceil(len(catatan) / 125) * 15 + 4)
ws.row_dimensions[r].height = math.ceil(tinggi_catatan / 2)
ws.row_dimensions[r + 1].height = math.ceil(tinggi_catatan / 2)

# ---------- Helper sheet data ----------
def judul_sheet(ws_, ncols, judul, subjudul, catatan):
    huruf = get_column_letter(ncols)
    ws_.merge_cells(f"A1:{huruf}1")
    c = ws_["A1"]; c.value = judul; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    ws_.row_dimensions[1].height = 30
    ws_.merge_cells(f"A2:{huruf}2")
    c = ws_["A2"]; c.value = subjudul; c.font = sub_font
    c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws_.row_dimensions[2].height = 18
    ws_.merge_cells(f"A3:{huruf}3")
    c = ws_["A3"]; c.value = catatan
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
    ws_.row_dimensions[3].height = 28

def judul_blok(ws_, row, teks, ncols=3):
    ws_.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws_.cell(row=row, column=1, value=teks); c.font = section_font
    ws_.row_dimensions[row].height = 20

def header_tabel(ws_, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws_.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws_.row_dimensions[row].height = 22

def baris_data(ws_, row, label, nilai, ket, genap, tebal=False):
    fill = PatternFill("solid", fgColor=CREAM) if genap else PatternFill("solid", fgColor=WHITE)
    f = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    c = ws_.cell(row=row, column=1, value=label); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    c = ws_.cell(row=row, column=2, value=nilai); c.font = f; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    c = ws_.cell(row=row, column=3, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws_.row_dimensions[row].height = 28 if len(ket) > 55 else 16

def baris_rekon(ws_, row, label, nilai, ket, genap, tebal=False):
    """Baris sheet Rekonsiliasi. nilai=None berarti sel jawaban (kuning, kosong)."""
    fill = PatternFill("solid", fgColor=CREAM) if genap else PatternFill("solid", fgColor=WHITE)
    f = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    c = ws_.cell(row=row, column=1, value=label); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    c = ws_.cell(row=row, column=2, value=nilai)
    c.fill = PatternFill("solid", fgColor=YELLOW) if nilai is None else fill
    c.border = border
    c.number_format = "#,##0"
    c.font = f; c.alignment = Alignment(vertical="center", horizontal="right")
    c = ws_.cell(row=row, column=3, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws_.row_dimensions[row].height = 28 if len(ket) > 40 else 16

# ---------- Sheet 2: Data Penjualan & Biaya ----------
dt = wb.create_sheet("Data Penjualan & Biaya")
dt.sheet_properties.pageSetUpPr.fitToPage = True
dt.page_setup.orientation = "portrait"; dt.page_setup.paperSize = dt.PAPERSIZE_A4
dt.page_setup.fitToWidth = 1; dt.page_setup.fitToHeight = 0
dt.print_title_rows = "1:3"
for i, w in enumerate([40, 22, 46], 1):
    dt.column_dimensions[get_column_letter(i)].width = w
judul_sheet(dt, 3, "Data Penjualan & Biaya — Tahun 2026",
            "X-08  •  Rekonsiliasi Pajak: PPN dan Ekualisasi Fiskal  •  Pemberi: Pak Bima",
            "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk menghitung sheet “Rekonsiliasi”.")

judul_blok(dt, 5, "Penjualan 2026 (Rp)")
header_tabel(dt, 6, ["Item", "Nilai (Rp)", "Keterangan"])
baris_data(dt, 7, "Penjualan Kena PPN", PENJUALAN_KENA_PPN, "DPP PPN 11%", True)
baris_data(dt, 8, "Penjualan Tidak Kena PPN", PENJUALAN_TIDAK_KENA_PPN, "Tidak kena PPN", False)
baris_data(dt, 9, "Ekspor (Tarif 0%)", EKSPOR, "Tarif 0% — PPN Keluaran 0", True)
baris_data(dt, 10, "Total Penjualan menurut Laporan Keuangan", TOTAL_LAPORAN,
           "Jumlah ketiga kelompok di atas", False, tebal=True)

judul_blok(dt, 12, "PPN Masukan & Setoran (Rp)")
header_tabel(dt, 13, ["Item", "Nilai (Rp)", "Keterangan"])
baris_data(dt, 14, "PPN Masukan Bisa Dikreditkan", PPN_MASUKAN_KREDIT,
           "Dapat mengurangi PPN Keluaran", True)
baris_data(dt, 15, "PPN Masukan Tidak Bisa Dikreditkan", PPN_MASUKAN_TIDAK_KREDIT,
           "Dipakai untuk kegiatan tidak kena PPN — TIDAK mengurangi PPN Keluaran", False)
baris_data(dt, 16, "PPN Sudah Disetor menurut SPT", PPN_SUDAH_DISETOR,
           "Setoran yang sudah dibayar menurut SPT", True)

judul_blok(dt, 18, "Laba (Rp)")
header_tabel(dt, 19, ["Item", "Nilai (Rp)", "Keterangan"])
baris_data(dt, 20, "Laba Komersial", LABA_KOMERSIAL, "Laba menurut laporan keuangan", True)
baris_data(dt, 21, "Laba Fiskal menurut SPT", LABA_FISKAL_SPT,
           "Laba fiskal yang dilaporkan di SPT", False)

judul_blok(dt, 23, "Daftar Biaya — Ekualisasi Fiskal")
header_tabel(dt, 24, ["Biaya", "Jumlah Komersial (Rp)", "Perlakuan Fiskal (aturan)"])
for j, (nama, jumlah, aturan) in enumerate(BIAYA):
    baris_data(dt, 25 + j, nama, jumlah, aturan, j % 2 == 0)
dt.freeze_panes = "A4"

# ---------- Sheet 3: Rekonsiliasi ----------
rk = wb.create_sheet("Rekonsiliasi")
rk.sheet_properties.pageSetUpPr.fitToPage = True
rk.page_setup.orientation = "portrait"; rk.page_setup.paperSize = rk.PAPERSIZE_A4
rk.page_setup.fitToWidth = 1; rk.page_setup.fitToHeight = 0
rk.print_title_rows = "1:3"
for i, w in enumerate([44, 22, 40], 1):
    rk.column_dimensions[get_column_letter(i)].width = w
judul_sheet(rk, 3, "Rekonsiliasi — PPN dan Ekualisasi Fiskal",
            "X-08  •  Rekonsiliasi Pajak: PPN dan Ekualisasi Fiskal  •  Pemberi: Pak Bima",
            "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Kedua selisih rekonsiliasi harus 0.")

judul_blok(rk, 5, "Blok 1 — Rekonsiliasi PPN")
header_tabel(rk, 6, ["Uraian", "Nilai (Rp)", "Keterangan"])
baris_rekon(rk, 7, "Penjualan Kena PPN", PENJUALAN_KENA_PPN, "DPP PPN 11%", True)
baris_rekon(rk, 8, "PPN Keluaran", None, "11% × Penjualan Kena PPN", False)
baris_rekon(rk, 9, "Penjualan Tidak Kena PPN", PENJUALAN_TIDAK_KENA_PPN, "Tidak kena PPN", True)
baris_rekon(rk, 10, "Ekspor (Tarif 0%)", EKSPOR, "Tarif 0%", False)
baris_rekon(rk, 11, "Total Penjualan", None, "Kena PPN + Tidak Kena PPN + Ekspor", True)
baris_rekon(rk, 12, "Total Penjualan menurut Laporan Keuangan", TOTAL_LAPORAN, "Menurut laporan keuangan", False)
baris_rekon(rk, 13, "Selisih Penjualan", None, "HARUS 0", True, tebal=True)
baris_rekon(rk, 14, "PPN Masukan Bisa Dikreditkan", PPN_MASUKAN_KREDIT,
            "Mengurangi PPN Keluaran", False)
baris_rekon(rk, 15, "PPN Masukan Tidak Bisa Dikreditkan", PPN_MASUKAN_TIDAK_KREDIT,
            "TIDAK mengurangi PPN Keluaran", True)
baris_rekon(rk, 16, "PPN Kurang Bayar", None, "PPN Keluaran − PPN Masukan Bisa Dikreditkan", False, tebal=True)
baris_rekon(rk, 17, "PPN Sudah Disetor menurut SPT", PPN_SUDAH_DISETOR, "Menurut SPT", True)
baris_rekon(rk, 18, "Selisih Kurang Setor", None, "Masih harus dibayar", False, tebal=True)

judul_blok(rk, 20, "Blok 2 — Ekualisasi Fiskal")
header_tabel(rk, 21, ["Uraian", "Nilai (Rp)", "Keterangan"])
baris_rekon(rk, 22, "Laba Komersial", LABA_KOMERSIAL, "Menurut laporan keuangan", True)
judul_blok(rk, 23, "Koreksi Fiskal Positif")
baris_rekon(rk, 24, "Biaya Entertainment", None, "50% × biaya", False)
baris_rekon(rk, 25, "Sumbangan", None, "100% × sumbangan", True)
baris_rekon(rk, 26, "Denda Pajak", None, "100% × denda", False)
baris_rekon(rk, 27, "Gaji Karyawan", None, "Boleh dibiayakan penuh — 0", True)
baris_rekon(rk, 28, "Total Koreksi Fiskal Positif", None, "Jumlah koreksi positif", False, tebal=True)
judul_blok(rk, 29, "Koreksi Fiskal Negatif")
baris_rekon(rk, 30, "Penyusutan", None, "−(Fiskal − Komersial)", True)
baris_rekon(rk, 31, "Dividen dari Anak Perusahaan", None, "−100% × dividen", False)
baris_rekon(rk, 32, "Total Koreksi Fiskal Negatif", None, "Jumlah koreksi negatif (negatif)", True, tebal=True)
baris_rekon(rk, 33, "Laba Fiskal", None, "Laba Komersial + Total Positif + Total Negatif", False, tebal=True)
baris_rekon(rk, 34, "Laba Fiskal menurut SPT", LABA_FISKAL_SPT, "Menurut SPT", True)
baris_rekon(rk, 35, "Selisih", None, "HARUS 0", False, tebal=True)
rk.freeze_panes = "A7"

# ---------- meta.json ----------
meta = {
    "fiskal_harapan": {
        "koreksi": {
            "biaya_entertainment": int(koreksi["Biaya Entertainment"]),
            "denda_pajak": int(koreksi["Denda Pajak"]),
            "dividen": int(koreksi["Dividen dari Anak Perusahaan"]),
            "gaji_karyawan": int(koreksi["Gaji Karyawan"]),
            "penyusutan": int(koreksi["Penyusutan"]),
            "sumbangan": int(koreksi["Sumbangan"]),
        },
        "laba_fiskal": int(laba_fiskal),
        "laba_fiskal_spt": LABA_FISKAL_SPT,
        "laba_komersial": LABA_KOMERSIAL,
        "selisih": int(selisih_fiskal),
        "total_koreksi_negatif": int(total_negatif),
        "total_koreksi_positif": int(total_positif),
    },
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-08",
    "ppn_harapan": {
        "ekspor": EKSPOR,
        "penjualan_kena_ppn": PENJUALAN_KENA_PPN,
        "penjualan_tidak_kena_ppn": PENJUALAN_TIDAK_KENA_PPN,
        "ppn_keluaran": int(ppn_keluaran),
        "ppn_kurang_bayar": int(ppn_kurang_bayar),
        "ppn_masukan_kredit": PPN_MASUKAN_KREDIT,
        "ppn_masukan_tidak_kredit": PPN_MASUKAN_TIDAK_KREDIT,
        "ppn_sudah_disetor": PPN_SUDAH_DISETOR,
        "selisih_kurang_setor": int(selisih_kurang_setor),
        "selisih_penjualan": int(selisih_penjualan),
        "total_penjualan": int(total_penjualan),
        "total_penjualan_laporan": TOTAL_LAPORAN,
    },
    "sheets": ["Instruksi", "Data Penjualan & Biaya", "Rekonsiliasi"],
    "skor_minimum": 85,
    "slug": "tantangan-ekstra-sulit-x-08-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-08",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-08 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
print("PPN Keluaran =", int(ppn_keluaran), "| PPN Kurang Bayar =", int(ppn_kurang_bayar),
      "| Selisih Kurang Setor =", int(selisih_kurang_setor),
      "| Laba Fiskal =", int(laba_fiskal))
