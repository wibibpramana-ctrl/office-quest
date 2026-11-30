#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-10 Office Quest (xlsx)."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "tantangan-mudah-m-10-office-quest.xlsx")
OUT = os.path.abspath(OUT)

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
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

SALDO_AWAL = 500000

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-10 Office Quest"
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
c = ws["A1"]; c.value = "M-10 — Saldo Kas Kecil di Akhir Hari"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-10"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Keuangan & Anggaran"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Dua SUM dan satu pengurangan."),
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
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Cerita"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Kas kecil kantor dipakai dan diisi beberapa kali hari ini. Pak Bima minta saldo akhirnya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cKas Kecil\u201d. Di atas tabel ada Saldo Awal Rp500.000; tabel berisi 15 transaksi \u2014 tiap baris hanya mengisi Masuk ATAU Keluar, yang satunya dibiarkan kosong.",
    "2.  Di blok \u201cRekap\u201d di bawah tabel, isi sel kuning \u201cTotal Masuk\u201d dengan rumus =SUM(C7:C21) \u2014 jumlah semua pemasukan. Tulis rumusnya, jangan mengetik angka manual.",
    "3.  Isi sel kuning \u201cTotal Keluar\u201d dengan rumus =SUM(D7:D21) \u2014 jumlah semua pengeluaran.",
    "4.  Isi sel kuning \u201cSaldo Akhir\u201d dengan rumus =C4+C23-C24 \u2014 Saldo Awal ditambah Total Masuk dikurangi Total Keluar. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah tiga sel Rekap \u2014 Total Masuk harus sama dengan jumlah kolom Masuk, Total Keluar sama dengan jumlah kolom Keluar, dan Saldo Akhir sama dengan Saldo Awal ditambah Total Masuk dikurangi Total Keluar. Satu sel salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Kas Kecil ----------
ds = wb.create_sheet("Kas Kecil")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:3"
widths = [6, 44, 18, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "Kas Kecil — Akhir Hari"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "M-10  •  Saldo Kas Kecil di Akhir Hari  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Tiap baris hanya mengisi Masuk ATAU Keluar. Isi tiga sel kuning di blok Rekap dengan rumus."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

# Saldo Awal (baris 4): nilai tetap.
ds.merge_cells("A4:B4")
c = ds.cell(row=4, column=1, value="Saldo Awal (Rp)"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
ds.cell(row=4, column=2).fill = PatternFill("solid", fgColor=CREAM2)
ds.cell(row=4, column=2).border = border
c = ds.cell(row=4, column=3, value=SALDO_AWAL); c.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="center"); c.border = border
ds.cell(row=4, column=4).border = border
ds.row_dimensions[4].height = 20
ds.row_dimensions[5].height = 8  # baris kosong pemisah

headers = ["No", "Keterangan", "Masuk (Rp)", "Keluar (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=6, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[6].height = 22

# Transaksi (baris 7..21): tiap baris hanya Masuk ATAU Keluar.
# Total Masuk harapan: 1.195.000; Total Keluar harapan: 478.000;
# Saldo Akhir harapan: 500.000 + 1.195.000 - 478.000 = 1.217.000.
rows = [
    ("Isi kas kecil dari Pak Bima", 300000, None),
    ("Beli alat tulis kantor", None, 85000),
    ("Setoran penjualan camilan toko", 150000, None),
    ("Ongkir paket ke klien", None, 25000),
    ("Konsumsi rapat pagi", None, 60000),
    ("Pengembalian dana dari Dito", 75000, None),
    ("Beli kopi dan gula dapur", None, 45000),
    ("Setoran iuran kopi karyawan", 120000, None),
    ("Fotokopi dokumen", None, 20000),
    ("Uang muka dari klien (tunai)", 500000, None),
    ("Beli tisu dan sabun", None, 35000),
    ("Parkir dan bensin kurir", None, 30000),
    ("Penjualan buku bekas kantor", 50000, None),
    ("Cetak kartu nama", None, 150000),
    ("Beli air mineral galon", None, 28000),
]
first, last = 7, 6 + len(rows)
for idx, (ket, masuk, keluar) in enumerate(rows, 1):
    rr = 6 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=idx); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=2, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    for col, v in ((3, masuk), (4, keluar)):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center")
        if v is not None:
            c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

ds.row_dimensions[22].height = 8  # baris kosong pemisah

# Blok Rekap (baris 23..25): tiga sel jawaban kuning, kosong.
rekap = ["Total Masuk", "Total Keluar", "Saldo Akhir"]
for i, label in enumerate(rekap):
    rr = 23 + i
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    c = ds.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
    ds.cell(row=rr, column=2).fill = PatternFill("solid", fgColor=CREAM2)
    ds.cell(row=rr, column=2).border = border
    ds.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
    c = ds.cell(row=rr, column=3, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="center")
    ds.cell(row=rr, column=4).fill = PatternFill("solid", fgColor=YELLOW)
    ds.cell(row=rr, column=4).border = border
    ds.row_dimensions[rr].height = 20

ds.freeze_panes = "A7"
ds.auto_filter.ref = f"A6:D{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True
total_masuk = sum(m for _, m, _ in rows if m is not None)
total_keluar = sum(k for _, _, k in rows if k is not None)
saldo_akhir = SALDO_AWAL + total_masuk - total_keluar
print(f"Rows: {len(rows)} transaksi, baris {first}..{last}; Saldo Awal: {SALDO_AWAL}; Total Masuk: {total_masuk}; Total Keluar: {total_keluar}; Saldo Akhir: {saldo_akhir}")
wb.save(OUT)
print("Saved:", OUT)
