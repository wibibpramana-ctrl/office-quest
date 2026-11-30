#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-17 Office Quest (xlsx)."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "tantangan-mudah-m-17-office-quest.xlsx")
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

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-17 Office Quest"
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
c = ws["A1"]; c.value = "M-17 — Rekap Kopi Mingguan Miko"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-17"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Miko"),
    ("Jenis", "Rekap & Laporan"),
    ("Hadiah", "500 koin (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "SUM dilanjutkan satu perkalian."),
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
c = ws.cell(row=r, column=1, value="Mesin kopi adalah barang terlaris di Toko. Miko ingin tahu berapa cangkir yang terjual selama seminggu dan berapa total uangnya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cPenjualan Kopi\u201d. Di sana ada penjualan kopi 7 hari (Senin\u2013Minggu) dan harga per cangkir Rp5.000 yang sudah tertulis di atas tabel.",
    "2.  Di blok Rekap, isi sel kuning \u201cTotal Cangkir\u201d dengan rumus SUM dari kolom Cangkir Terjual \u2014 contoh: =SUM(B7:B13).",
    "3.  Isi sel kuning \u201cTotal Pendapatan (Rp)\u201d dengan rumus Total Cangkir dikali Harga per Cangkir \u2014 contoh: =B16*B4. Boleh juga mengetik hasil hitungannya; yang dinilai hasil akhirnya.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah Total Cangkir \u2014 harus sama dengan jumlah cangkir 7 hari \u2014 dan Total Pendapatan \u2014 harus sama dengan Total Cangkir dikali Rp5.000.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Penjualan Kopi ----------
ds = wb.create_sheet("Penjualan Kopi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:3"
widths = [26, 20]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:B1")
c = ds["A1"]; c.value = "Penjualan Kopi — Rekap Mingguan Miko"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:B2")
c = ds["A2"]; c.value = "M-17  •  Rekap Kopi Mingguan Miko  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:B3")
c = ds["A3"]; c.value = "Jumlahkan cangkir 7 hari dengan SUM, lalu kalikan dengan harga per cangkir."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

# Harga per cangkir: nilai tetap di atas tabel (baris 4).
c = ds.cell(row=4, column=1, value="Harga per Cangkir (Rp)"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
c = ds.cell(row=4, column=2, value=5000); c.font = body_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
ds.row_dimensions[4].height = 18

headers = ["Hari", "Cangkir Terjual"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=6, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[6].height = 22

# Total cangkir harapan: 45+62+38+71+80+57+29 = 382; pendapatan: 382 x 5000 = 1.910.000.
rows = [
    ("Senin", 45),
    ("Selasa", 62),
    ("Rabu", 38),
    ("Kamis", 71),
    ("Jumat", 80),
    ("Sabtu", 57),
    ("Minggu", 29),
]
first, last = 7, 6 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 6 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate(row, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        if col > 1:
            c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A7"
ds.auto_filter.ref = f"A6:B{last}"

# Blok Rekap di bawah tabel (baris 14 kosong pemisah, heading baris 15).
ds.merge_cells("A15:B15")
c = ds["A15"]; c.value = "Rekap — Total Mingguan"
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[15].height = 20
rekap = [
    (16, "Total Cangkir"),
    (17, "Total Pendapatan (Rp)"),
]
for rr, label in rekap:
    c = ds.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
    # Sel jawaban: kosong, kuning — diisi pemain (SUM, lalu perkalian).
    c = ds.cell(row=rr, column=2, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 18

ds.sheet_properties.pageSetUpPr.fitToPage = True
total_cangkir = sum(cangkir for _, cangkir in rows)
total_pendapatan = total_cangkir * 5000
print(f"Rows: {len(rows)} hari, baris {first}..{last}; Total cangkir: {total_cangkir}; Total pendapatan: {total_pendapatan}")
wb.save(OUT)
print("Saved:", OUT)
