#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-11 Office Quest (xlsx)."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "tantangan-sedang-s-11-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-11 Office Quest"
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
c = ws["A1"]; c.value = "S-11 — Dashboard Mini untuk Pak Bima"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-11"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Dashboard / Rekap & Laporan"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Tantangan penyajian pertama; angka sedikit, kerapian dinilai."),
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
c = ws.cell(row=r, column=1, value="Pak Bima tidak mau membaca tabel panjang. Ia minta satu sheet ringkas: total penjualan, rata-rata harian, hari terbaik, dan satu grafik batang penjualan per hari.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cDashboard\u201d. Di sana ada tabel penjualan 7 hari (Senin\u2013Minggu, 2\u20138 November 2026).",
    "2.  Di blok \u201cRingkasan\u201d (sel kuning), isi \u201cTotal Penjualan\u201d dengan rumus =SUM(B5:B11) dan \u201cRata-rata Harian\u201d dengan rumus =AVERAGE(B5:B11). Tulis \u201cHari Terbaik\u201d dengan nama hari yang penjualannya tertinggi (mis. \u201cJumat\u201d) \u2014 tulis sebagai teks, bukan rumus.",
    "3.  Buat grafik BATANG dari tabel data: pilih sel A4:B11 (Hari + Penjualan), lalu Sisipkan \u2192 Grafik Batang (Insert \u2192 Chart). Letakkan grafik di area berlabel \u201cGrafik\u201d di bawah blok Ringkasan.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali. Grafik harus memakai data 7 hari di tabel ini (bukan angka karangan).",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah ketiga angka ringkasan (Total Penjualan, Rata-rata Harian, Hari Terbaik) dan grafik batang yang datanya sama dengan tabel 7 hari. Satu angka salah atau grafik yang datanya tidak cocok mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Dashboard ----------
ds = wb.create_sheet("Dashboard")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [24, 24]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:B1")
c = ds["A1"]; c.value = "Dashboard Penjualan — Minggu 2–8 November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:B2")
c = ds["A2"]; c.value = "S-11  •  Dashboard Mini untuk Pak Bima  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:B3")
c = ds["A3"]; c.value = "Isi blok \u201cRingkasan\u201d di bawah dengan rumus SUM dan AVERAGE, tulis Hari Terbaik, lalu buat grafik batang dari tabel ini."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Hari", "Penjualan (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# Total 13.230.000 (habis dibagi 7 -> rata-rata 1.890.000, bulat);
# tertinggi Jumat 2.950.000 (unik).
rows = [
    ("Senin", 1250000),
    ("Selasa", 2480000),
    ("Rabu", 980000),
    ("Kamis", 1860000),
    ("Jumat", 2950000),
    ("Sabtu", 2310000),
    ("Minggu", 1400000),
]
first, last = 5, 4 + len(rows)
for idx, (hari, nilai) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=hari); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ds.cell(row=rr, column=2, value=nilai); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(horizontal="right", vertical="center"); c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:B{last}"

# ---------- Blok Ringkasan ----------
# Baris 12 kosong pemisah.
c = ds["A13"]; c.value = "Ringkasan — Minggu Ini"
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[13].height = 20
rekap = [
    (14, "Total Penjualan"),
    (15, "Rata-rata Harian"),
    (16, "Hari Terbaik"),
]
for rr, label in rekap:
    c = ds.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
    # Sel jawaban: kosong, kuning — diisi pemain (SUM / AVERAGE / teks nama hari).
    c = ds.cell(row=rr, column=2, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0" if rr < 16 else "General"
    ds.row_dimensions[rr].height = 18

# ---------- Area grafik (kosong — pemain yang menyisipkan grafik batang) ----------
# Baris 17 kosong pemisah.
ds.merge_cells("A18:B18")
c = ds["A18"]; c.value = "Grafik: buat grafik batang Penjualan per Hari di sini"
c.font = Font(name="Calibri", size=11, bold=True, color=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[18].height = 20
for rr in range(19, 29):
    for col in (1, 2):
        c = ds.cell(row=rr, column=col); c.border = border
    ds.row_dimensions[rr].height = 16

ds.sheet_properties.pageSetUpPr.fitToPage = True
total = sum(v for _, v in rows)
print(f"Rows: {len(rows)} hari, baris {first}..{last}; Total: {total}; Rata-rata: {total // 7}; Hari Terbaik: {max(rows, key=lambda t: t[1])[0]}")
wb.save(OUT)
print("Saved:", OUT)
