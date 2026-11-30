#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-12 Office Quest (xlsx)."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "tantangan-mudah-m-12-office-quest.xlsx")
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
wb.properties.title = "Tantangan Mudah M-12 Office Quest"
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
c = ws["A1"]; c.value = "M-12 — Hari Terlaris Minggu Ini"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-12"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Rina"),
    ("Jenis", "Rekap & Laporan"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Satu rumus plus satu jawaban teks."),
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
c = ws.cell(row=r, column=1, value="Rina penasaran hari apa penjualan tertinggi minggu ini, untuk dilaporkan ke Pak Bima.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cData Penjualan\u201d. Di sana ada penjualan 7 hari, Senin sampai Minggu.",
    "2.  Di blok \u201cRekap\u201d di bawah tabel, isi sel kuning \u201cPenjualan Tertinggi\u201d dengan rumus MAX dari kolom Penjualan \u2014 contoh: =MAX(B5:B11).",
    "3.  Isi sel kuning \u201cHari Terlaris\u201d dengan MENGETIK nama hari yang penjualannya tertinggi (teks, bukan rumus) \u2014 harus sama persis dengan nama hari di tabel.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok Rekap \u2014 Penjualan Tertinggi harus sama dengan nilai terbesar di kolom Penjualan, dan Hari Terlaris harus nama hari dari baris nilai tersebut. Satu jawaban salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Penjualan ----------
ds = wb.create_sheet("Data Penjualan")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [20, 24]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:B1")
c = ds["A1"]; c.value = "Data Penjualan — Minggu Ini"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:B2")
c = ds["A2"]; c.value = "M-12  •  Hari Terlaris Minggu Ini  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:B3")
c = ds["A3"]; c.value = "Cari penjualan terbesar minggu ini dengan MAX, lalu tulis nama harinya di blok Rekap."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Hari", "Penjualan (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# Nilai tertinggi UNIK: Jumat 2.950.000 (tidak ada hari lain yang menyamai).
rows = [
    ("Senin", 1250000),
    ("Selasa", 2480000),
    ("Rabu", 975000),
    ("Kamis", 1860000),
    ("Jumat", 2950000),
    ("Sabtu", 2310000),
    ("Minggu", 1420000),
]
first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate(row, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        if col > 1:
            c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# Blok Rekap: satu baris kosong pemisah (baris 12), lalu heading + 2 sel jawaban kuning.
ds.merge_cells("A13:B13")
c = ds["A13"]; c.value = "Rekap"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[13].height = 20
for rr, label in ((14, "Penjualan Tertinggi"), (15, "Hari Terlaris")):
    a = ds.cell(row=rr, column=1, value=label); a.font = label_font
    a.fill = PatternFill("solid", fgColor=CREAM2); a.border = border; a.alignment = Alignment(vertical="center")
    # Sel jawaban: kosong, kuning — diisi pemain (MAX untuk nilai, ketik nama hari untuk harinya).
    b = ds.cell(row=rr, column=2, value=None); b.fill = PatternFill("solid", fgColor=YELLOW); b.border = border
    if rr == 14:
        b.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:B{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True
tertinggi = max(v for _, v in rows)
hari = [h for h, v in rows if v == tertinggi][0]
print(f"Rows: {len(rows)} hari, baris {first}..{last}; Penjualan tertinggi: {tertinggi} ({hari})")
wb.save(OUT)
print("Saved:", OUT)
