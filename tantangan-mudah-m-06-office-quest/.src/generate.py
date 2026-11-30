#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-06 Office Quest (xlsx)."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "tantangan-mudah-m-06-office-quest.xlsx")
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
wb.properties.title = "Tantangan Mudah M-06 Office Quest"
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
c = ws["A1"]; c.value = "M-06 — Rata-Rata Nilai Magang"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-06"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Absensi & HR / Penilaian"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Satu rumus dasar; sejalan dengan tugas Penilaian Magang di game."),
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
c = ws.cell(row=r, column=1, value="Tiga nilai peserta magang sudah masuk. Bu Olla minta rata-ratanya untuk bahan penilaian.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cData Nilai\u201d. Di sana ada nilai 3 tugas untuk 12 peserta magang, plus kolom \u201cRata-Rata\u201d yang masih kosong.",
    "2.  Di kolom \u201cRata-Rata\u201d (sel kuning), isi tiap baris dengan rumus AVERAGE dari ketiga nilainya \u2014 contoh untuk baris 5: =AVERAGE(B5:D5). Salin rumusnya ke baris-baris lain (Excel menyesuaikan nomor barisnya).",
    "3.  Jangan mengetik angka manual: angka ketikan tidak membuktikan rumusnya, dan bila datanya berubah angkanya tidak ikut berubah.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Rata-Rata \u2014 tiap baris harus sama dengan rata-rata ketiga nilainya, dan ditulis sebagai rumus AVERAGE (bukan angka ketikan). Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Nilai ----------
ds = wb.create_sheet("Data Nilai")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [34, 14, 14, 14, 16]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "Data Nilai — Peserta Magang"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "M-06  •  Rata-Rata Nilai Magang  •  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Isi kolom \u201cRata-Rata\u201d (kuning) dengan rumus AVERAGE dari ketiga nilai di baris itu. Jangan mengetik angka manual."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Nilai 1", "Nilai 2", "Nilai 3", "Rata-Rata"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# Urutan baris acak (bukan A-Z). Tiap jumlah ketiga nilai habis dibagi 3,
# jadi rata-rata harapan selalu bilangan bulat (68..96, semua berbeda).
rows = [
    ("Dewi Anggraini", 80, 85, 90),
    ("Bambang Sutrisno", 70, 75, 80),
    ("Sinta Maharani", 90, 92, 94),
    ("Rizal Ramadhan", 65, 70, 75),
    ("Lina Marlina", 88, 90, 92),
    ("Yoga Pratama", 78, 80, 82),
    ("Fitri Handayani", 93, 94, 95),
    ("Eko Prasetyo", 65, 68, 71),
    ("Gita Permata", 85, 88, 91),
    ("Hendra Saputra", 75, 78, 81),
    ("Kartika Sari", 80, 83, 86),
    ("Putri Ayu Lestari", 95, 96, 97),
]
first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate(row, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
    # Kolom Rata-Rata: kosong, kuning — diisi pemain dengan AVERAGE.
    c = ds.cell(row=rr, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:E{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True
harapan = [sum(row[1:]) // 3 for row in rows]
print(f"Rows: {len(rows)} peserta, baris {first}..{last}; Rata-Rata harapan: {harapan}")
wb.save(OUT)
print("Saved:", OUT)
