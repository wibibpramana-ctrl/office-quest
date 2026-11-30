#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-19 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-19-office-quest.xlsx")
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
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

ANGGARAN = 300000

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-19 Office Quest"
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
c = ws["A1"]; c.value = "M-19 — Belanja Acara di Bawah Anggaran"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-19"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Dito"),
    ("Jenis", "Keuangan & Anggaran"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Perkalian per baris, lalu SUM."),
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
c = ws.cell(row=r, column=1, value="Ada anggaran Rp300.000 untuk acara kecil kantor. Dito sudah menyusun daftar belanja — hitung totalnya dan pastikan tidak lewat anggaran.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cBelanja Acara\u201d. Di sana ada 10 barang belanja dengan Jumlah dan Harga Satuan; anggaran Rp300.000 tertulis di baris 4.",
    "2.  Di kolom \u201cSubtotal (Rp)\u201d (sel kuning), isi tiap baris dengan Jumlah dikali Harga Satuan \u2014 contoh untuk baris 7: =B7*C7. Salin rumusnya ke baris-baris lain.",
    "3.  Di blok Rekap, isi \u201cTotal Belanja\u201d dengan =SUM(D7:D16) dan \u201cSisa Anggaran\u201d dengan =C4-D19 (anggaran dikurangi total belanja).",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Subtotal (Jumlah dikali Harga Satuan), Total Belanja, dan Sisa Anggaran (anggaran dikurangi total belanja). Total belanja harus di bawah Rp300.000.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Belanja Acara ----------
ds = wb.create_sheet("Belanja Acara")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:6"
widths = [34, 12, 18, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "Belanja Acara — Dito"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "M-19  •  Belanja Acara di Bawah Anggaran  •  Pemberi: Dito"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Isi kolom \u201cSubtotal (Rp)\u201d (kuning) dengan Jumlah dikali Harga Satuan, lalu isi blok Rekap di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

# Baris anggaran (nilai tetap).
ds.merge_cells("A4:B4")
c = ds.cell(row=4, column=1, value="Anggaran (Rp)"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center")
c = ds.cell(row=4, column=3, value=ANGGARAN); c.font = body_font; c.number_format = "#,##0"
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center", horizontal="center")
c.border = border
ds.cell(row=4, column=1).border = border
ds.cell(row=4, column=2).border = border
ds.cell(row=4, column=2).fill = PatternFill("solid", fgColor=CREAM2)
ds.row_dimensions[4].height = 18

headers = ["Barang", "Jumlah", "Harga Satuan (Rp)", "Subtotal (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=6, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[6].height = 22

# Subtotal harapan: 45000, 40000, 24000, 15000, 20000, 25000, 32000, 18000, 18000, 25000.
# Total 262000; sisa anggaran 38000 (di bawah anggaran, sesuai cerita).
rows = [
    ("Kue kering 1 kg", 3, 15000),
    ("Air mineral gelas (1 dus)", 2, 20000),
    ("Kopi bubuk 250 g", 2, 12000),
    ("Gula pasir 1 kg", 1, 15000),
    ("Teh celup (1 kotak)", 2, 10000),
    ("Snack bungkus", 5, 5000),
    ("Piring kertas (1 pak)", 4, 8000),
    ("Gelas plastik (1 pak)", 3, 6000),
    ("Tisu gulung", 2, 9000),
    ("Balon dekorasi (1 pak)", 1, 25000),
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
    # Kolom Subtotal: kosong, kuning — diisi pemain (Jumlah dikali Harga Satuan).
    c = ds.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# Blok Rekap.
ds.merge_cells("A18:D18")
c = ds.cell(row=18, column=1, value="Rekap — Total Belanja dan Sisa Anggaran")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[18].height = 20
for rr, label in ((19, "Total Belanja"), (20, "Sisa Anggaran")):
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    c = ds.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center")
    c.border = border
    ds.cell(row=rr, column=2).fill = PatternFill("solid", fgColor=CREAM2)
    ds.cell(row=rr, column=2).border = border
    ds.cell(row=rr, column=3).fill = PatternFill("solid", fgColor=CREAM2)
    ds.cell(row=rr, column=3).border = border
    c = ds.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW)
    c.border = border; c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 18

ds.freeze_panes = "A7"
ds.auto_filter.ref = f"A6:D{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

subtotal = [jumlah * harga for _, jumlah, harga in rows]
total_belanja = sum(subtotal)
sisa_anggaran = ANGGARAN - total_belanja
meta = {
    "anggaran": ANGGARAN,
    "format": "xlsx",
    "hadiah_koin": 500,
    "kode_tantangan": "M-19",
    "sheets": ["Instruksi", "Belanja Acara"],
    "sisa_anggaran": sisa_anggaran,
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-19-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-19",
    "subtotal_harapan": [
        {"barang": barang, "subtotal": s} for (barang, _, _), s in zip(rows, subtotal)
    ],
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-19 Office Quest",
    "total_belanja": total_belanja,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print(f"Rows: {len(rows)} barang, baris {first}..{last}; Subtotal harapan: {subtotal}")
print(f"Total belanja: {total_belanja}; Sisa anggaran: {sisa_anggaran}")
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
