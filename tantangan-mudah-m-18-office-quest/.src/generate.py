#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-18 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-18-office-quest.xlsx")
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

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-18 Office Quest"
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
c = ws["A1"]; c.value = "M-18 — Lulus atau Tidak Lulus?"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-18"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Rina"),
    ("Jenis", "Penilaian / Rumus & Logika"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Pasangan logika dari M-13, dengan ambang angka."),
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
c = ws.cell(row=r, column=1, value="Hasil kuis Excel dasar peserta pelatihan sudah keluar. Rina minta kolom keterangannya diisi otomatis supaya cepat dilaporkan.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cHasil Kuis\u201d. Di sana ada 20 peserta pelatihan dengan Nilai kuisnya.",
    "2.  Di kolom \u201cKeterangan\u201d (sel kuning), isi tiap baris dengan rumus IF dari kolom Nilai \u2014 contoh untuk baris 5: =IF(B5>=70,\"Lulus\",\"Belum Lulus\"). Boleh juga mengetik \u201cLulus\u201d atau \u201cBelum Lulus\u201d langsung; salin rumusnya ke baris-baris lain bila memakai rumus.",
    "3.  Perhatikan batasnya: nilai tepat 70 sudah \u201cLulus\u201d, karena syaratnya nilai \u2265 70.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Keterangan \u2014 tiap baris harus \u201cLulus\u201d bila Nilai 70 atau lebih dan \u201cBelum Lulus\u201d bila Nilai di bawah 70. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Hasil Kuis ----------
ds = wb.create_sheet("Hasil Kuis")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [30, 12, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:C1")
c = ds["A1"]; c.value = "Hasil Kuis — Pelatihan Excel Dasar"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:C2")
c = ds["A2"]; c.value = "M-18  •  Lulus atau Tidak Lulus?  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:C3")
c = ds["A3"]; c.value = "Isi kolom \u201cKeterangan\u201d (kuning) dengan rumus IF dari kolom Nilai: nilai 70 ke atas \u2192 \u201cLulus\u201d, di bawah 70 \u2192 \u201cBelum Lulus\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Nilai", "Keterangan"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# Tepat satu nilai = 70 (Andi Pratama) — batas: 70 sudah "Lulus".
rows = [
    ("Agus Setiawan", 85),
    ("Rina Wijaya", 92),
    ("Budi Santoso", 65),
    ("Siti Rahmawati", 78),
    ("Andi Pratama", 70),
    ("Dewi Lestari", 55),
    ("Joko Susilo", 88),
    ("Maya Putri", 47),
    ("Rizky Ramadhan", 95),
    ("Nur Halimah", 60),
    ("Hendra Gunawan", 73),
    ("Fitri Handayani", 81),
    ("Eko Prasetyo", 52),
    ("Lina Marlina", 90),
    ("Dedi Kurniawan", 68),
    ("Sari Puspita", 77),
    ("Bambang Wijaya", 100),
    ("Yuni Astuti", 44),
    ("Fajar Nugroho", 83),
    ("Ratna Sari", 58),
]
first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate(row, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        if col == 2:
            c.number_format = "#,##0"
    # Kolom Keterangan: kosong, kuning — diisi pemain (rumus IF dari kolom Nilai).
    c = ds.cell(row=rr, column=3, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:C{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

keterangan_harapan = [
    {"nama": nama, "nilai": nilai, "keterangan": "Lulus" if nilai >= 70 else "Belum Lulus"}
    for nama, nilai in rows
]
meta = {
    "format": "xlsx",
    "hadiah_koin": 500,
    "kode_tantangan": "M-18",
    "keterangan_harapan": keterangan_harapan,
    "sheets": ["Instruksi", "Hasil Kuis"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-18-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-18",
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-18 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

lulus = sum(1 for e in keterangan_harapan if e["keterangan"] == "Lulus")
print(f"Rows: {len(rows)} peserta, baris {first}..{last}; Lulus: {lulus}, Belum Lulus: {len(rows) - lulus}")
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
