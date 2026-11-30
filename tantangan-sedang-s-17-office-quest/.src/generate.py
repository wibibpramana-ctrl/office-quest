#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-17 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-17-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-17 Office Quest"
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
c = ws["A1"]; c.value = "S-17 — Hitung HPP Warung Kopi"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-17"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Miko"),
    ("Jenis", "Keuangan & Anggaran"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Pengenalan HPP yang jadi fondasi tantangan kuliner di tingkat Sulit."),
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
c = ws.cell(row=r, column=1, value="Warung kopi langganan kantor mau menaikkan harga, tapi pemiliknya tidak tahu harga pokok satu cangkirnya sebenarnya berapa. Miko minta tolong dihitung: berapa sebenarnya HPP satu cangkir kopi, dan berapa marginnya kalau harganya dinaikkan.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cHPP Kopi\u201d. Di sana ada 5 bahan (biji kopi, susu, gula, cup, sedotan) dengan Pemakaian per Cangkir dan Harga per Satuan.",
    "2.  Di kolom \u201cBiaya per Cangkir\u201d (sel kuning), isi tiap baris dengan Pemakaian dikali Harga per Satuan \u2014 contoh untuk baris 5: =B5*D5. Boleh juga mengetik hasil hitungannya; salin rumusnya ke baris-baris lain bila memakai rumus.",
    "3.  Di blok \u201cHPP\u201d di bawah tabel, isi \u201cHPP per Cangkir\u201d dengan jumlah kelima biaya \u2014 contoh: =SUM(E5:E9). HPP adalah JUMLAH biaya kelima bahan, bukan harga jual.",
    "4.  Di blok \u201cMargin\u201d di bawahnya, isi tiap skenario: \u201cMargin per Cangkir\u201d = Harga Jual dikurangi HPP \u2014 contoh untuk baris 16: =A16-$E$12; lalu \u201cMargin %\u201d = Margin per Cangkir dibagi Harga Jual \u2014 contoh: =B16/A16. Sel Margin % sudah berformat persen.",
    "5.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.",
]
for i, s in enumerate(steps):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 42 if i == 3 else 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Biaya per Cangkir, HPP per Cangkir, dan tabel Margin \u2014 tiap biaya harus sama dengan Pemakaian dikali Harga per Satuan, HPP harus sama dengan jumlah kelima biaya, margin harus sama dengan Harga Jual dikurangi HPP, dan margin % harus sama dengan margin dibagi Harga Jual. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: HPP Kopi ----------
ds = wb.create_sheet("HPP Kopi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [24, 22, 12, 20, 20]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "HPP Kopi — Warung Kopi Langganan Kantor"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "S-17  •  Hitung HPP Warung Kopi  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Isi kolom \u201cBiaya per Cangkir\u201d (kuning) dengan Pemakaian dikali Harga per Satuan, lalu isi HPP per Cangkir dan tabel Margin."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Bahan", "Pemakaian per Cangkir", "Satuan", "Harga per Satuan (Rp)", "Biaya per Cangkir (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 30

# Biaya harapan: 3000, 2500, 150, 1500, 200 — semuanya bilangan bulat.
bahan = [
    ("Biji Kopi", 15, "gram", 200),
    ("Susu", 100, "ml", 25),
    ("Gula", 10, "gram", 15),
    ("Cup", 1, "buah", 1500),
    ("Sedotan", 1, "buah", 200),
]
first, last = 5, 4 + len(bahan)
for idx, row in enumerate(bahan, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate(row, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        if col in (2, 4):
            c.number_format = "#,##0"
    # Kolom Biaya per Cangkir: kosong, kuning — diisi pemain (Pemakaian x Harga per Satuan).
    c = ds.cell(row=rr, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:E{last}"

# Blok HPP: baris 10 kosong pemisah, heading baris 11, jawaban baris 12.
ds.merge_cells("A11:E11")
c = ds["A11"]; c.value = "HPP — Harga Pokok per Cangkir"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.merge_cells("A12:D12")
c = ds["A12"]; c.value = "HPP per Cangkir"; c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
c = ds["E12"]; c.value = None; c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border; c.number_format = "#,##0"
ds.row_dimensions[12].height = 18

# Blok Margin: baris 13 kosong pemisah, heading baris 14, header baris 15, 3 skenario baris 16-18.
ds.merge_cells("A14:E14")
c = ds["A14"]; c.value = "Margin — 3 Skenario Harga Jual"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
margin_headers = ["Harga Jual (Rp)", "Margin per Cangkir (Rp)", "Margin %"]
for i, h in enumerate(margin_headers, 1):
    c = ds.cell(row=15, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[15].height = 22

# Harga jual dipilih supaya Margin % bilangan bulat persen: 30%, 40%, 50%.
# HPP 7350: 10500 -> 3150 (30%), 12250 -> 4900 (40%), 14700 -> 7350 (50%).
skenario = [10500, 12250, 14700]
for idx, harga in enumerate(skenario, 1):
    rr = 15 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=harga); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    # Margin per Cangkir: kosong, kuning — diisi pemain (Harga Jual - HPP).
    c = ds.cell(row=rr, column=2, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    # Margin %: kosong, kuning — diisi pemain (Margin / Harga Jual), format persen.
    c = ds.cell(row=rr, column=3, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "0%"
    ds.row_dimensions[rr].height = 16

ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran dengan generator) ----------
biaya_harapan = [{"bahan": b, "biaya": p * h} for b, p, s, h in bahan]
hpp = sum(x["biaya"] for x in biaya_harapan)
margin_harapan = [
    {"harga_jual": hj, "margin": hj - hpp, "margin_persen": (hj - hpp) / hj}
    for hj in skenario
]
meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-17",
    "sheets": ["Instruksi", "HPP Kopi"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-17-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-17",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-17 Office Quest",
    "type": "spreadsheet",
    "biaya_per_bahan_harapan": biaya_harapan,
    "hpp_per_cangkir": hpp,
    "margin_harapan": margin_harapan,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Bahan: {len(bahan)} baris, baris {first}..{last}; Biaya harapan: {[x['biaya'] for x in biaya_harapan]}")
print(f"HPP per Cangkir: {hpp}; Margin harapan: {margin_harapan}")
wb.save(OUT)
print("Saved:", OUT)
