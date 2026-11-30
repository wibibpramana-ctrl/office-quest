#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-05 Office Quest (xlsx).

Pola batch seperti M-02/M-04/S-05: 2 sheet (Instruksi + Prediksi Stok),
palet Forest Cream, sel jawaban kuning kosong, 0 rumus terisi.
Generator ini juga menulis meta.json dari data yang sama (satu sumber
kebenaran) — pola yang sama dipakai M-09/M-13/M-14/S-05/S-13.
"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-05-office-quest.xlsx")
META_OUT = os.path.join(BASE, "meta.json")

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
wb.properties.title = "Tantangan Sulit U-05 Office Quest"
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
c = ws["A1"]; c.value = "U-05 — Prediksi Stok Tiga Bulan"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-05"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Miko"),
    ("Jenis", "Stok & Inventaris / Analisis"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Rumus tidak sulit, penalarannya yang diuji."),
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
c = ws.cell(row=r, column=1, value="Toko dua kali kehabisan barang terlaris. Miko minta perkiraan kebutuhan stok dari pola penjualan, bukan dari tebakan.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Prediksi Stok”. Di sana ada 30 barang toko dengan penjualan 3 bulan terakhir dan Stok Saat Ini.",
    "2.  Di kolom “Rata-Rata” (sel kuning), isi tiap baris dengan rata-rata penjualan 3 bulan — contoh untuk baris 5: =AVERAGE(B5:D5).",
    "3.  Di kolom “Stok Usulan” (sel kuning), isi tiap baris dengan Rata-Rata dikali 1,2 (cadangan 20%) — contoh untuk baris 5: =E5*1,2. Stok Usulan selalu bilangan bulat, tanpa pembulatan.",
    "4.  Di kolom “Status” (sel kuning), isi tiap baris dengan IF — contoh untuk baris 5: =IF(G5<F5,\"Pesan\",\"Cukup\"). “Pesan” bila Stok Saat Ini di bawah Stok Usulan; “Cukup” bila sama atau di atas. Perhatian jebakan batasnya: barang yang Stok Saat Ininya TEPAT SAMA dengan Stok Usulan statusnya “Cukup” — “di bawah” berarti kurang dari, bukan sama dengan.",
    "5.  Di blok “Rekap” di bawah tabel, isi “Jumlah Barang yang Perlu Dipesan” (sel kuning) dengan COUNTIF dari kolom Status — contoh: =COUNTIF(H5:H34,\"Pesan\"). Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 70 = lulus, hadiah 10.000 koin diberikan sekali.",
]
heights = [28, 28, 28, 44, 28]
for s, h in zip(steps, heights):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Rata-Rata, Stok Usulan, dan Status tiap barang serta Jumlah Barang yang Perlu Dipesan — Rata-Rata harus sama dengan rata-rata penjualan 3 bulan; Stok Usulan harus sama dengan Rata-Rata dikali 1,2; Status “Pesan” hanya bila Stok Saat Ini di bawah Stok Usulan, barang yang stoknya tepat sama dengan usulan tetap “Cukup”; Jumlah Barang yang Perlu Dipesan harus sama dengan jumlah barang berstatus “Pesan”.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Prediksi Stok ----------
# (barang, bulan1, bulan2, bulan3, stok_saat_ini)
# Rata-rata tiap barang kelipatan 5 (jumlah 3 bulan habis dibagi 3),
# bulan-bulan tidak semuanya sama, stok saat ini 0-250.
# Status harapan: 15 "Pesan", 15 "Cukup" (termasuk 2 jebakan batas:
# Teh Melati dan Susu UHT 1 L, stok tepat sama dengan usulan).
rows = [
    ("Kopi Tubruk", 55, 60, 65, 50),
    ("Kopi Susu", 80, 85, 90, 130),
    ("Gula Pasir 1 kg", 110, 120, 130, 100),
    ("Teh Melati", 40, 45, 50, 54),
    ("Biskuit Cokelat", 65, 70, 75, 60),
    ("Permen Mint", 140, 150, 160, 210),
    ("Permen Jahe", 35, 40, 45, 30),
    ("Permen Stroberi", 90, 95, 100, 140),
    ("Kopi Hitam Sachet", 100, 110, 120, 90),
    ("Air Mineral 600 ml", 125, 130, 135, 180),
    ("Mie Instan Goreng", 70, 75, 80, 45),
    ("Mie Instan Kuah", 60, 65, 70, 100),
    ("Beras 5 kg", 20, 25, 30, 12),
    ("Minyak Goreng 1 L", 50, 55, 60, 80),
    ("Susu UHT 1 L", 85, 90, 95, 108),
    ("Roti Tawar", 95, 100, 105, 75),
    ("Telur Ayam (kg)", 30, 35, 40, 60),
    ("Sabun Mandi", 45, 50, 55, 25),
    ("Sampo Sachet", 75, 80, 85, 120),
    ("Pasta Gigi", 25, 30, 35, 20),
    ("Tisu Wajah", 100, 105, 110, 90),
    ("Kopi Gula Aren", 130, 140, 150, 200),
    ("Cokelat Batang", 15, 20, 25, 10),
    ("Kerupuk", 105, 115, 125, 160),
    ("Kacang Tanah", 150, 160, 170, 150),
    ("Teh Celup", 120, 125, 130, 175),
    ("Susu Kental Manis", 10, 15, 20, 40),
    ("Kecap Manis", 160, 170, 180, 150),
    ("Saus Sambal", 130, 135, 140, 190),
    ("Garam Dapur", 135, 145, 155, 120),
]

# Jawaban harapan (dihitung dari data di atas, bukan dari rumus file).
barang_harapan = []
jumlah_pesan = 0
for barang, b1, b2, b3, stok in rows:
    rata = (b1 + b2 + b3) // 3
    usulan = int(rata * 1.2)
    status = "Pesan" if stok < usulan else "Cukup"
    if status == "Pesan":
        jumlah_pesan += 1
    barang_harapan.append({
        "barang": barang,
        "rata_rata": rata,
        "stok_usulan": usulan,
        "status": status,
    })

ds = wb.create_sheet("Prediksi Stok")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [26, 16, 16, 16, 12, 13, 14, 12]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:H1")
c = ds["A1"]; c.value = "Prediksi Stok — Toko Miko"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:H2")
c = ds["A2"]; c.value = "U-05  •  Prediksi Stok Tiga Bulan  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:H3")
c = ds["A3"]; c.value = "Isi kolom kuning: Rata-Rata dengan AVERAGE 3 bulan, Stok Usulan = Rata-Rata × 1,2, Status dengan IF. Stok Saat Ini yang tepat sama dengan Stok Usulan statusnya “Cukup”."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

headers = ["Barang", "Penjualan Bulan 1", "Penjualan Bulan 2", "Penjualan Bulan 3",
           "Rata-Rata", "Stok Usulan", "Stok Saat Ini", "Status"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 30

first, last = 5, 4 + len(rows)
for idx, (barang, b1, b2, b3, stok) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate((barang, b1, b2, b3), 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        if col > 1:
            c.number_format = "#,##0"
    # Kolom jawaban: Rata-Rata (E), Stok Usulan (F), Status (H) — kosong, kuning.
    for col in (5, 6, 8):
        c = ds.cell(row=rr, column=col, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        c.number_format = "#,##0" if col in (5, 6) else "General"
    # Stok Saat Ini (G): terisi.
    c = ds.cell(row=rr, column=7, value=stok); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# Blok Rekap: baris 35 kosong pemisah, heading baris 36, jawaban baris 37.
ds.merge_cells("A36:H36")
c = ds["A36"]; c.value = "Rekap — Jumlah Barang yang Perlu Dipesan"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[36].height = 20
ds.merge_cells("A37:G37")
c = ds["A37"]; c.value = "Jumlah Barang yang Perlu Dipesan"; c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
c = ds.cell(row=37, column=8, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.number_format = "#,##0"
ds.row_dimensions[37].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:H{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-05",
    "sheets": ["Instruksi", "Prediksi Stok"],
    "skor_minimum": 70,
    "slug": "tantangan-sulit-u-05-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-05",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-05 Office Quest",
    "type": "spreadsheet",
    "barang_harapan": barang_harapan,
    "jumlah_pesan": jumlah_pesan,
}
with open(META_OUT, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

wb.save(OUT)
print(f"Rows: {len(rows)} barang, baris {first}..{last}; Jumlah Pesan harapan: {jumlah_pesan}")
print("Saved:", OUT)
print("Meta:", META_OUT)
