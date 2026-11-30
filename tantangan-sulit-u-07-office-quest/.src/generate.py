#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-07 Office Quest (xlsx).

Dashboard Direktur Satu Halaman — tantangan bergrafik (salah satu dari 5:
S-11, U-07, U-10, U-18, X-25). Template berisi 0 grafik; pemain yang
membuat grafik batang (per cabang) dan grafik garis (harian).
Pola + palet Forest Cream sama seperti M-02-M-04/S-11.
Generator ini juga menulis meta.json dari data yang sama (satu sumber
kebenaran), seperti M-09/M-13/M-14/S-05/S-13.

Data (dirancang supaya semua syarat terpenuhi):
- Tabel A Bulan Ini total 90.000.000 = Tabel B total (periksa silang);
  nilai per cabang semua berbeda.
- Total Penjualan 90.000.000 habis dibagi 30 -> Rata-Rata Harian 3.000.000.
- Perubahan vs bulan lalu persen bulat: Penjualan +20%, Biaya -10%,
  Laba +140% (laba lalu 15.000.000 -> laba ini 36.000.000).
- Penjualan harian tertinggi unik: 26 November 2026, 3.900.000.
"""
import json
import os
from datetime import date
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-07-office-quest.xlsx")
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

# ---------------- Data ----------------
# Tabel A: (cabang, bulan lalu, bulan ini) — kelipatan 100.000.
TABEL_A = [
    ("Jakarta Pusat", 20000000, 25000000),
    ("Jakarta Selatan", 18000000, 21000000),
    ("Bandung", 15000000, 18000000),
    ("Surabaya", 13000000, 15000000),
    ("Medan", 9000000, 11000000),
]
# Tabel B: penjualan harian (Rp) + jumlah transaksi, 1-30 November 2026.
# Penjualan kelipatan 10.000; total 90.000.000; tertinggi unik 26 Nov.
HARIAN = [
    (2800000, 32), (3100000, 35), (2500000, 28), (3400000, 35), (2900000, 31),
    (3300000, 36), (3300000, 36), (2700000, 29), (3000000, 33), (3200000, 34),
    (2600000, 27), (3200000, 34), (3100000, 35), (2400000, 25), (3200000, 34),
    (2900000, 30), (3400000, 34), (2800000, 31), (3100000, 34), (3000000, 32),
    (2600000, 26), (3400000, 35), (2900000, 30), (3200000, 35), (2700000, 28),
    (3900000, 40), (3000000, 33), (2500000, 24), (3100000, 34), (2800000, 30),
]
# Tabel C: (kategori, bulan lalu, bulan ini) — kelipatan 100.000.
TABEL_C = [
    ("Gaji", 25000000, 24000000),
    ("Sewa", 12000000, 12000000),
    ("Operasional", 10000000, 8000000),
    ("Marketing", 9000000, 7000000),
    ("Lainnya", 4000000, 3000000),
]

# Jawaban harapan (dihitung dari data di atas, bukan angka karangan).
total_penjualan = sum(v for v, _ in HARIAN)
total_penjualan_a = sum(ini for _, _, ini in TABEL_A)
assert total_penjualan == total_penjualan_a, "Tabel A dan B harus sama"
total_biaya = sum(ini for _, _, ini in TABEL_C)
laba = total_penjualan - total_biaya
total_transaksi = sum(t for _, t in HARIAN)
rata_rata = total_penjualan // 30
assert total_penjualan % 30 == 0, "Rata-rata harian harus bulat"
penj_lalu = sum(lalu for _, lalu, _ in TABEL_A)
biaya_lalu = sum(lalu for _, lalu, _ in TABEL_C)
laba_lalu = penj_lalu - biaya_lalu
perub_penj = Fraction(total_penjualan - penj_lalu, penj_lalu)
perub_biaya = Fraction(total_biaya - biaya_lalu, biaya_lalu)
perub_laba = Fraction(laba - laba_lalu, laba_lalu)
for p in (perub_penj, perub_biaya, perub_laba):
    assert (p * 100).denominator == 1, "Perubahan harus persen bulat"
assert len({ini for _, _, ini in TABEL_A}) == 5, "Nilai per cabang harus berbeda"
harian_nilai = [v for v, _ in HARIAN]
assert harian_nilai.count(max(harian_nilai)) == 1, "Hari tertinggi harus unik"
hari_terbaik_idx = harian_nilai.index(max(harian_nilai))  # 0-based -> 25 = 26 Nov

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-07 Office Quest"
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
c = ws["A1"]; c.value = "U-07 — Dashboard Direktur Satu Halaman"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-07"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Dashboard / Rekap & Laporan"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80, termasuk kedua grafik yang benar datanya"),
    ("Perkiraan", "Puncak tantangan penyajian; dinilai angka dan grafiknya."),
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
c = ws.cell(row=r, column=1, value="Cerita"); c.font = section_font; r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Direktur hanya mau satu halaman: angka kunci bulan ini, perbandingan dengan bulan lalu, dan dua grafik. Tidak lebih.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = section_font; r += 1
steps = [
    "1.  Buka sheet “Data Bulanan”. Di sana ada tiga tabel: Tabel A Penjualan per Cabang (Bulan Lalu dan Bulan Ini, 5 cabang), Tabel B Penjualan Harian (1–30 November 2026, Penjualan dan Jumlah Transaksi), dan Tabel C Biaya Bulanan (Bulan Lalu dan Bulan Ini, 5 kategori). Jangan ubah isi ketiga tabel itu.",
    "2.  Di sheet “Dashboard”, isi 5 angka kunci di blok “Angka Kunci — November 2026” (sel kuning) dengan rumus dari Data Bulanan: Total Penjualan =SUM('Data Bulanan'!B14:B43) dari Penjualan Harian Tabel B; Total Biaya =SUM('Data Bulanan'!C47:C51) dari Biaya Bulan Ini Tabel C; Laba =B6-B7 (Total Penjualan dikurangi Total Biaya); Total Transaksi =SUM('Data Bulanan'!C14:C43) dari Jumlah Transaksi Tabel B; Rata-Rata Harian =B6/30 (Total Penjualan dibagi 30 hari).",
    "3.  Di blok “Perubahan vs Bulan Lalu” (sel kuning, sudah diformat persen), isi tiap baris dengan rumus (Bulan Ini − Bulan Lalu) ÷ Bulan Lalu. Total Bulan Lalu: Penjualan =SUM('Data Bulanan'!B6:B10) dari Tabel A; Biaya =SUM('Data Bulanan'!B47:B51) dari Tabel C; Laba Bulan Lalu = Penjualan Lalu − Biaya Lalu. Contoh untuk Penjualan: =(B6-SUM('Data Bulanan'!B6:B10))/SUM('Data Bulanan'!B6:B10). Contoh untuk Biaya: =(B7-SUM('Data Bulanan'!B47:B51))/SUM('Data Bulanan'!B47:B51). Contoh untuk Laba: =(B8-(SUM('Data Bulanan'!B6:B10)-SUM('Data Bulanan'!B47:B51)))/(SUM('Data Bulanan'!B6:B10)-SUM('Data Bulanan'!B47:B51)).",
    "4.  Buat grafik BATANG dari Penjualan per Cabang Bulan Ini (Tabel A: kolom Cabang + Bulan Ini) dan letakkan di area berlabel “Grafik 1” di sheet Dashboard. Beri judul grafik “Penjualan per Cabang — November 2026”.",
    "5.  Buat grafik GARIS dari Penjualan Harian (Tabel B: kolom Tanggal + Penjualan) dan letakkan di area berlabel “Grafik 2” di sheet Dashboard. Beri judul grafik “Penjualan Harian — November 2026”.",
    "6.  Pastikan kedua grafik memakai data yang benar (judul grafik menyebut isinya, dan datanya sama dengan tabel sumbernya). File ini dinilai angka DAN grafiknya; grafik yang datanya salah mengurangi skor.",
    "7.  Periksa silang: total penjualan dari Tabel B harus sama dengan total dari Tabel A. Bila tidak sama, ada yang salah di hitunganmu. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 10.000 koin diberikan sekali.",
]
import math
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    # Tinggi baris mengikuti panjang teks (gabungan A:F ~125 karakter/baris,
    # Calibri 11 ~15pt per baris) supaya teks tidak terpotong tampilannya.
    ws.row_dimensions[r].height = max(28, math.ceil(len(s) / 125) * 15 + 4); r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah 5 angka kunci (Total Penjualan, Total Biaya, Laba, Total Transaksi, Rata-Rata Harian), 3 perubahan vs bulan lalu (Penjualan, Biaya, Laba), dan kedua grafik — grafik batang harus memakai data Penjualan per Cabang Bulan Ini (Tabel A) dan grafik garis harus memakai data Penjualan Harian (Tabel B). Satu angka salah atau satu grafik yang datanya tidak cocok mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Bulanan ----------
ds = wb.create_sheet("Data Bulanan")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:3"
for i, w in enumerate([24, 20, 20], 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:C1")
c = ds["A1"]; c.value = "Data Bulanan — November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:C2")
c = ds["A2"]; c.value = "U-07  •  Dashboard Direktur Satu Halaman  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:C3")
c = ds["A3"]; c.value = "Data mentah untuk Dashboard. Jangan ubah isinya — hitung dari sini di sheet “Dashboard”."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

def tulis_tabel_judul(ws, row, judul):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    c = ws.cell(row=row, column=1, value=judul); c.font = section_font; c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 20

def tulis_header(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 22

# --- Tabel A (baris 4-10) ---
tulis_tabel_judul(ds, 4, "Tabel A — Penjualan per Cabang — November 2026")
tulis_header(ds, 5, ["Cabang", "Bulan Lalu (Rp)", "Bulan Ini (Rp)"])
for idx, (cab, lalu, ini) in enumerate(TABEL_A, 1):
    rr = 5 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=cab); c.font = body_font; c.fill = fill; c.border = border
    c = ds.cell(row=rr, column=2, value=lalu); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(horizontal="right", vertical="center")
    c = ds.cell(row=rr, column=3, value=ini); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(horizontal="right", vertical="center")
    ds.row_dimensions[rr].height = 16
# Baris 11 kosong pemisah.

# --- Tabel B (baris 12-43) ---
tulis_tabel_judul(ds, 12, "Tabel B — Penjualan Harian — November 2026")
tulis_header(ds, 13, ["Tanggal", "Penjualan (Rp)", "Jumlah Transaksi"])
for idx, (nilai, trans) in enumerate(HARIAN, 1):
    rr = 13 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=date(2026, 11, idx)); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "dd/mm/yyyy"; c.alignment = Alignment(horizontal="center", vertical="center")
    c = ds.cell(row=rr, column=2, value=nilai); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(horizontal="right", vertical="center")
    c = ds.cell(row=rr, column=3, value=trans); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(horizontal="center", vertical="center")
    ds.row_dimensions[rr].height = 16
# Baris 44 kosong pemisah.

# --- Tabel C (baris 45-51) ---
tulis_tabel_judul(ds, 45, "Tabel C — Biaya Bulanan — November 2026")
tulis_header(ds, 46, ["Kategori", "Bulan Lalu (Rp)", "Bulan Ini (Rp)"])
for idx, (kat, lalu, ini) in enumerate(TABEL_C, 1):
    rr = 46 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=kat); c.font = body_font; c.fill = fill; c.border = border
    c = ds.cell(row=rr, column=2, value=lalu); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(horizontal="right", vertical="center")
    c = ds.cell(row=rr, column=3, value=ini); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(horizontal="right", vertical="center")
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A6"

# ---------- Sheet 3: Dashboard ----------
db = wb.create_sheet("Dashboard")
db.sheet_properties.pageSetUpPr.fitToPage = True
db.page_setup.orientation = "portrait"; db.page_setup.paperSize = db.PAPERSIZE_A4
db.page_setup.fitToWidth = 1; db.page_setup.fitToHeight = 1
db.print_title_rows = "1:3"
for i, w in enumerate([34, 22, 30], 1):
    db.column_dimensions[get_column_letter(i)].width = w

db.merge_cells("A1:C1")
c = db["A1"]; c.value = "Dashboard Direktur — November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
db.row_dimensions[1].height = 30
db.merge_cells("A2:C2")
c = db["A2"]; c.value = "U-07  •  Dashboard Direktur Satu Halaman  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
db.row_dimensions[2].height = 18
db.merge_cells("A3:C3")
c = db["A3"]; c.value = "Isi sel kuning dengan rumus dari sheet “Data Bulanan”, lalu buat kedua grafik di area berlabel di bawah."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
db.row_dimensions[3].height = 16

# --- Blok Angka Kunci (baris 4-10) ---
db.merge_cells("A4:C4")
c = db["A4"]; c.value = "Angka Kunci — November 2026"; c.font = section_font; c.alignment = Alignment(vertical="center")
db.row_dimensions[4].height = 20
for i, h in enumerate(["Angka Kunci", "Nilai", "Sumber"], 1):
    c = db.cell(row=5, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
db.row_dimensions[5].height = 22
ANGKA_KUNCI = [
    ("Total Penjualan", "#,##0", "SUM Penjualan Harian (Tabel B)"),
    ("Total Biaya", "#,##0", "SUM Biaya Bulan Ini (Tabel C)"),
    ("Laba", "#,##0", "Total Penjualan − Total Biaya"),
    ("Total Transaksi", "#,##0", "SUM Jumlah Transaksi (Tabel B)"),
    ("Rata-Rata Harian", "#,##0", "Total Penjualan ÷ 30"),
]
for idx, (label, fmt, sumber) in enumerate(ANGKA_KUNCI, 1):
    rr = 5 + idx
    c = db.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
    # Sel jawaban: kosong, kuning — diisi pemain dengan rumus.
    c = db.cell(row=rr, column=2, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = fmt
    c = db.cell(row=rr, column=3, value=sumber); c.font = small_font; c.alignment = Alignment(vertical="center")
    db.row_dimensions[rr].height = 18
# Baris 11 kosong pemisah.

# --- Blok Perubahan vs Bulan Lalu (baris 12-16) ---
db.merge_cells("A12:C12")
c = db["A12"]; c.value = "Perubahan vs Bulan Lalu"; c.font = section_font; c.alignment = Alignment(vertical="center")
db.row_dimensions[12].height = 20
for i, h in enumerate(["Perubahan", "Nilai", "Rumus"], 1):
    c = db.cell(row=13, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
db.row_dimensions[13].height = 22
PERUBAHAN = [
    ("Penjualan", "(Bulan Ini − Bulan Lalu) ÷ Bulan Lalu"),
    ("Biaya", "(Bulan Ini − Bulan Lalu) ÷ Bulan Lalu"),
    ("Laba", "(Bulan Ini − Bulan Lalu) ÷ Bulan Lalu"),
]
for idx, (label, rumus) in enumerate(PERUBAHAN, 1):
    rr = 13 + idx
    c = db.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
    # Sel jawaban: kosong, kuning, format persen — diisi pemain dengan rumus perubahan.
    c = db.cell(row=rr, column=2, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "0%"
    c = db.cell(row=rr, column=3, value=rumus); c.font = small_font; c.alignment = Alignment(vertical="center")
    db.row_dimensions[rr].height = 18
# Baris 17 kosong pemisah.

# --- Area grafik 1 (baris 18-29, kosong — pemain yang menyisipkan grafik batang) ---
db.merge_cells("A18:C18")
c = db["A18"]; c.value = "Grafik 1 — Penjualan per Cabang (Bulan Ini)"; c.font = section_font; c.alignment = Alignment(vertical="center")
db.row_dimensions[18].height = 20
db.merge_cells("A19:C19")
c = db["A19"]; c.value = "Buat grafik BATANG dari Tabel A (Cabang + Bulan Ini) dan letakkan di area ini. Judul grafik: “Penjualan per Cabang — November 2026”."
c.font = body_font; c.alignment = wrap
db.row_dimensions[19].height = 28
for rr in range(20, 30):
    for col in (1, 2, 3):
        c = db.cell(row=rr, column=col); c.border = border
    db.row_dimensions[rr].height = 16
# Baris 30 kosong pemisah.

# --- Area grafik 2 (baris 31-42, kosong — pemain yang menyisipkan grafik garis) ---
db.merge_cells("A31:C31")
c = db["A31"]; c.value = "Grafik 2 — Penjualan Harian (November 2026)"; c.font = section_font; c.alignment = Alignment(vertical="center")
db.row_dimensions[31].height = 20
db.merge_cells("A32:C32")
c = db["A32"]; c.value = "Buat grafik GARIS dari Tabel B (Tanggal + Penjualan) dan letakkan di area ini. Judul grafik: “Penjualan Harian — November 2026”."
c.font = body_font; c.alignment = wrap
db.row_dimensions[32].height = 28
for rr in range(33, 43):
    for col in (1, 2, 3):
        c = db.cell(row=rr, column=col); c.border = border
    db.row_dimensions[rr].height = 16

db.freeze_panes = "A4"

# ---------------- meta.json (satu sumber kebenaran: data yang sama) ----------------
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-07",
    "memerlukan_grafik": True,
    "sheets": ["Instruksi", "Data Bulanan", "Dashboard"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-07-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-07",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-07 Office Quest",
    "type": "spreadsheet",
    "angka_kunci": {
        "total_penjualan": total_penjualan,
        "total_biaya": total_biaya,
        "laba": laba,
        "total_transaksi": total_transaksi,
        "rata_rata_harian": rata_rata,
    },
    "perubahan_vs_bulan_lalu": {
        "penjualan": float(perub_penj),
        "biaya": float(perub_biaya),
        "laba": float(perub_laba),
    },
    "penjualan_per_cabang": [
        {"cabang": cab, "bulan_lalu": lalu, "bulan_ini": ini}
        for cab, lalu, ini in TABEL_A
    ],
    "penjualan_harian": [
        {"tanggal": date(2026, 11, i + 1).isoformat(), "penjualan": v}
        for i, (v, _) in enumerate(HARIAN)
    ],
    "hari_terbaik": {
        "tanggal": date(2026, 11, hari_terbaik_idx + 1).isoformat(),
        "penjualan": max(harian_nilai),
    },
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

wb.save(OUT)
print(f"Total Penjualan: {total_penjualan} (Tabel A: {total_penjualan_a})")
print(f"Total Biaya: {total_biaya}; Laba: {laba}; Transaksi: {total_transaksi}; Rata-rata: {rata_rata}")
print(f"Perubahan: Penjualan {perub_penj} ({float(perub_penj):.0%}), Biaya {perub_biaya} ({float(perub_biaya):.0%}), Laba {perub_laba} ({float(perub_laba):.0%})")
print(f"Hari tertinggi: {date(2026, 11, hari_terbaik_idx + 1).isoformat()} = {max(harian_nilai)}")
print("Saved:", OUT)
print("Saved:", META)
