#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-10 Office Quest (xlsx).

Lembur Legendaris: Laporan Tahunan untuk Direktur — tantangan bergrafik
(salah satu dari 5: S-11, U-07, U-10, U-18, X-25). Template berisi 0 grafik;
pemain yang membuat grafik garis laba per bulan.
Pola + palet Forest Cream sama seperti M-02-M-04/S-14/U-07.
Generator ini juga menulis meta.json dari data yang sama (satu sumber
kebenaran), seperti M-09/M-13/M-14/S-05/S-13/U-07.

Data (dirancang supaya semua syarat terpenuhi):
- 12 sheet bulanan, susunan IDENTIK (header baris 4, data baris 5-9,
  5 cabang dalam urutan yang sama) supaya rumus SUM 3D bekerja.
- Penjualan dan Biaya kelipatan 100.000; Penjualan 5-30 jt, Biaya 3-20 jt,
  Penjualan selalu > Biaya di tiap baris (laba per cabang per bulan positif).
- Laba per bulan: [12, 14, 16, 18, 19, 21, 13, 15, 17, 20, 25, 30] jt —
  semua berbeda; terbaik Desember 30 jt, unggul 5 jt dari peringkat kedua
  (November 25 jt); terburuk Januari 12 jt.
- Paruh pertama (Jan-Jun) 100 jt, paruh kedua (Jul-Des) 120 jt,
  pertumbuhan +20% (persen bulat).
- Laba tahunan per cabang: JP 60, JS 50, Bandung 44, Surabaya 38,
  Medan 28 jt — semua berbeda; total 220 jt.
"""
import json
import math
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-10-office-quest.xlsx")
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
CABANG = ["Jakarta Pusat", "Jakarta Selatan", "Bandung", "Surabaya", "Medan"]
BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni",
         "Juli", "Agustus", "September", "Oktober", "November", "Desember"]

# Penjualan per cabang per bulan (Rp), kelipatan 100.000, 5-30 jt.
# Baris = bulan Jan-Des, kolom = cabang (urutan CABANG).
PENJUALAN = [
    [7900000, 6100000, 5000000, 5500000, 5500000],
    [8000000, 6000000, 7500000, 5900000, 5600000],
    [12500000, 7000000, 6000000, 5500000, 5000000],
    [11600000, 8700000, 6200000, 6300000, 6200000],
    [10300000, 9500000, 8200000, 7900000, 6100000],
    [11300000, 8700000, 8300000, 7800000, 8900000],
    [7200000, 6300000, 7600000, 6000000, 6900000],
    [7100000, 8900000, 7100000, 6200000, 6700000],
    [8800000, 7200000, 6900000, 6500000, 8600000],
    [8300000, 7000000, 7800000, 8400000, 10500000],
    [10300000, 11500000, 8800000, 8200000, 9200000],
    [10600000, 11200000, 16800000, 10100000, 6300000],
]
# Biaya per cabang per bulan (Rp), kelipatan 100.000, 3-20 jt.
BIAYA = [
    [3900000, 3100000, 3000000, 3500000, 4500000],
    [4000000, 3000000, 4500000, 3900000, 3600000],
    [7500000, 3000000, 3000000, 3500000, 3000000],
    [6600000, 4700000, 3200000, 3300000, 3200000],
    [4300000, 5500000, 5200000, 4900000, 3100000],
    [5300000, 3700000, 4300000, 4800000, 5900000],
    [3200000, 3300000, 4600000, 4000000, 5900000],
    [3100000, 5900000, 4100000, 3200000, 4700000],
    [3800000, 3200000, 3900000, 3500000, 6600000],
    [3300000, 3000000, 3800000, 4400000, 7500000],
    [4300000, 5500000, 3800000, 3200000, 6200000],
    [4600000, 4200000, 8800000, 4100000, 3300000],
]

# ---------------- Asersi desain (gagal bila data tidak memenuhi syarat) ----------------
for m in range(12):
    for b in range(5):
        p, c = PENJUALAN[m][b], BIAYA[m][b]
        assert p % 100000 == 0 and c % 100000 == 0, "Harus kelipatan 100.000"
        assert 5000000 <= p <= 30000000, "Penjualan harus 5-30 jt"
        assert 3000000 <= c <= 20000000, "Biaya harus 3-20 jt"
        assert p > c, "Penjualan harus > Biaya di tiap baris"
laba_bulan = [sum(PENJUALAN[m][b] - BIAYA[m][b] for b in range(5)) for m in range(12)]
assert len(set(laba_bulan)) == 12, "Ke-12 Laba per Bulan harus berbeda"
terbaik = max(laba_bulan)
urut_laba = sorted(laba_bulan, reverse=True)
assert urut_laba[0] - urut_laba[1] >= 5000000, "Bulan Terbaik harus unggul >= 5 jt"
laba_h1 = sum(laba_bulan[:6])
laba_h2 = sum(laba_bulan[6:])
pertumbuhan = Fraction(laba_h2 - laba_h1, laba_h1)
assert (pertumbuhan * 100).denominator == 1, "Pertumbuhan harus persen bulat"
laba_cabang = [sum(PENJUALAN[m][b] - BIAYA[m][b] for m in range(12)) for b in range(5)]
assert len(set(laba_cabang)) == 5, "Laba Tahunan per Cabang harus berbeda"
penj_cabang = [sum(PENJUALAN[m][b] for m in range(12)) for b in range(5)]
biaya_cabang = [sum(BIAYA[m][b] for m in range(12)) for b in range(5)]
penj_bulan = [sum(PENJUALAN[m][b] for b in range(5)) for m in range(12)]
biaya_bulan = [sum(BIAYA[m][b] for b in range(5)) for m in range(12)]
idx_terbaik = laba_bulan.index(terbaik)
idx_terburuk = laba_bulan.index(min(laba_bulan))

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-10 Office Quest"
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
c = ws["A1"]; c.value = "U-10 — Lembur Legendaris: Laporan Tahunan untuk Direktur"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-10"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Lembur / Rekap & Laporan"),
    ("Hadiah", "10.000 koin + EKS-09 Blazer Eksekutif Navy  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80, termasuk grafik yang benar datanya"),
    ("Perkiraan", "Menggabungkan hampir semua keterampilan tingkat Mudah dan Sedang."),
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
c = ws.cell(row=r, column=1, value="Ini pekerjaan terbesar di kantor sebelum tingkat Ekstra Sulit: laporan tahunan. Dua belas bulan penjualan dan biaya harus menjadi satu laporan yang dibaca langsung oleh Direktur.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = section_font; r += 1
steps = [
    "1.  Buka 12 sheet bulanan (Januari–Desember). Tiap sheet punya susunan yang SAMA: 5 cabang dalam urutan yang sama (Jakarta Pusat, Jakarta Selatan, Bandung, Surabaya, Medan) di baris 5–9, kolom Penjualan dan Biaya. Jangan ubah isi sheet bulanan — karena susunannya sama, satu rumus SUM 3D berlaku untuk semua bulan.",
    "2.  Di sheet “Laporan Tahunan”, isi Total Penjualan tiap cabang di blok “Laporan Tahunan per Cabang” (sel kuning) dengan SUM 3D dari 12 sheet bulanan — contoh untuk Jakarta Pusat (baris 6): =SUM(Januari:Desember!B5).",
    "3.  Isi Total Biaya tiap cabang dengan SUM 3D yang sama dari kolom Biaya — contoh untuk Jakarta Pusat: =SUM(Januari:Desember!C5). Lalu isi Laba = Total Penjualan − Total Biaya — contoh: =B6-C6.",
    "4.  Di blok “Laba per Bulan”, isi tiap bulan dengan SUM dari sheet bulan itu — contoh untuk Januari (baris 14): Total Penjualan =SUM(Januari!B5:B9), Total Biaya =SUM(Januari!C5:C9), Laba =B14-C14. Ulangi untuk ke-12 bulan.",
    "5.  Di blok “Ringkasan”, isi “Bulan Terbaik” dengan nama bulan yang Labanya tertinggi di tabel Laba per Bulan, dan “Bulan Terburuk” dengan nama bulan yang Labanya terendah — tulis nama bulannya (mis. “Desember”), bukan angka.",
    "6.  Isi “Pertumbuhan Paruh Kedua vs Paruh Pertama” (sel kuning, sudah diformat persen) dengan rumus dari tabel Laba per Bulan: =(SUM(D20:D25)-SUM(D14:D19))/SUM(D14:D19) — paruh kedua Juli–Desember (baris 20–25) dikurangi paruh pertama Januari–Juni (baris 14–19), dibagi paruh pertama.",
    "7.  Buat grafik GARIS dari tabel Laba per Bulan (kolom Bulan + Laba) dan letakkan di area berlabel “Grafik — Laba per Bulan” di sheet Laporan Tahunan. Beri judul grafik “Laba per Bulan — 2026”. File ini dinilai angka DAN grafiknya; grafik yang datanya salah mengurangi skor. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 10.000 koin + EKS-09 Blazer Eksekutif Navy diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    # Tinggi baris mengikuti panjang teks (gabungan A:F ~125 karakter/baris,
    # Calibri 11 ~15pt per baris) supaya teks tidak terpotong tampilannya.
    ws.row_dimensions[r].height = max(28, math.ceil(len(s) / 125) * 15 + 4); r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah tabel tahunan per cabang (Total Penjualan, Total Biaya, Laba tiap cabang), tabel Laba per Bulan (12 bulan), Bulan Terbaik dan Bulan Terburuk, Pertumbuhan Paruh Kedua vs Paruh Pertama, dan grafik garis Laba per Bulan — grafik harus memakai data Laba per Bulan dari sheet Laporan Tahunan. Satu angka salah atau grafik yang datanya tidak cocok mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- 12 sheet bulanan (susunan identik) ----------
def tulis_sheet_bulanan(nama_bulan, idx_bulan):
    ds = wb.create_sheet(nama_bulan)
    ds.sheet_properties.pageSetUpPr.fitToPage = True
    ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
    ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
    ds.print_title_rows = "1:4"
    for i, w in enumerate([24, 20, 20], 1):
        ds.column_dimensions[get_column_letter(i)].width = w

    ds.merge_cells("A1:C1")
    c = ds["A1"]; c.value = f"Penjualan dan Biaya — {nama_bulan} 2026"; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    ds.row_dimensions[1].height = 30
    ds.merge_cells("A2:C2")
    c = ds["A2"]; c.value = "U-10  •  Lembur Legendaris: Laporan Tahunan untuk Direktur  •  Pemberi: Pak Bima"
    c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ds.row_dimensions[2].height = 18
    ds.merge_cells("A3:C3")
    c = ds["A3"]; c.value = f"Data bulan {nama_bulan} 2026. Jangan ubah isinya — hitung dari sini di sheet “Laporan Tahunan”."
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
    ds.row_dimensions[3].height = 16

    for i, h in enumerate(["Cabang", "Penjualan (Rp)", "Biaya (Rp)"], 1):
        c = ds.cell(row=4, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ds.row_dimensions[4].height = 22

    for idx, cab in enumerate(CABANG, 1):
        rr = 4 + idx
        fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
        c = ds.cell(row=rr, column=1, value=cab); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center")
        c = ds.cell(row=rr, column=2, value=PENJUALAN[idx_bulan][idx - 1]); c.font = body_font; c.fill = fill; c.border = border
        c.number_format = "#,##0"; c.alignment = Alignment(horizontal="right", vertical="center")
        c = ds.cell(row=rr, column=3, value=BIAYA[idx_bulan][idx - 1]); c.font = body_font; c.fill = fill; c.border = border
        c.number_format = "#,##0"; c.alignment = Alignment(horizontal="right", vertical="center")
        ds.row_dimensions[rr].height = 16

    ds.freeze_panes = "A5"
    ds.auto_filter.ref = "A4:C9"
    return ds

for i, nama in enumerate(BULAN):
    tulis_sheet_bulanan(nama, i)

# ---------- Sheet terakhir: Laporan Tahunan ----------
lt = wb.create_sheet("Laporan Tahunan")
lt.sheet_properties.pageSetUpPr.fitToPage = True
lt.page_setup.orientation = "portrait"; lt.page_setup.paperSize = lt.PAPERSIZE_A4
lt.page_setup.fitToWidth = 1; lt.page_setup.fitToHeight = 1
lt.print_title_rows = "1:3"
for i, w in enumerate([24, 22, 22, 22], 1):
    lt.column_dimensions[get_column_letter(i)].width = w

lt.merge_cells("A1:D1")
c = lt["A1"]; c.value = "Laporan Tahunan — 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
lt.row_dimensions[1].height = 30
lt.merge_cells("A2:D2")
c = lt["A2"]; c.value = "U-10  •  Lembur Legendaris: Laporan Tahunan untuk Direktur  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
lt.row_dimensions[2].height = 18
lt.merge_cells("A3:D3")
c = lt["A3"]; c.value = "Isi sel kuning dengan rumus dari 12 sheet bulanan, lalu buat grafik garis di area berlabel di bawah."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
lt.row_dimensions[3].height = 16

def tulis_header_laporan(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 22

def sel_jawaban(ws, row, col, fmt="General"):
    c = ws.cell(row=row, column=col, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = fmt
    return c

# --- Blok 1: Laporan Tahunan per Cabang (baris 4-10) ---
lt.merge_cells("A4:D4")
c = lt["A4"]; c.value = "Laporan Tahunan per Cabang"; c.font = section_font; c.alignment = Alignment(vertical="center")
lt.row_dimensions[4].height = 20
tulis_header_laporan(lt, 5, ["Cabang", "Total Penjualan (Rp)", "Total Biaya (Rp)", "Laba (Rp)"])
for idx, cab in enumerate(CABANG, 1):
    rr = 5 + idx
    c = lt.cell(row=rr, column=1, value=cab); c.font = body_font
    c.fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c.border = border; c.alignment = Alignment(vertical="center")
    for col in (2, 3, 4):
        sel_jawaban(lt, rr, col, "#,##0")
    lt.row_dimensions[rr].height = 18
# Baris 11 kosong pemisah.

# --- Blok 2: Laba per Bulan (baris 12-25) ---
lt.merge_cells("A12:D12")
c = lt["A12"]; c.value = "Laba per Bulan"; c.font = section_font; c.alignment = Alignment(vertical="center")
lt.row_dimensions[12].height = 20
tulis_header_laporan(lt, 13, ["Bulan", "Total Penjualan (Rp)", "Total Biaya (Rp)", "Laba (Rp)"])
for idx, nama in enumerate(BULAN, 1):
    rr = 13 + idx
    c = lt.cell(row=rr, column=1, value=nama); c.font = body_font
    c.fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c.border = border; c.alignment = Alignment(vertical="center")
    for col in (2, 3, 4):
        sel_jawaban(lt, rr, col, "#,##0")
    lt.row_dimensions[rr].height = 18
# Baris 26 kosong pemisah.

# --- Blok 3: Ringkasan (baris 27-30) ---
lt.merge_cells("A27:D27")
c = lt["A27"]; c.value = "Ringkasan"; c.font = section_font; c.alignment = Alignment(vertical="center")
lt.row_dimensions[27].height = 20
RINGKASAN = [
    ("Bulan Terbaik", "Nama bulan dengan Laba tertinggi di tabel Laba per Bulan.", "General", 18),
    ("Bulan Terburuk", "Nama bulan dengan Laba terendah di tabel Laba per Bulan.", "General", 18),
    ("Pertumbuhan Paruh Kedua vs Paruh Pertama", "Rumus: (Laba Jul–Des − Laba Jan–Jun) ÷ Laba Jan–Jun.", "0%", 32),
]
for idx, (label, catatan, fmt, tinggi) in enumerate(RINGKASAN, 1):
    rr = 27 + idx
    c = lt.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    sel_jawaban(lt, rr, 2, fmt)
    lt.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
    c = lt.cell(row=rr, column=3, value=catatan); c.font = small_font; c.alignment = Alignment(vertical="center", wrap_text=True)
    lt.row_dimensions[rr].height = tinggi
# Baris 31 kosong pemisah.

# --- Area grafik (baris 32-44, kosong — pemain yang menyisipkan grafik garis) ---
lt.merge_cells("A32:D32")
c = lt["A32"]; c.value = "Grafik — Laba per Bulan (Januari–Desember)"; c.font = section_font; c.alignment = Alignment(vertical="center")
lt.row_dimensions[32].height = 20
lt.merge_cells("A33:D33")
c = lt["A33"]; c.value = "Buat grafik GARIS dari tabel Laba per Bulan (kolom Bulan + Laba) dan letakkan di area ini. Judul grafik: “Laba per Bulan — 2026”."
c.font = body_font; c.alignment = wrap
lt.row_dimensions[33].height = 28
for rr in range(34, 45):
    for col in (1, 2, 3, 4):
        c = lt.cell(row=rr, column=col); c.border = border
    lt.row_dimensions[rr].height = 16

lt.freeze_panes = "A4"

# ---------------- meta.json (satu sumber kebenaran: data yang sama) ----------------
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "hadiah_item_eksklusif": "EKS-09 Blazer Eksekutif Navy",
    "kode_tantangan": "U-10",
    "memerlukan_grafik": True,
    "sheets": ["Instruksi"] + BULAN + ["Laporan Tahunan"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-10-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-10",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-10 Office Quest",
    "type": "spreadsheet",
    "laporan_harapan": [
        {"cabang": cab, "total_penjualan": penj_cabang[b],
         "total_biaya": biaya_cabang[b], "laba": laba_cabang[b]}
        for b, cab in enumerate(CABANG)
    ],
    "laba_per_bulan": [
        {"bulan": BULAN[m], "total_penjualan": penj_bulan[m],
         "total_biaya": biaya_bulan[m], "laba": laba_bulan[m]}
        for m in range(12)
    ],
    "bulan_terbaik": {"bulan": BULAN[idx_terbaik], "laba": laba_bulan[idx_terbaik]},
    "bulan_terburuk": {"bulan": BULAN[idx_terburuk], "laba": laba_bulan[idx_terburuk]},
    "pertumbuhan_paruh_kedua": float(pertumbuhan),
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

wb.save(OUT)
print(f"Laba per bulan: {laba_bulan}")
print(f"Bulan Terbaik: {BULAN[idx_terbaik]} {laba_bulan[idx_terbaik]}; Bulan Terburuk: {BULAN[idx_terburuk]} {laba_bulan[idx_terburuk]}")
print(f"Pertumbuhan paruh kedua: {pertumbuhan} ({float(pertumbuhan):.0%})")
print(f"Laba tahunan per cabang: {dict(zip(CABANG, laba_cabang))}")
print("Saved:", OUT)
print("Saved:", META)
