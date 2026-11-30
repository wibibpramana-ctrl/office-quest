#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-09 Office Quest (xlsx)."""
import json
import os
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-09-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-09 Office Quest"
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
c = ws["A1"]; c.value = "S-09 — Penjualan per Produk Tanpa Pivot"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-09"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Rina"),
    ("Jenis", "Rekap & Laporan"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Pola yang sama dengan S-01, diterapkan ke produk."),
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
c = ws.cell(row=r, column=1, value="Rina butuh total penjualan per produk bulan November 2026, tapi filenya harus tetap berupa rumus yang bisa diperiksa \u2014 bukan tabel tempelan.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cTransaksi\u201d. Di sana ada 100 baris transaksi penjualan bulan November 2026 (baris 5 sampai baris 104), dengan kolom No, Tanggal, Produk, dan Jumlah (Rp). Sepuluh produk tercampur acak.",
    "2.  Di bawah tabel ada blok \u201cRekap\u201d. Isi sel kuning \u201cTotal Penjualan\u201d untuk tiap produk dengan rumus SUMIF \u2014 contoh untuk produk pertama: =SUMIF(C5:C104;\u201cAir Mineral\u201d;D5:D104). Salin polanya ke produk lain, ganti nama produknya saja.",
    "3.  Isi baris \u201cProduk Terlaris\u201d dengan MENULIS nama produk yang total penjualannya paling besar \u2014 sebagai teks, bukan rumus.",
    "4.  Jangan mengetik angka manual di sel kuning Total Penjualan: angka ketikan tidak membuktikan rumusnya, dan bila datanya berubah angkanya tidak ikut berubah. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok Rekap \u2014 tiap total produk harus sama dengan jumlah kolom Jumlah (Rp) untuk produk itu dan ditulis sebagai rumus SUMIF (bukan angka ketikan), dan Produk Terlaris harus nama produk dengan total terbesar. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Transaksi ----------
ds = wb.create_sheet("Transaksi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [8, 14, 28, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "Transaksi Penjualan — November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "S-09  •  Penjualan per Produk Tanpa Pivot  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Jangan mengubah data transaksi. Jawaban diisi pada sel kuning di blok Rekap di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No", "Tanggal", "Produk", "Jumlah (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# 100 transaksi, 10 produk (6-14 kali per produk), urutan diacak.
# Total harapan per produk (semua berbeda; terlaris unggul 301.000):
# Biskuit Cokelat 1.955.000, Permen Stroberi 1.654.000, Kopi Tubruk 1.592.000,
# Permen Mint 1.580.000, Teh Melati 1.424.000, Permen Jahe 1.341.000,
# Air Mineral 1.202.000, Kopi Susu 1.038.000, Gula Pasir 1 kg 1.022.000,
# Kopi Hitam Sachet 953.000.
rows = [
    (date(2026, 11, 26), "Kopi Hitam Sachet", 108000),
    (date(2026, 11, 12), "Air Mineral", 232000),
    (date(2026, 11, 6), "Biskuit Cokelat", 180000),
    (date(2026, 11, 16), "Kopi Tubruk", 125000),
    (date(2026, 11, 12), "Biskuit Cokelat", 198000),
    (date(2026, 11, 14), "Permen Jahe", 15000),
    (date(2026, 11, 26), "Biskuit Cokelat", 200000),
    (date(2026, 11, 8), "Permen Stroberi", 138000),
    (date(2026, 11, 16), "Air Mineral", 24000),
    (date(2026, 11, 13), "Gula Pasir 1 kg", 225000),
    (date(2026, 11, 27), "Kopi Hitam Sachet", 229000),
    (date(2026, 11, 16), "Gula Pasir 1 kg", 104000),
    (date(2026, 11, 18), "Air Mineral", 209000),
    (date(2026, 11, 26), "Kopi Susu", 194000),
    (date(2026, 11, 29), "Kopi Susu", 36000),
    (date(2026, 11, 18), "Biskuit Cokelat", 103000),
    (date(2026, 11, 17), "Teh Melati", 226000),
    (date(2026, 11, 20), "Permen Stroberi", 150000),
    (date(2026, 11, 25), "Biskuit Cokelat", 37000),
    (date(2026, 11, 11), "Permen Jahe", 200000),
    (date(2026, 11, 22), "Teh Melati", 243000),
    (date(2026, 11, 15), "Biskuit Cokelat", 32000),
    (date(2026, 11, 4), "Permen Jahe", 85000),
    (date(2026, 11, 4), "Permen Jahe", 174000),
    (date(2026, 11, 1), "Kopi Susu", 91000),
    (date(2026, 11, 14), "Biskuit Cokelat", 113000),
    (date(2026, 11, 2), "Biskuit Cokelat", 228000),
    (date(2026, 11, 19), "Kopi Tubruk", 44000),
    (date(2026, 11, 17), "Biskuit Cokelat", 179000),
    (date(2026, 11, 16), "Teh Melati", 235000),
    (date(2026, 11, 17), "Gula Pasir 1 kg", 51000),
    (date(2026, 11, 8), "Permen Stroberi", 150000),
    (date(2026, 11, 24), "Permen Jahe", 239000),
    (date(2026, 11, 14), "Teh Melati", 249000),
    (date(2026, 11, 19), "Teh Melati", 82000),
    (date(2026, 11, 8), "Permen Mint", 151000),
    (date(2026, 11, 14), "Air Mineral", 62000),
    (date(2026, 11, 12), "Permen Stroberi", 157000),
    (date(2026, 11, 22), "Permen Stroberi", 78000),
    (date(2026, 11, 8), "Permen Mint", 145000),
    (date(2026, 11, 16), "Air Mineral", 115000),
    (date(2026, 11, 26), "Kopi Hitam Sachet", 141000),
    (date(2026, 11, 12), "Air Mineral", 116000),
    (date(2026, 11, 16), "Permen Mint", 250000),
    (date(2026, 11, 28), "Permen Jahe", 195000),
    (date(2026, 11, 23), "Kopi Susu", 10000),
    (date(2026, 11, 2), "Gula Pasir 1 kg", 130000),
    (date(2026, 11, 10), "Teh Melati", 58000),
    (date(2026, 11, 8), "Biskuit Cokelat", 132000),
    (date(2026, 11, 13), "Kopi Tubruk", 176000),
    (date(2026, 11, 19), "Kopi Susu", 68000),
    (date(2026, 11, 25), "Kopi Susu", 205000),
    (date(2026, 11, 19), "Biskuit Cokelat", 110000),
    (date(2026, 11, 15), "Permen Mint", 205000),
    (date(2026, 11, 1), "Gula Pasir 1 kg", 197000),
    (date(2026, 11, 1), "Permen Mint", 195000),
    (date(2026, 11, 1), "Kopi Susu", 15000),
    (date(2026, 11, 12), "Air Mineral", 218000),
    (date(2026, 11, 7), "Kopi Tubruk", 211000),
    (date(2026, 11, 8), "Permen Mint", 183000),
    (date(2026, 11, 18), "Air Mineral", 155000),
    (date(2026, 11, 23), "Gula Pasir 1 kg", 88000),
    (date(2026, 11, 6), "Permen Stroberi", 53000),
    (date(2026, 11, 17), "Air Mineral", 61000),
    (date(2026, 11, 21), "Permen Stroberi", 110000),
    (date(2026, 11, 18), "Permen Stroberi", 61000),
    (date(2026, 11, 18), "Air Mineral", 10000),
    (date(2026, 11, 1), "Kopi Hitam Sachet", 196000),
    (date(2026, 11, 18), "Kopi Susu", 176000),
    (date(2026, 11, 29), "Kopi Susu", 12000),
    (date(2026, 11, 16), "Kopi Tubruk", 34000),
    (date(2026, 11, 21), "Permen Jahe", 57000),
    (date(2026, 11, 27), "Teh Melati", 139000),
    (date(2026, 11, 24), "Kopi Hitam Sachet", 236000),
    (date(2026, 11, 9), "Kopi Susu", 124000),
    (date(2026, 11, 30), "Permen Jahe", 224000),
    (date(2026, 11, 15), "Permen Mint", 204000),
    (date(2026, 11, 30), "Permen Jahe", 152000),
    (date(2026, 11, 26), "Kopi Tubruk", 226000),
    (date(2026, 11, 23), "Biskuit Cokelat", 235000),
    (date(2026, 11, 3), "Kopi Tubruk", 205000),
    (date(2026, 11, 13), "Kopi Tubruk", 223000),
    (date(2026, 11, 29), "Kopi Tubruk", 17000),
    (date(2026, 11, 25), "Kopi Tubruk", 136000),
    (date(2026, 11, 30), "Permen Mint", 84000),
    (date(2026, 11, 17), "Kopi Hitam Sachet", 43000),
    (date(2026, 11, 20), "Kopi Tubruk", 120000),
    (date(2026, 11, 14), "Permen Mint", 65000),
    (date(2026, 11, 25), "Permen Stroberi", 13000),
    (date(2026, 11, 19), "Permen Stroberi", 161000),
    (date(2026, 11, 22), "Kopi Susu", 107000),
    (date(2026, 11, 30), "Permen Stroberi", 127000),
    (date(2026, 11, 8), "Permen Mint", 98000),
    (date(2026, 11, 4), "Kopi Tubruk", 75000),
    (date(2026, 11, 28), "Permen Stroberi", 245000),
    (date(2026, 11, 22), "Biskuit Cokelat", 208000),
    (date(2026, 11, 17), "Teh Melati", 192000),
    (date(2026, 11, 17), "Permen Stroberi", 113000),
    (date(2026, 11, 28), "Permen Stroberi", 98000),
    (date(2026, 11, 20), "Gula Pasir 1 kg", 227000),
]
first, last = 5, 4 + len(rows)
for idx, (tgl, produk, jumlah) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=idx); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=2, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "DD/MM/YYYY"
    c = ds.cell(row=rr, column=3, value=produk); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    c = ds.cell(row=rr, column=4, value=jumlah); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# ---------- Blok Rekap (di bawah tabel) ----------
produk_rekap = sorted({p for _, p, _ in rows})  # urutan abjad, netral
rekap_head_row = last + 2  # baris 106
ds.merge_cells(start_row=rekap_head_row, start_column=1, end_row=rekap_head_row, end_column=4)
c = ds.cell(row=rekap_head_row, column=1, value="Rekap — Total Penjualan per Produk")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[rekap_head_row].height = 20

totals = {}
for _, p, a in rows:
    totals[p] = totals.get(p, 0) + a
terlaris = max(totals, key=totals.get)
rekap_rows = {}
rr = rekap_head_row + 1
for produk in produk_rekap:
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    a = ds.cell(row=rr, column=1, value=produk); a.font = label_font; a.alignment = Alignment(vertical="center")
    b = ds.cell(row=rr, column=4, value=None); b.fill = PatternFill("solid", fgColor=YELLOW); b.border = border
    b.number_format = "#,##0"
    ds.row_dimensions[rr].height = 18
    rekap_rows[produk] = rr
    rr += 1
ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
a = ds.cell(row=rr, column=1, value="Produk Terlaris"); a.font = label_font; a.alignment = Alignment(vertical="center")
b = ds.cell(row=rr, column=4, value=None); b.fill = PatternFill("solid", fgColor=YELLOW); b.border = border
ds.row_dimensions[rr].height = 18
terlaris_row = rr

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:D{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-09",
    "sheets": ["Instruksi", "Transaksi"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-09-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-09",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-09 Office Quest",
    "type": "spreadsheet",
    "total_penjualan_harapan": [
        {"produk": p, "total": totals[p]} for p in produk_rekap
    ],
    "produk_terlaris": terlaris,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(rows)} transaksi, baris {first}..{last}; Rekap baris {rekap_head_row + 1}..{terlaris_row}")
print("Total per produk:", {p: totals[p] for p in produk_rekap})
print("Produk terlaris:", terlaris, totals[terlaris])
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
