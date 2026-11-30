#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-23 Office Quest (xlsx)."""
import json
import os
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-23-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-23 Office Quest"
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
c = ws["A1"]; c.value = "S-23 — Penjualan Franchise Minuman per Outlet"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-23"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Rina"),
    ("Jenis", "Rekap & Laporan"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Satu tabel ringkasan yang langsung dipakai untuk keputusan bisnis."),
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
c = ws.cell(row=r, column=1, value="Pemilik franchise minuman punya 6 outlet dan royalti 4% dari penjualan kotor. Ia ingin tahu outlet mana yang paling menguntungkan setelah royalti dan sewa — datanya penjualan harian 10 hari kerja, 2–13 November 2026.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cPenjualan Outlet\u201d. Di sana ada 60 baris penjualan harian (baris 5 sampai baris 64): 10 hari kerja \u00d7 6 outlet, dengan kolom Tanggal, Outlet, dan Penjualan (Rp).",
    "2.  Di bawah tabel ada blok \u201cRingkasan\u201d (6 outlet, urut abjad). Isi sel kuning \u201cPenjualan Kotor\u201d untuk tiap outlet dengan rumus SUMIF \u2014 contoh untuk outlet pertama: =SUMIF($B$5:$B$64;\"Outlet Gajah Mada\";$C$5:$C$64). Salin polanya ke outlet lain, ganti nama outletnya saja.",
    "3.  Isi sel kuning \u201cRoyalti 4%\u201d dengan 4% \u00d7 Penjualan Kotor \u2014 contoh baris pertama: =B68*4%. Lalu isi sel kuning \u201cLaba Bersih\u201d dengan Penjualan Kotor \u2212 Royalti \u2212 Sewa \u2014 contoh baris pertama: =B68-C68-D68. Kolom Sewa sudah terisi (sewa tetap tiap outlet, berbeda-beda), jangan diubah.",
    "4.  Di bawah Ringkasan, isi baris \u201cOutlet Laba Tertinggi\u201d dan \u201cOutlet Laba Terendah\u201d dengan MENULIS nama outletnya sebagai teks, bukan rumus. Laba bisa negatif (rugi) \u2014 itu jawaban yang sah; \u201cterendah\u201d artinya laba paling kecil, termasuk bila negatif. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok Ringkasan \u2014 tiap Penjualan Kotor harus sama dengan jumlah kolom Penjualan (Rp) untuk outlet itu dan ditulis sebagai rumus SUMIF (bukan angka ketikan), Royalti harus 4% \u00d7 Penjualan Kotor, Laba Bersih harus Penjualan Kotor \u2212 Royalti \u2212 Sewa, dan Outlet Laba Tertinggi/Terendah harus nama outlet yang benar. Satu baris salah mengurangi skor. Perhatian: sewa Outlet Tebet paling mahal (Rp5.000.000) padahal penjualannya paling kecil \u2014 rugi itu mungkin, jangan dipaksakan jadi untung.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Penjualan Outlet ----------
ds = wb.create_sheet("Penjualan Outlet")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [20, 28, 18, 18, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "Penjualan Harian Franchise Minuman — 2–13 November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "S-23  •  Penjualan Franchise Minuman per Outlet  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Jangan mengubah data penjualan. Jawaban diisi pada sel kuning di blok Ringkasan di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Tanggal", "Outlet", "Penjualan (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# 60 baris: 10 hari kerja (2-13 Nov 2026, Senin-Jumat) x 6 outlet, urut kronologis,
# tiap tanggal 6 outlet urut abjad. Penjualan kelipatan 10.000, 500.000-3.000.000.
# Kotor harapan per outlet (semua laba bersih berbeda; Tebet rugi):
# Sudirman 25.420.000, Thamrin 21.190.000, Senayan 16.830.000,
# Kuningan 12.730.000, Gajah Mada 9.690.000, Tebet 5.070.000.
harian = {
    "Outlet Gajah Mada": [1180000, 930000, 1060000, 880000, 1120000, 900000, 1060000, 750000, 1000000, 810000],
    "Outlet Kuningan": [1020000, 1370000, 1230000, 1420000, 1110000, 1390000, 1130000, 1470000, 1230000, 1360000],
    "Outlet Senayan": [1410000, 1720000, 1800000, 1860000, 1670000, 1620000, 1890000, 1430000, 1530000, 1900000],
    "Outlet Sudirman": [2570000, 2300000, 2220000, 2590000, 2740000, 2680000, 2870000, 2650000, 2360000, 2440000],
    "Outlet Tebet": [500000, 510000, 500000, 520000, 500000, 500000, 530000, 500000, 510000, 500000],
    "Outlet Thamrin": [2140000, 2360000, 1810000, 2080000, 2380000, 1830000, 1930000, 1900000, 2430000, 2330000],
}
sewa = {
    "Outlet Gajah Mada": 2800000,
    "Outlet Kuningan": 3400000,
    "Outlet Senayan": 3800000,
    "Outlet Sudirman": 4600000,
    "Outlet Tebet": 5000000,
    "Outlet Thamrin": 4200000,
}
outlet_urut = sorted(harian)  # urut abjad
tanggal_kerja = [date(2026, 11, d) for d in (2, 3, 4, 5, 6, 9, 10, 11, 12, 13)]

rows = []
for i, tgl in enumerate(tanggal_kerja):
    for outlet in outlet_urut:
        rows.append((tgl, outlet, harian[outlet][i]))

first, last = 5, 4 + len(rows)
for idx, (tgl, outlet, jumlah) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "DD/MM/YYYY"
    c = ds.cell(row=rr, column=2, value=outlet); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    c = ds.cell(row=rr, column=3, value=jumlah); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# ---------- Blok Ringkasan (di bawah tabel) ----------
rekap_head_row = last + 2  # baris 66
ds.merge_cells(start_row=rekap_head_row, start_column=1, end_row=rekap_head_row, end_column=5)
c = ds.cell(row=rekap_head_row, column=1, value="Ringkasan — Laba per Outlet")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[rekap_head_row].height = 20

rekap_header_row = rekap_head_row + 1  # baris 67
rekap_headers = ["Outlet", "Penjualan Kotor (Rp)", "Royalti 4% (Rp)", "Sewa (Rp)", "Laba Bersih (Rp)"]
for i, h in enumerate(rekap_headers, 1):
    c = ds.cell(row=rekap_header_row, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[rekap_header_row].height = 22

ringkasan = []
rr = rekap_header_row + 1  # baris 68
for outlet in outlet_urut:
    kotor = sum(harian[outlet])
    royalti = kotor * 4 // 100
    laba = kotor - royalti - sewa[outlet]
    ringkasan.append({"outlet": outlet, "penjualan_kotor": kotor, "royalti": royalti,
                      "sewa": sewa[outlet], "laba_bersih": laba})
    fill = PatternFill("solid", fgColor=CREAM) if (rr % 2 == 0) else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=outlet); c.font = label_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    for col in (2, 3, 5):
        b = ds.cell(row=rr, column=col, value=None); b.fill = PatternFill("solid", fgColor=YELLOW); b.border = border
        b.number_format = "#,##0"
    d = ds.cell(row=rr, column=4, value=sewa[outlet]); d.font = body_font; d.fill = fill; d.border = border
    d.alignment = Alignment(vertical="center", horizontal="center"); d.number_format = "#,##0"
    ds.row_dimensions[rr].height = 18
    rr += 1
rekap_last = rr - 1  # baris 73

tertinggi = max(ringkasan, key=lambda e: e["laba_bersih"])["outlet"]
terendah = min(ringkasan, key=lambda e: e["laba_bersih"])["outlet"]

# ---------- Dua baris jawaban teks ----------
rr = rekap_last + 2  # baris 75
for label in ("Outlet Laba Tertinggi", "Outlet Laba Terendah"):
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    a = ds.cell(row=rr, column=1, value=label); a.font = label_font; a.alignment = Alignment(vertical="center")
    ds.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=5)
    b = ds.cell(row=rr, column=4, value=None); b.fill = PatternFill("solid", fgColor=YELLOW); b.border = border
    ds.row_dimensions[rr].height = 18
    rr += 1

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:C{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-23",
    "sheets": ["Instruksi", "Penjualan Outlet"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-23-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-23",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-23 Office Quest",
    "type": "spreadsheet",
    "ringkasan_harapan": ringkasan,
    "outlet_laba_tertinggi": tertinggi,
    "outlet_laba_terendah": terendah,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(rows)} penjualan harian, baris {first}..{last}; Rekap baris {rekap_header_row + 1}..{rekap_last}")
for e in ringkasan:
    print(f"  {e['outlet']}: kotor={e['penjualan_kotor']:,} royalti={e['royalti']:,} sewa={e['sewa']:,} laba={e['laba_bersih']:,}")
print("Tertinggi:", tertinggi, "| Terendah:", terendah)
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
