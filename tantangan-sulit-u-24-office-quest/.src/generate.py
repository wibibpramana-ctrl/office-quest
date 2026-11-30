#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-24 Office Quest (xlsx).

Pola batch M-02/M-03/M-04 + S-04/U-09/S-13. Generator sekaligus menulis
meta.json dari data yang sama (satu sumber kebenaran); berisi asersi
rancangan (gagal keras bila angka melanggar syarat desain).

Desain angka: HPP kelipatan 9.900 (= 5 x 1.980, sekaligus kelipatan 100)
supaya ketiga harga minimum bilangan bulat:
  Harga Min Toko       = HPP / 0,80 = HPP x 5/4
  Harga Min Marketplace = HPP / 0,72 = HPP x 25/18
  Harga Min Reseller   = HPP / 0,55 = HPP x 20/11
"""
import json
import math
import os
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-24-office-quest.xlsx")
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

# ---------- Data (nama, HPP, harga jual saat ini) ----------
PRODUK = [
    ("Keripik Singkong Balado", 9900, 20000),
    ("Kopi Bubuk Robusta 250g", 19800, 25000),
    ("Teh Melati Sachet", 29700, 35000),
    ("Gula Aren Cair 500 ml", 39600, 60000),
    ("Biskuit Kelapa", 49500, 65000),
    ("Sambal Terasi Botol", 59400, 85000),
    ("Kerupuk Udang", 69300, 80000),
    ("Cokelat Batangan", 79200, 120000),
    ("Mie Instan Goreng", 89100, 115000),
    ("Minyak Goreng 1 L", 99000, 150000),
    ("Sirup Cocopandan", 108900, 210000),
    ("Abon Sapi", 118800, 140000),
]

# ---------- Hitung jawaban harapan + asersi desain ----------
produk_harapan = []
di_bawah = {"toko": 0, "marketplace": 0, "reseller": 0}
ok_ketiga = 0
bawah_ketiga = 0
for nama, hpp, harga in PRODUK:
    assert hpp % 9900 == 0, f"HPP {nama} bukan kelipatan 9.900"
    assert hpp % 100 == 0 and harga % 100 == 0, f"{nama}: HPP/harga bukan kelipatan 100"
    min_toko = Fraction(hpp) * Fraction(5, 4)       # HPP / 0,80
    min_mp = Fraction(hpp) * Fraction(25, 18)       # HPP / 0,72
    min_res = Fraction(hpp) * Fraction(20, 11)      # HPP / 0,55
    assert min_toko.denominator == 1, f"{nama}: Harga Min Toko tidak bulat"
    assert min_mp.denominator == 1, f"{nama}: Harga Min Marketplace tidak bulat"
    assert min_res.denominator == 1, f"{nama}: Harga Min Reseller tidak bulat"
    assert harga not in (min_toko, min_mp, min_res), \
        f"{nama}: harga jual tepat sama dengan salah satu Harga Min"
    status = []
    for mnt, kunci in ((min_toko, "toko"), (min_mp, "marketplace"), (min_res, "reseller")):
        s = "Di bawah minimum" if harga < mnt else "OK"
        status.append(s)
        if s == "Di bawah minimum":
            di_bawah[kunci] += 1
    if all(s == "OK" for s in status):
        ok_ketiga += 1
    if all(s == "Di bawah minimum" for s in status):
        bawah_ketiga += 1
    produk_harapan.append({
        "produk": nama,
        "hpp": hpp,
        "harga_jual": harga,
        "harga_min_toko": int(min_toko),
        "harga_min_marketplace": int(min_mp),
        "harga_min_reseller": int(min_res),
        "status_toko": status[0],
        "status_marketplace": status[1],
        "status_reseller": status[2],
    })

assert di_bawah["toko"] >= 1, "harus ada >= 1 produk di bawah minimum Toko"
assert di_bawah["marketplace"] >= 2, "harus ada >= 2 produk di bawah minimum Marketplace"
assert di_bawah["reseller"] >= 2, "harus ada >= 2 produk di bawah minimum Reseller"
assert ok_ketiga >= 1, "harus ada >= 1 produk OK di ketiga kanal"
assert bawah_ketiga >= 1, "harus ada >= 1 produk di bawah minimum di ketiga kanal"
assert len({p[0] for p in PRODUK}) == 12, "nama produk harus unik"

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-24 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, lebar_kolom=125):
    """Tinggi baris dari panjang teks (pelajaran U-13): ~125 karakter/baris."""
    baris = max(1, math.ceil(len(teks) / lebar_kolom))
    return max(28, baris * 15 + 4)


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
c = ws["A1"]; c.value = "U-24 — Harga Jual per Kanal Penjualan"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-24"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Rina"),
    ("Jenis", "Keuangan & Anggaran — studi kasus omnichannel"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Margin dihitung dari harga jual, bukan dari HPP — kesalahan paling umum di kasus ini."),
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
c = ws.cell(row=r, column=1, value="Produsen makanan menjual produk yang sama lewat tiga kanal: toko sendiri, marketplace, dan reseller. Tiap kanal potongannya berbeda — marketplace 8%, reseller 25%, toko sendiri 0% — jadi satu harga jual untuk semua kanal membuat dua kanal rugi. Rina minta dihitung harga jual minimum tiap kanal supaya tiap kanal tetap untung dengan target margin 20% dari harga jual.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Isi Harga Min Toko Sendiri tiap produk = HPP ÷ (1 − 0% − 20%) = HPP ÷ 0,80 — contoh untuk baris pertama (HPP di C5): =C5/(1-0%-20%).",
    "2.  Isi Harga Min Marketplace tiap produk = HPP ÷ (1 − 8% − 20%) = HPP ÷ 0,72 — contoh: =C5/(1-8%-20%).",
    "3.  Isi Harga Min Reseller tiap produk = HPP ÷ (1 − 25% − 20%) = HPP ÷ 0,55 — contoh: =C5/(1-25%-20%).",
    "4.  PERHATIAN: margin 20% dihitung dari HARGA JUAL, bukan dari HPP — rumusnya PEMBAGIAN (HPP ÷ sisa), bukan perkalian HPP × (1 + potongan + 20%); pemain yang memakai perkalian akan mendapat harga minimum terlalu rendah dan salah menandai produk.",
    "5.  Isi Status tiap kanal dengan IF: Harga Jual Saat Ini < Harga Min = “Di bawah minimum”, ≥ Harga Min = “OK” — contoh untuk Toko (baris 5): =IF(D5<E5,\"Di bawah minimum\",\"OK\"); untuk Marketplace: =IF(D5<F5,\"Di bawah minimum\",\"OK\"); untuk Reseller: =IF(D5<G5,\"Di bawah minimum\",\"OK\").",
    "6.  Isi blok Rekap di bawah tabel dengan COUNTIF tiap kanal — contoh untuk Toko: =COUNTIF(H5:H16,\"Di bawah minimum\"); Marketplace: =COUNTIF(I5:I16,\"Di bawah minimum\"); Reseller: =COUNTIF(J5:J16,\"Di bawah minimum\"). Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = tinggi_teks(s); r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah ketiga Harga Min tiap produk (harus sama dengan HPP ÷ (1 − potongan − 20%)), ketiga Status tiap produk (Harga Jual Saat Ini < Harga Min = “Di bawah minimum”, ≥ Harga Min = “OK”), dan ketiga hitungan di blok Rekap (COUNTIF Status “Di bawah minimum”). Satu sel salah mengurangi skor; syarat lulus skor ≥ 80.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Harga per Kanal ----------
ds = wb.create_sheet("Harga per Kanal")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [6, 28, 18, 20, 20, 20, 20, 20, 20, 20]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:J1")
c = ds["A1"]; c.value = "Harga Jual per Kanal Penjualan"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:J2")
c = ds["A2"]; c.value = "U-24  •  Harga Jual per Kanal Penjualan  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:J3")
c = ds["A3"]; c.value = "Isi sel kuning: Harga Min tiap kanal dengan HPP ÷ (1 − potongan − 20%), Status dengan IF, dan Rekap dengan COUNTIF. Margin 20% dihitung dari harga jual, bukan dari HPP."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

headers = ["No", "Produk", "HPP per Unit (Rp)", "Harga Jual Saat Ini (Rp)",
           "Harga Min Toko Sendiri (Rp)", "Harga Min Marketplace (Rp)",
           "Harga Min Reseller (Rp)", "Status Toko", "Status Marketplace",
           "Status Reseller"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 36

FIRST = 5
LAST = FIRST + len(PRODUK) - 1  # 16
for idx, (nama, hpp, harga) in enumerate(PRODUK, 1):
    row = FIRST + idx - 1
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 1 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=row, column=1, value=idx); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(horizontal="center", vertical="center")
    c = ds.cell(row=row, column=2, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col, v in ((3, hpp), (4, harga)):
        c = ds.cell(row=row, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.number_format = "#,##0"; c.alignment = Alignment(horizontal="right", vertical="center")
    # Sel jawaban: kosong, kuning — diisi pemain.
    for col, fmt in ((5, "#,##0"), (6, "#,##0"), (7, "#,##0"), (8, None), (9, None), (10, None)):
        c = ds.cell(row=row, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        if fmt:
            c.number_format = fmt
    ds.row_dimensions[row].height = 16

# ---------- Blok Rekap ----------
# Baris 17 kosong pemisah, heading 18, jawaban 19-21.
# Label digabung A:G; sel jawaban di kolom Status yang dihitungnya
# (H = Toko, I = Marketplace, J = Reseller).
ds.merge_cells(start_row=18, start_column=1, end_row=18, end_column=10)
c = ds.cell(row=18, column=1, value="Rekap — Produk di Bawah Harga Minimum per Kanal")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[18].height = 20

rekap = [
    ("Jumlah Produk Di Bawah Minimum — Toko Sendiri", 8),
    ("Jumlah Produk Di Bawah Minimum — Marketplace", 9),
    ("Jumlah Produk Di Bawah Minimum — Reseller", 10),
]
for j, (label, col_jawab) in enumerate(rekap):
    rr = 19 + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=7)
    c = ds.cell(row=rr, column=1, value=label); c.font = label_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 8):
        cc = ds.cell(row=rr, column=col); cc.fill = fill; cc.border = border
    c = ds.cell(row=rr, column=col_jawab, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:J{LAST}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "di_bawah_minimum": di_bawah,
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-24",
    "produk_harapan": produk_harapan,
    "sheets": ["Instruksi", "Harga per Kanal"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-24-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-24",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-24 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

print(f"Rows: {len(PRODUK)} produk, baris {FIRST}..{LAST}; Rekap baris 19..21")
print("Di bawah minimum:", di_bawah, "| OK ketiga kanal:", ok_ketiga, "| di bawah minimum ketiga kanal:", bawah_ketiga)
wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
