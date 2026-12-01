#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-06 Office Quest (xlsx).

Desain angka (satu sumber kebenaran; asersi di bawah gagal keras bila dilanggar):
- Biaya produksi per unit Rp50.000 = Bahan Baku 25.000 + Tenaga Kerja 15.000
  + Overhead 10.000. Volume produksi 10.000 unit/tahun; internal 8.000 unit;
  eksternal 2.000 unit; harga jual eksternal (harga pasar) Rp80.000/unit.
- Biaya perakitan Rp30.000/unit; harga jual produk akhir Rp150.000/unit;
  volume penjualan akhir 8.000 unit (satu komponen per produk akhir).
- Margin skenario B: 20% di atas biaya.
- Skenario A (Berbasis Biaya): HT 50.000; laba Produksi 60.000.000 (SELURUHNYA
  dari penjualan eksternal — transfer internal 8.000 x (50.000-50.000) = 0);
  laba Perakitan 560.000.000; total 620.000.000.
- Skenario B (Biaya Plus Margin): HT 60.000; laba Produksi 140.000.000;
  laba Perakitan 480.000.000; total 620.000.000.
- Skenario C (Harga Pasar): HT 80.000; laba Produksi 300.000.000;
  laba Perakitan 320.000.000; total 620.000.000.
- Laba Total Perusahaan SAMA PERSIS di ketiga skenario (pembuktian 0 dan 0);
  yang berpindah hanya laba antar divisi. Semua nilai kelipatan Rp1.000.000
  (harga per unit kelipatan Rp10.000); semua laba positif.
- Rekomendasi: "C" (Harga Pasar) — ada penjualan eksternal aktif yang
  membuktikan harga pasar komponen Rp80.000/unit.
"""
import json
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-06-office-quest.xlsx")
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
money_fmt = "#,##0"
pct_fmt = "0%"

# ---------------- Desain (satu sumber kebenaran) ----------------
BAHAN_BAKU = 25_000
TENAGA_KERJA = 15_000
OVERHEAD = 10_000
BIAYA_PER_UNIT = BAHAN_BAKU + TENAGA_KERJA + OVERHEAD  # 50.000
VOL_PRODUKSI = 10_000
VOL_INTERNAL = 8_000
VOL_EKSTERNAL = 2_000
HARGA_EKSTERNAL = 80_000
BIAYA_RAKIT_PER_UNIT = 30_000
HARGA_AKHIR = 150_000
VOL_AKHIR = 8_000
MARGIN_B = Fraction(20, 100)

SKENARIO = {
    "a": {"label": "A — Berbasis Biaya", "singkat": "A", "harga_transfer": BIAYA_PER_UNIT},
    "b": {"label": "B — Biaya Plus Margin", "singkat": "B",
          "harga_transfer": int(BIAYA_PER_UNIT * (1 + MARGIN_B))},
    "c": {"label": "C — Harga Pasar", "singkat": "C", "harga_transfer": HARGA_EKSTERNAL},
}
URUTAN = ["a", "b", "c"]


def hitung(ht):
    pend_prod = VOL_INTERNAL * ht + VOL_EKSTERNAL * HARGA_EKSTERNAL
    biaya_prod = VOL_PRODUKSI * BIAYA_PER_UNIT
    laba_prod = pend_prod - biaya_prod
    pend_rakit = VOL_AKHIR * HARGA_AKHIR
    biaya_rakit = VOL_INTERNAL * ht + VOL_AKHIR * BIAYA_RAKIT_PER_UNIT
    laba_rakit = pend_rakit - biaya_rakit
    return {
        "harga_transfer": ht,
        "pendapatan_produksi": pend_prod,
        "biaya_produksi": biaya_prod,
        "laba_produksi": laba_prod,
        "pendapatan_perakitan": pend_rakit,
        "biaya_perakitan": biaya_rakit,
        "laba_perakitan": laba_rakit,
        "laba_total": laba_prod + laba_rakit,
    }


HARAPAN = {k: hitung(SKENARIO[k]["harga_transfer"]) for k in URUTAN}

# ---------------- Asersi rancangan ----------------
assert BIAYA_PER_UNIT == 50_000
assert VOL_INTERNAL + VOL_EKSTERNAL == VOL_PRODUKSI
assert VOL_AKHIR == VOL_INTERNAL
assert len({HARAPAN[k]["laba_total"] for k in URUTAN}) == 1, "laba total harus sama di 3 skenario"
assert HARAPAN["a"]["laba_produksi"] < HARAPAN["b"]["laba_produksi"] < HARAPAN["c"]["laba_produksi"]
assert HARAPAN["a"]["laba_perakitan"] > HARAPAN["b"]["laba_perakitan"] > HARAPAN["c"]["laba_perakitan"]
assert VOL_INTERNAL * (SKENARIO["a"]["harga_transfer"] - BIAYA_PER_UNIT) == 0
for k in URUTAN:
    for key, v in HARAPAN[k].items():
        # harga_transfer = harga per unit (kelipatan 10.000); sisanya total uang (kelipatan 1.000.000)
        if key == "harga_transfer":
            assert v % 10_000 == 0, f"{k}: {v} bukan kelipatan 10.000"
        else:
            assert v % 1_000_000 == 0, f"{k}: {v} bukan kelipatan 1.000.000"
    assert HARAPAN[k]["laba_produksi"] > 0 and HARAPAN[k]["laba_perakitan"] > 0 and HARAPAN[k]["laba_total"] > 0

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-06 Office Quest"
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
c = ws["A1"]; c.value = "X-06 — Alokasi Biaya Antar Divisi dan Harga Transfer Internal"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-06"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Dito"),
    ("Jenis", "Studi Kasus — Akuntansi Manajemen"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 80, termasuk rekomendasi yang konsisten dengan tabelnya"),
    ("Perkiraan", "Kesimpulan terpentingnya — laba perusahaan tetap, yang berpindah hanya laba antar divisi — harus terbukti dari angka."),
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
c = ws.cell(row=r, column=1, value="Perusahaan punya divisi produksi yang \u201cmenjual\u201d komponen ke divisi perakitan. Harga transfer internalnya dipersengketakan: divisi produksi merasa terlalu murah, divisi perakitan merasa terlalu mahal, dan laba kedua divisi jadi tidak bisa dinilai adil.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cData Biaya & Volume\u201d. Datanya sudah terisi: biaya produksi Rp50.000 per unit (Bahan Baku 25.000 + Tenaga Kerja 15.000 + Overhead 10.000), volume produksi 10.000 unit per tahun (8.000 unit ke Divisi Perakitan, 2.000 unit ke luar), harga jual eksternal Rp80.000 per unit, biaya perakitan Rp30.000 per unit, harga jual produk akhir Rp150.000 per unit, volume penjualan akhir 8.000 unit, dan margin skenario B 20%.",
    "2.  Buka sheet \u201cPerbandingan Skenario\u201d. Isi Harga Transfer per Unit tiap skenario (baris 5, sel kuning): A = biaya produksi per unit \u2014 contoh: ='Data Biaya & Volume'!B9. B = biaya \u00d7 (1 + margin) \u2014 contoh: ='Data Biaya & Volume'!B9*(1+'Data Biaya & Volume'!B19). C = harga jual eksternal (harga pasar) \u2014 contoh: ='Data Biaya & Volume'!B13.",
    "3.  Isi Pendapatan Produksi (baris 6) = (internal \u00d7 Harga Transfer) + (eksternal \u00d7 Harga Jual Eksternal) \u2014 contoh skenario A: ='Data Biaya & Volume'!$B$11*B5+'Data Biaya & Volume'!$B$12*'Data Biaya & Volume'!$B$13. Isi Biaya Produksi (baris 7) = volume produksi \u00d7 biaya per unit \u2014 contoh: ='Data Biaya & Volume'!$B$10*'Data Biaya & Volume'!$B$9. Isi Laba Produksi (baris 8) = Pendapatan \u2212 Biaya \u2014 contoh: =B6-B7.",
    "4.  Isi Pendapatan Perakitan (baris 9) = volume akhir \u00d7 harga jual akhir \u2014 contoh: ='Data Biaya & Volume'!$B$17*'Data Biaya & Volume'!$B$16. Isi Biaya Perakitan (baris 10) = (internal \u00d7 Harga Transfer) + (volume akhir \u00d7 biaya perakitan) \u2014 contoh skenario A: ='Data Biaya & Volume'!$B$11*B5+'Data Biaya & Volume'!$B$17*'Data Biaya & Volume'!$B$15. Isi Laba Perakitan (baris 11) = Pendapatan \u2212 Biaya \u2014 contoh: =B9-B10. Isi Laba Total Perusahaan (baris 12) = Laba Produksi + Laba Perakitan \u2014 contoh: =B8+B11.",
    "5.  Isi blok Pembuktian (baris 15\u201316): Selisih Laba Total (A \u2212 B) \u2014 contoh: =B12-C12 \u2014 dan Selisih Laba Total (A \u2212 C) \u2014 contoh: =B12-D12. Keduanya HARUS 0; bila tidak 0, ada yang salah hitung, karena harga transfer hanya memindahkan laba antar divisi, bukan menciptakan atau menghilangkan laba perusahaan.",
    "6.  Tulis Rekomendasi (baris 19\u201320): pilih skenario yang paling adil \u2014 yang harga transfernya mencerminkan nilai pasar komponen, karena ada penjualan eksternal yang membuktikan harga pasarnya (Divisi Produksi menjual komponen yang sama ke luar di harga itu). Tulis Alasan dengan menyebut angka dari tabel, misalnya laba Produksi di skenario A dibanding skenario C dan apa artinya bagi kedua divisi.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    lines = max(1, -(-len(s) // 125))
    ws.row_dimensions[r].height = 15 * lines + 4
    r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah seluruh sel kuning \u2014 Harga Transfer, Pendapatan Produksi, Biaya Produksi, Laba Produksi, Pendapatan Perakitan, Biaya Perakitan, Laba Perakitan, dan Laba Total Perusahaan per skenario; Selisih Laba Total (A \u2212 B) dan (A \u2212 C) di blok Pembuktian; serta Skenario yang direkomendasikan dan Alasan. Laba Total Perusahaan harus sama di ketiga skenario. Rekomendasi harus konsisten dengan tabelnya. Satu sel salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Biaya & Volume ----------
ds = wb.create_sheet("Data Biaya & Volume")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:3"
for col, w in zip("ABC", [46, 20, 46]):
    ds.column_dimensions[col].width = w

ds.merge_cells("A1:C1")
c = ds["A1"]; c.value = "Data Biaya & Volume — Divisi Produksi dan Divisi Perakitan"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:C2")
c = ds["A2"]; c.value = "X-06  •  Alokasi Biaya Antar Divisi dan Harga Transfer Internal  •  Pemberi: Dito"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:C3")
c = ds["A3"]; c.value = "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk menghitung sheet \u201cPerbandingan Skenario\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

for col, h in enumerate(["Item", "Nilai", "Keterangan"], 1):
    c = ds.cell(row=4, column=col, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22


def seksi(baris, judul):
    ds.merge_cells(start_row=baris, start_column=1, end_row=baris, end_column=3)
    c = ds.cell(row=baris, column=1, value=judul); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center
    ds.row_dimensions[baris].height = 22


def baris_data(baris, label, nilai, ket, fmt=money_fmt, tebal=False):
    fill = PatternFill("solid", fgColor=CREAM) if baris % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    f_label = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    f_nilai = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    a = ds.cell(row=baris, column=1, value=label); a.font = f_label; a.fill = fill; a.border = border
    a.alignment = Alignment(vertical="center")
    b = ds.cell(row=baris, column=2, value=nilai); b.font = f_nilai; b.fill = fill; b.border = border
    b.alignment = Alignment(horizontal="right", vertical="center"); b.number_format = fmt
    d = ds.cell(row=baris, column=3, value=ket); d.font = body_font; d.fill = fill; d.border = border
    d.alignment = Alignment(vertical="center")
    ds.row_dimensions[baris].height = 16


seksi(5, "Divisi Produksi — Komponen")
baris_data(6, "Bahan Baku per unit", BAHAN_BAKU, "per unit komponen")
baris_data(7, "Tenaga Kerja per unit", TENAGA_KERJA, "per unit komponen")
baris_data(8, "Overhead per unit", OVERHEAD, "per unit komponen")
baris_data(9, "Biaya produksi per unit", BIAYA_PER_UNIT, "Bahan Baku + Tenaga Kerja + Overhead", tebal=True)
baris_data(10, "Volume produksi per tahun", VOL_PRODUKSI, "unit per tahun", fmt="0")
baris_data(11, "Volume dijual ke Divisi Perakitan (internal)", VOL_INTERNAL, "unit per tahun", fmt="0")
baris_data(12, "Volume dijual ke luar (eksternal)", VOL_EKSTERNAL, "unit per tahun", fmt="0")
baris_data(13, "Harga jual eksternal per unit (harga pasar)", HARGA_EKSTERNAL, "per unit komponen")
seksi(14, "Divisi Perakitan — Produk Akhir")
baris_data(15, "Biaya perakitan per unit", BIAYA_RAKIT_PER_UNIT, "per unit produk akhir, di luar harga komponen")
baris_data(16, "Harga jual produk akhir per unit", HARGA_AKHIR, "per unit produk akhir")
baris_data(17, "Volume penjualan akhir per tahun", VOL_AKHIR, "unit per tahun; satu komponen per produk akhir", fmt="0")
seksi(18, "Skenario B — Biaya Plus Margin")
baris_data(19, "Margin di atas biaya", 0.20, "Harga Transfer B = Biaya \u00d7 (1 + 20%)", fmt=pct_fmt)

ds.freeze_panes = "A5"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Perbandingan Skenario ----------
ps = wb.create_sheet("Perbandingan Skenario")
ps.sheet_properties.pageSetUpPr.fitToPage = True
ps.page_setup.orientation = "landscape"; ps.page_setup.paperSize = ps.PAPERSIZE_A4
ps.page_setup.fitToWidth = 1; ps.page_setup.fitToHeight = 1
ps.print_title_rows = "1:3"
for col, w in zip("ABCD", [40, 24, 24, 24]):
    ps.column_dimensions[col].width = w

ps.merge_cells("A1:D1")
c = ps["A1"]; c.value = "Perbandingan Skenario — Harga Transfer Internal"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ps.row_dimensions[1].height = 30
ps.merge_cells("A2:D2")
c = ps["A2"]; c.value = "X-06  •  Alokasi Biaya Antar Divisi dan Harga Transfer Internal  •  Pemberi: Dito"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ps.row_dimensions[2].height = 18
ps.merge_cells("A3:D3")
c = ps["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Jangan mengetik angka manual."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ps.row_dimensions[3].height = 18

headers = ["Uraian", "A — Berbasis Biaya", "B — Biaya Plus Margin", "C — Harga Pasar"]
for i, h in enumerate(headers, 1):
    c = ps.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ps.row_dimensions[4].height = 32

BARIS = [
    ("Harga Transfer per Unit (Rp)", False),
    ("Pendapatan Produksi (Rp)", False),
    ("Biaya Produksi (Rp)", False),
    ("Laba Produksi (Rp)", False),
    ("Pendapatan Perakitan (Rp)", False),
    ("Biaya Perakitan (Rp)", False),
    ("Laba Perakitan (Rp)", False),
    ("Laba Total Perusahaan (Rp)", True),
]
yfill = PatternFill("solid", fgColor=YELLOW)
for idx, (label, tebal) in enumerate(BARIS):
    rr = 5 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    a = ps.cell(row=rr, column=1, value=label)
    a.font = Font(name="Calibri", size=11, bold=tebal, color=BLACK); a.fill = fill; a.border = border
    a.alignment = Alignment(vertical="center")
    for col in (2, 3, 4):
        c = ps.cell(row=rr, column=col, value=None)
        c.fill = yfill; c.border = border; c.number_format = money_fmt
        c.font = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
        c.alignment = Alignment(horizontal="right", vertical="center")
    ps.row_dimensions[rr].height = 16

# --- Blok Pembuktian (baris 14-16) ---
ps.merge_cells("A14:D14")
c = ps["A14"]; c.value = "Pembuktian"; c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center
ps.row_dimensions[14].height = 22
for rr, label in ((15, "Selisih Laba Total (A \u2212 B)"), (16, "Selisih Laba Total (A \u2212 C)")):
    a = ps.cell(row=rr, column=1, value=label); a.font = label_font
    a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center"); a.border = border
    ps.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=4)
    c = ps.cell(row=rr, column=2, value=None); c.fill = yfill; c.border = border
    c.number_format = money_fmt; c.font = body_font
    c.alignment = Alignment(horizontal="right", vertical="center")
    ps.row_dimensions[rr].height = 16

# --- Blok Rekomendasi (baris 18-20) ---
ps.merge_cells("A18:D18")
c = ps["A18"]; c.value = "Rekomendasi"; c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center
ps.row_dimensions[18].height = 22
ps.merge_cells("A19:B19")
a = ps.cell(row=19, column=1, value="Skenario yang direkomendasikan"); a.font = label_font
a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center"); a.border = border
ps.merge_cells("C19:D19")
c = ps.cell(row=19, column=3, value=None); c.fill = yfill; c.border = border
c.font = Font(name="Calibri", size=12, bold=True, color=BLACK)
c.alignment = Alignment(horizontal="center", vertical="center")
ps.row_dimensions[19].height = 20
ps.merge_cells("A20:B20")
a = ps.cell(row=20, column=1, value="Alasan"); a.font = label_font
a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="top"); a.border = border
ps.merge_cells("C20:D20")
c = ps.cell(row=20, column=3, value=None); c.fill = yfill; c.border = border
c.font = body_font; c.alignment = wrap
ps.row_dimensions[20].height = 64

ps.freeze_panes = "A5"
ps.sheet_properties.pageSetUpPr.fitToPage = True

wb.save(OUT)
print("Saved:", OUT)
for k in URUTAN:
    h = HARAPAN[k]
    print(f"{k.upper()}: HT={h['harga_transfer']:,} labaProd={h['laba_produksi']:,} "
          f"labaRakit={h['laba_perakitan']:,} total={h['laba_total']:,}")

# ---------------- meta.json ----------------
def fmt_rp(n):
    return "Rp" + f"{abs(n):,}".replace(",", ".")


def fmt_jumlah(n):
    return f"{n:,}".replace(",", ".")


alasan = (
    "C, karena harga transfernya sama dengan harga pasar komponen "
    f"({fmt_rp(HARGA_EKSTERNAL)} per unit) yang terbukti dari penjualan eksternal "
    f"{fmt_jumlah(VOL_EKSTERNAL)} unit di harga yang sama; di bawah skenario A divisi Produksi "
    f"hampir tidak untung dari transfer internal (laba Produksi hanya "
    f"{fmt_rp(HARAPAN['a']['laba_produksi'])}, seluruhnya dari penjualan eksternal), "
    f"sedangkan di bawah C laba Produksi {fmt_rp(HARAPAN['c']['laba_produksi'])} dan "
    f"laba Perakitan {fmt_rp(HARAPAN['c']['laba_perakitan'])} — kedua divisi sama-sama "
    f"mendapat margin yang wajar, dan laba total perusahaan tetap "
    f"{fmt_rp(HARAPAN['a']['laba_total'])}."
)
meta = {
    "alasan_harapan": alasan,
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-06",
    "pembuktian": {"selisih_a_b": 0, "selisih_a_c": 0},
    "rekomendasi": "C",
    "sheets": ["Instruksi", "Data Biaya & Volume", "Perbandingan Skenario"],
    "skenario_harapan": {
        k: {
            "biaya_perakitan": HARAPAN[k]["biaya_perakitan"],
            "biaya_produksi": HARAPAN[k]["biaya_produksi"],
            "harga_transfer": HARAPAN[k]["harga_transfer"],
            "laba_perakitan": HARAPAN[k]["laba_perakitan"],
            "laba_produksi": HARAPAN[k]["laba_produksi"],
            "laba_total": HARAPAN[k]["laba_total"],
            "pendapatan_perakitan": HARAPAN[k]["pendapatan_perakitan"],
            "pendapatan_produksi": HARAPAN[k]["pendapatan_produksi"],
        }
        for k in URUTAN
    },
    "skor_minimum": 80,
    "slug": "tantangan-ekstra-sulit-x-06-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-06",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-06 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print("Saved:", META)
