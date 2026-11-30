#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-20 Office Quest (xlsx).

Pola batch M-02/M-03/M-04 + U-06 (skor berbobot + RANK) + S-19 (blok
rekap di bawah tabel) + S-13 (IF/ambang batas).

Desain data (diperiksa sebelum ditulis — lihat asersi di bawah):
- 6 supplier, 20 pengiriman tiap supplier = 120 baris, Juni-November 2026.
- Harga rata-rata: 8500 / 9000 / 9500 / 10000 / 10500 / 11000 (rentang 2500,
  jadi Skor Harga = 100 / 80 / 60 / 40 / 20 / 0 — semuanya bulat).
- % Tepat Waktu: 50 / 80 / 100 / 90 / 70 / 80 (kelipatan 10% dari 20 kiriman).
- % Cacat: 12 / 4 / 4 / 4 / 8 / 12 (dari total 1000 unit per supplier).
- Skor Fleksibilitas (acuan 1-10): 2 / 6 / 8 / 6 / 8 / 10.
- Skor Akhir: 70 / 81 / 84 / 72 / 62 / 61 — semuanya bulat dan berbeda.
- Peringkat 1 PT Makmur Sentosa (harga menengah, tepat waktu 100%),
  peringkat 2 PT Berkah Jaya; supplier termurah (PT Sinar Abadi)
  peringkat 4 — sesuai cerita draf (termurah paling sering terlambat
  dan paling banyak cacatnya).
"""
import json
import math
import os
import random
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-20-office-quest.xlsx")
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

# ---------- Rencana data ----------
# (supplier, harga rata-rata, jumlah "Ya" dari 20 kiriman,
#  pola cacat per kiriman [bergantian], skor fleksibilitas 1-10)
BULAN = ["Juni 2026", "Juli 2026", "Agustus 2026", "September 2026",
         "Oktober 2026", "November 2026"]
PLAN = [
    ("PT Sinar Abadi",    8500, 10, (4, 8), 2),
    ("PT Berkah Jaya",    9000, 16, (1, 3), 6),
    ("PT Makmur Sentosa", 9500, 20, (3, 1), 8),
    ("PT Cahaya Baru",   10000, 18, (0, 4), 6),
    ("PT Rezeki Lancar", 10500, 14, (2, 6), 8),
    ("PT Dewi Sartika",  11000, 16, (8, 4), 10),
]
# Posisi kiriman yang "Tidak" tepat waktu (indeks 0-19) per supplier.
TIDAK_POS = [
    {1, 3, 5, 7, 9, 11, 13, 15, 17, 19},   # 10 Ya
    {4, 9, 14, 19},                          # 16 Ya
    set(),                                    # 20 Ya
    {7, 15},                                  # 18 Ya
    {2, 5, 8, 11, 15, 18},                   # 14 Ya
    {3, 6, 12, 17},                           # 16 Ya
]
HARGA_OFFSET = [-200, -100, 0, 100, 200]  # rata-rata 0 -> harga rata-rata tepat

rows = []  # (bulan, supplier, harga, tepat_waktu, jumlah_unit, unit_cacat)
for si, (supplier, avg, n_ya, pola_cacat, _flex) in enumerate(PLAN):
    assert len(TIDAK_POS[si]) == 20 - n_ya, supplier
    bulan_list = (BULAN * 3) + BULAN[:2]  # 20 kiriman
    assert len(bulan_list) == 20
    for i in range(20):
        harga = avg + HARGA_OFFSET[i % 5]
        tepat = "Tidak" if i in TIDAK_POS[si] else "Ya"
        unit = 40 if i % 2 == 0 else 60
        cacat = pola_cacat[i % 2]
        assert cacat <= unit
        rows.append((bulan_list[i], supplier, harga, tepat, unit, cacat))
assert len(rows) == 120
rng = random.Random(2020)
rng.shuffle(rows)

# ---------- Hitung jawaban harapan dari data (Fraction) ----------
per_supplier = {}
for bulan, supplier, harga, tepat, unit, cacat in rows:
    d = per_supplier.setdefault(supplier, {"harga": [], "ya": 0, "n": 0,
                                           "unit": 0, "cacat": 0})
    d["harga"].append(harga)
    d["ya"] += 1 if tepat == "Ya" else 0
    d["n"] += 1
    d["unit"] += unit
    d["cacat"] += cacat
assert all(d["n"] == 20 for d in per_supplier.values())
assert all(d["unit"] == 1000 for d in per_supplier.values())

harga_min = min(sum(d["harga"]) // 20 for d in per_supplier.values())
harga_max = max(sum(d["harga"]) // 20 for d in per_supplier.values())
assert harga_max - harga_min == 2500

supplier_harapan = []
for supplier, _avg, _n, _pola, flex in PLAN:
    d = per_supplier[supplier]
    harga_rata = Fraction(sum(d["harga"]), 20)
    assert harga_rata.denominator == 1
    persen_tw = Fraction(d["ya"], 20)
    persen_cacat = Fraction(d["cacat"], d["unit"])
    assert persen_tw * 100 == int(persen_tw * 100)
    assert persen_cacat * 100 == int(persen_cacat * 100)
    skor_harga = (Fraction(harga_max) - harga_rata) / (harga_max - harga_min) * 100
    skor_tw = persen_tw * 100
    skor_cacat = (1 - persen_cacat) * 100
    skor_flex = flex * 10
    skor_akhir = (skor_harga * 30 + skor_tw * 30 + skor_cacat * 25
                  + skor_flex * 15) / 100
    for nama_skor, nilai in (("harga", skor_harga), ("tepat waktu", skor_tw),
                             ("cacat", skor_cacat), ("fleksibilitas", skor_flex),
                             ("akhir", skor_akhir)):
        assert nilai.denominator == 1, (supplier, nama_skor, nilai)
    supplier_harapan.append({
        "supplier": supplier,
        "harga_rata_rata": int(harga_rata),
        "persen_tepat_waktu": float(persen_tw),
        "persen_cacat": float(persen_cacat),
        "skor_harga": int(skor_harga),
        "skor_tepat_waktu": int(skor_tw),
        "skor_cacat": int(skor_cacat),
        "skor_fleksibilitas": int(skor_flex),
        "skor_akhir": int(skor_akhir),
        "peringkat": 0,  # diisi setelah pengurutan
    })
skor_list = [s["skor_akhir"] for s in supplier_harapan]
assert len(set(skor_list)) == 6, "Skor Akhir harus berbeda semua"
peringkat = sorted(range(6), key=lambda i: -supplier_harapan[i]["skor_akhir"])
for rank, idx in enumerate(peringkat, 1):
    supplier_harapan[idx]["peringkat"] = rank
termurah = min(range(6), key=lambda i: supplier_harapan[i]["harga_rata_rata"])
assert supplier_harapan[termurah]["peringkat"] >= 4, "supplier termurah harus peringkat >= 4"
assert supplier_harapan[peringkat[0]]["supplier"] == "PT Makmur Sentosa"
supplier_utama = supplier_harapan[peringkat[0]]["supplier"]
supplier_cadangan = supplier_harapan[peringkat[1]]["supplier"]

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-20 Office Quest"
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
c = ws["A1"]; c.value = "U-20 — Evaluasi Kinerja Supplier"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-20"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Dito"),
    ("Jenis", "Analisis — studi kasus pengadaan"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70, termasuk rekomendasi yang sesuai skor hitungan sendiri"),
    ("Perkiraan", "Skor cacat dan keterlambatan harus dibalik arahnya — makin kecil makin baik."),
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
c = ws.cell(row=r, column=1, value="Perusahaan membeli bahan yang sama dari 6 supplier. Harga termurah ternyata paling sering terlambat dan paling banyak cacatnya — keputusan tidak bisa hanya dari harga. Dito minta keenam supplier dinilai dari data 6 bulan pengiriman: harga, ketepatan kirim, tingkat cacat, dan fleksibilitas pembayaran, lalu diberi peringkat dan rekomendasi supplier utama dan cadangan.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cEvaluasi Supplier\u201d. Di sana ada 120 baris pengiriman (No, Bulan, Supplier, Harga per Unit, Tepat Waktu \u2014 \u201cYa\u201d atau \u201cTidak\u201d, Jumlah Unit, Unit Cacat) dari 6 supplier selama Juni\u2013November 2026, plus tabel acuan \u201cSkor Fleksibilitas Pembayaran (1\u201310)\u201d di kanan atas dan blok \u201cPenilaian Supplier\u201d di bawah tabel yang masih kosong.",
    "2.  Di blok \u201cPenilaian Supplier\u201d, isi \u201cHarga Rata-rata\u201d tiap supplier dengan AVERAGEIF \u2014 contoh untuk baris pertama Penilaian (nama supplier di A128): =AVERAGEIF($C$5:$C$124,$A128,$D$5:$D$124). Lalu isi \u201c% Tepat Waktu\u201d dengan COUNTIFS (\u201cYa\u201d) dibagi COUNTIF \u2014 contoh: =COUNTIFS($C$5:$C$124,$A128,$E$5:$E$124,\"Ya\")/COUNTIF($C$5:$C$124,$A128). Lalu isi \u201c% Cacat\u201d dengan SUMIF Unit Cacat dibagi SUMIF Jumlah Unit \u2014 contoh: =SUMIF($C$5:$C$124,$A128,$G$5:$G$124)/SUMIF($C$5:$C$124,$A128,$F$5:$F$124).",
    "3.  Isi keempat skor komponen: \u201cSkor Harga\u201d dari rumus (Harga Maks \u2212 Harga Rata-rata) \u00f7 (Harga Maks \u2212 Harga Min) \u00d7 100 \u2014 contoh: =(MAX($C$128:$C$133)-C128)/(MAX($C$128:$C$133)-MIN($C$128:$C$133))*100 (supplier termurah 100, termahal 0); \u201cSkor Tepat Waktu\u201d = % Tepat Waktu \u00d7 100 \u2014 contoh: =D128*100; \u201cSkor Cacat\u201d = (1 \u2212 % Cacat) \u00d7 100 \u2014 contoh: =(1-E128)*100.",
    "4.  PERHATIAN: \u201cSkor Cacat\u201d DIBALIK arahnya \u2014 makin kecil cacat makin besar skor. Jangan memakai % Cacat langsung sebagai skor; pemain yang lupa membaliknya akan memberi skor tertinggi justru pada supplier paling banyak cacatnya. Begitu juga ketepatan kirim: yang dihitung % Tepat Waktu (bukan % Terlambat) \u2014 makin kecil keterlambatan makin baik.",
    "5.  Isi \u201cSkor Fleksibilitas\u201d dengan VLOOKUP ke tabel acuan dikali 10 \u2014 contoh: =VLOOKUP($A128,$I$5:$J$10,2,FALSE)*10. Lalu isi \u201cSkor Akhir\u201d = Skor Harga \u00d7 30% + Skor Tepat Waktu \u00d7 30% + Skor Cacat \u00d7 25% + Skor Fleksibilitas \u00d7 15% \u2014 contoh: =F128*30%+G128*30%+H128*25%+I128*15%. Lalu isi \u201cPeringkat\u201d dengan RANK dari Skor Akhir \u2014 contoh: =RANK(J128,$J$128:$J$133,0) (1 = tertinggi).",
    "6.  Di blok \u201cRekomendasi\u201d, TULIS nama supplier sebagai teks (bukan rumus): \u201cSupplier Utama\u201d = supplier peringkat 1, \u201cSupplier Cadangan\u201d = supplier peringkat 2. Rekomendasi HARUS sesuai skor hitungan sendiri \u2014 bila rekomendasi tidak cocok dengan peringkat, skor berkurang.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(18, math.ceil(len(s) / 105) * 15)
    r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok Penilaian \u2014 tiap Harga Rata-rata harus sama dengan hitungan AVERAGEIF, tiap % Tepat Waktu sama dengan hitungan COUNTIFS \u201cYa\u201d \u00f7 COUNTIF, tiap % Cacat sama dengan SUMIF Unit Cacat \u00f7 SUMIF Jumlah Unit, tiap Skor Harga sama dengan (Harga Maks \u2212 Harga) \u00f7 (Harga Maks \u2212 Harga Min) \u00d7 100, tiap Skor Tepat Waktu sama dengan % Tepat Waktu \u00d7 100, tiap Skor Cacat sama dengan (1 \u2212 % Cacat) \u00d7 100, tiap Skor Fleksibilitas sama dengan skor acuan \u00d7 10, tiap Skor Akhir sama dengan Harga \u00d7 30% + Tepat Waktu \u00d7 30% + Cacat \u00d7 25% + Fleksibilitas \u00d7 15%, tiap Peringkat sama dengan RANK dari Skor Akhir (1 = tertinggi, tanpa seri), dan Rekomendasi harus nama supplier peringkat 1 (Utama) dan peringkat 2 (Cadangan). Satu sel salah mengurangi skor; syarat lulus skor \u2265 70.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Evaluasi Supplier ----------
ds = wb.create_sheet("Evaluasi Supplier")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
widths = [6, 14, 20, 17, 13, 13, 13, 10, 20, 16, 12]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:G1")
c = ds["A1"]; c.value = "Evaluasi Supplier — 6 Supplier, 6 Bulan"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:G2")
c = ds["A2"]; c.value = "U-20  •  Evaluasi Kinerja Supplier  •  Pemberi: Dito"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:G3")
c = ds["A3"]; c.value = "Hitung Penilaian Supplier di bawah tabel. Skor Cacat dibalik arahnya: makin kecil cacat makin besar skor."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

# Tabel acuan fleksibilitas (kanan atas, kolom I-J; kolom H pemisah kosong).
ds.merge_cells("I1:J3")
c = ds["I1"]; c.value = "Tabel Acuan: Skor Fleksibilitas Pembayaran (1–10)"
c.font = Font(name="Calibri", size=11, bold=True, color=GREEN); c.alignment = wrap
for col, h in [(9, "Supplier"), (10, "Skor (1–10)")]:
    c = ds.cell(row=4, column=col, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22
for j, (supplier, _avg, _n, _pola, flex) in enumerate(PLAN):
    rr = 5 + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=9, value=supplier); c.font = body_font; c.fill = fill; c.border = border
    c = ds.cell(row=rr, column=10, value=flex); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(horizontal="center", vertical="center")
    ds.row_dimensions[rr].height = 16

headers = ["No", "Bulan", "Supplier", "Harga per Unit (Rp)", "Tepat Waktu", "Jumlah Unit", "Unit Cacat"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border

FIRST = 5
LAST = FIRST + len(rows) - 1  # 124
for i, (bulan, supplier, harga, tepat, unit, cacat) in enumerate(rows):
    rr = FIRST + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    vals = (i + 1, bulan, supplier, harga, tepat, unit, cacat)
    for col, v in enumerate(vals, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col in (1, 2, 5) else "left")
        if col in (4, 6, 7):
            c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# ---------- Blok Penilaian ----------
# Baris 125 kosong pemisah, heading 126, header 127, jawaban 128-133.
ds.merge_cells(start_row=126, start_column=1, end_row=126, end_column=11)
c = ds.cell(row=126, column=1, value="Penilaian Supplier — Skor Tertimbang")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[126].height = 20

ds.merge_cells(start_row=127, start_column=1, end_row=127, end_column=2)
penilaian_headers = [(1, "Supplier"), (3, "Harga Rata-rata (Rp)"), (4, "% Tepat Waktu"),
                     (5, "% Cacat"), (6, "Skor Harga"), (7, "Skor Tepat Waktu"),
                     (8, "Skor Cacat"), (9, "Skor Fleksibilitas"), (10, "Skor Akhir"),
                     (11, "Peringkat")]
for col, h in penilaian_headers:
    c = ds.cell(row=127, column=col, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
cc = ds.cell(row=127, column=2); cc.fill = PatternFill("solid", fgColor=GREEN); cc.border = border
ds.row_dimensions[127].height = 30

PENILAIAN_FIRST = 128
for j, (supplier, _avg, _n, _pola, _flex) in enumerate(PLAN):
    rr = PENILAIAN_FIRST + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    c = ds.cell(row=rr, column=1, value=supplier); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    cc = ds.cell(row=rr, column=2); cc.fill = fill; cc.border = border
    # Sel jawaban: kosong, kuning — diisi pemain.
    for col, fmt in [(3, "#,##0"), (4, "0%"), (5, "0%"), (6, "#,##0"), (7, "#,##0"),
                     (8, "#,##0"), (9, "#,##0"), (10, "#,##0"), (11, "#,##0")]:
        c = ds.cell(row=rr, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        if fmt:
            c.number_format = fmt
    ds.row_dimensions[rr].height = 16

# ---------- Blok Rekomendasi ----------
# Baris 134 kosong pemisah, heading 135, jawaban 136-137.
ds.merge_cells(start_row=135, start_column=1, end_row=135, end_column=11)
c = ds.cell(row=135, column=1, value="Rekomendasi")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[135].height = 20
for j, label in enumerate(("Supplier Utama", "Supplier Cadangan")):
    rr = 136 + j
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    c = ds.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
    c.alignment = Alignment(vertical="center")
    cc = ds.cell(row=rr, column=2); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    ds.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=11)
    c = ds.cell(row=rr, column=3, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:G{LAST}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-20",
    "sheets": ["Instruksi", "Evaluasi Supplier"],
    "skor_minimum": 70,
    "slug": "tantangan-sulit-u-20-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-20",
    "supplier_cadangan": supplier_cadangan,
    "supplier_harapan": supplier_harapan,
    "supplier_utama": supplier_utama,
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-20 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

print(f"Rows: {len(rows)} pengiriman, baris {FIRST}..{LAST}; Penilaian baris {PENILAIAN_FIRST}..{PENILAIAN_FIRST + 5}")
for s in supplier_harapan:
    print(f"  {s['supplier']}: harga {s['harga_rata_rata']}, TW {s['persen_tepat_waktu']:.0%}, "
          f"cacat {s['persen_cacat']:.0%}, skor {s['skor_harga']}/{s['skor_tepat_waktu']}/"
          f"{s['skor_cacat']}/{s['skor_fleksibilitas']} = {s['skor_akhir']}, peringkat {s['peringkat']}")
print("Utama:", supplier_utama, "| Cadangan:", supplier_cadangan)
wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
