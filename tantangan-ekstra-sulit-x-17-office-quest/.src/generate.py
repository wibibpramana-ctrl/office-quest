#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-17 Office Quest (xlsx).

Cadangan kerugian piutang dan penurunan nilai aset: cadangan per kelompok
umur aging dengan persen berjenjang, pelanggan pailit dicadangkan khusus 100%
(setelah dikeluarkan dari kelompok "> 90 hari"), kerugian penurunan nilai
mesin (nilai buku vs nilai terpulihkan = MAX(nilai jual bersih, nilai pakai)),
dan total beban yang harus diakui.
"""
import json
import math
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-17-office-quest.xlsx")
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
right = Alignment(vertical="center", horizontal="right")

# ---------- Data (semua dalam rupiah) ----------
# Tabel aging: (kelompok umur, saldo piutang, % cadangan).
AGING = [
    ("Belum Jatuh Tempo", 480000000, Fraction(1, 100)),
    ("1–30 hari", 220000000, Fraction(5, 100)),
    ("31–60 hari", 150000000, Fraction(10, 100)),
    ("61–90 hari", 90000000, Fraction(25, 100)),
    ("> 90 hari", 60000000, Fraction(50, 100)),
]
PELANGGAN_PAILIT = "PT Sinar Abadi"
SALDO_PAILIT = 24000000          # SUDAH termasuk di saldo kelompok "> 90 hari".
CADANGAN_SUDAH_ADA = 50000000
# Data mesin: (nama, nilai buku, nilai jual bersih, nilai pakai).
MESIN = [
    ("Mesin Cetak A", 800000000, 500000000, 560000000),
    ("Mesin Potong B", 450000000, 480000000, 470000000),
]

# ---------- Hitungan harapan (satu sumber kebenaran) ----------
def hitung():
    aging_harapan = []
    for i, (kelompok, saldo, persen) in enumerate(AGING):
        saldo_setelah = saldo - SALDO_PAILIT if i == len(AGING) - 1 else saldo
        cadangan = saldo_setelah * persen
        assert cadangan.denominator == 1, (kelompok, cadangan)
        aging_harapan.append({
            "cadangan": int(cadangan),
            "kelompok": kelompok,
            "persen_cadangan": float(persen),
            "saldo": saldo,
            "saldo_setelah_pailit": saldo_setelah,
        })
    cadangan_pailit = SALDO_PAILIT  # 100% khusus.
    total_dibutuhkan = sum(a["cadangan"] for a in aging_harapan) + cadangan_pailit
    beban_cadangan = total_dibutuhkan - CADANGAN_SUDAH_ADA
    mesin_harapan = []
    for nama, buku, jual, pakai in MESIN:
        terpulihkan = max(jual, pakai)
        kerugian = max(buku - terpulihkan, 0)
        mesin_harapan.append({
            "kerugian": kerugian,
            "mesin": nama,
            "nilai_buku": buku,
            "nilai_jual_bersih": jual,
            "nilai_pakai": pakai,
            "nilai_terpulihkan": terpulihkan,
        })
    total_kerugian = sum(m["kerugian"] for m in mesin_harapan)
    total_beban = beban_cadangan + total_kerugian
    return aging_harapan, cadangan_pailit, total_dibutuhkan, beban_cadangan, mesin_harapan, total_kerugian, total_beban

(AGING_HARAPAN, CADANGAN_PAILIT, TOTAL_DIBUTUHKAN, BEBAN_CADANGAN,
 MESIN_HARAPAN, TOTAL_KERUGIAN, TOTAL_BEBAN) = hitung()

# Asersi rancangan (gagal keras bila angka melanggar syarat).
assert sum(a["saldo"] for a in AGING_HARAPAN) == 1000000000
assert all(a["saldo"] % 1000000 == 0 for a in AGING_HARAPAN)
assert len({a["cadangan"] for a in AGING_HARAPAN}) == 5  # cadangan tiap kelompok berbeda.
assert SALDO_PAILIT < AGING_HARAPAN[-1]["saldo"]
assert CADANGAN_PAILIT == SALDO_PAILIT
assert TOTAL_DIBUTUHKAN > CADANGAN_SUDAH_ADA and BEBAN_CADANGAN > 0
assert MESIN_HARAPAN[0]["nilai_jual_bersih"] != MESIN_HARAPAN[0]["nilai_pakai"]
assert MESIN_HARAPAN[0]["kerugian"] > 0 and MESIN_HARAPAN[1]["kerugian"] == 0
assert MESIN_HARAPAN[0]["nilai_terpulihkan"] == max(MESIN_HARAPAN[0]["nilai_jual_bersih"],
                                                     MESIN_HARAPAN[0]["nilai_pakai"])
assert TOTAL_BEBAN == BEBAN_CADANGAN + TOTAL_KERUGIAN

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-17 Office Quest"
wb.properties.creator = "Office Quest"

# ---------- Helpers ----------
def judul_sheet(ws_, ncols, judul, subjudul, catatan):
    huruf = get_column_letter(ncols)
    ws_.merge_cells(f"A1:{huruf}1")
    c = ws_["A1"]; c.value = judul; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    ws_.row_dimensions[1].height = 30
    ws_.merge_cells(f"A2:{huruf}2")
    c = ws_["A2"]; c.value = subjudul; c.font = sub_font
    c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws_.row_dimensions[2].height = 18
    ws_.merge_cells(f"A3:{huruf}3")
    c = ws_["A3"]; c.value = catatan
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY)
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws_.row_dimensions[3].height = 28

def judul_blok(ws_, row, teks, ncols=4):
    ws_.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws_.cell(row=row, column=1, value=teks); c.font = section_font
    ws_.row_dimensions[row].height = 20

def header_tabel(ws_, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws_.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws_.row_dimensions[row].height = 22

def sel_angka(ws_, row, col, nilai, genap, tebal=False, fmt="#,##0", kuning=False):
    c = ws_.cell(row=row, column=col, value=nilai)
    c.fill = PatternFill("solid", fgColor=YELLOW if kuning else (CREAM if genap else WHITE))
    c.font = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    c.border = border; c.number_format = fmt; c.alignment = right
    return c

def sel_teks(ws_, row, col, nilai, genap, tebal=False):
    c = ws_.cell(row=row, column=col, value=nilai)
    c.fill = PatternFill("solid", fgColor=CREAM if genap else WHITE)
    c.font = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    c.border = border; c.alignment = Alignment(vertical="center")
    return c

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
c = ws["A1"]; c.value = "X-17 — Cadangan Kerugian Piutang dan Penurunan Nilai Aset"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-17"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Rina"),
    ("Jenis", "Studi Kasus — Penilaian / Cadangan"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 85"),
    ("Perkiraan", "Pelanggan pailit tidak boleh hanya dicadangkan dengan persen umum — harus khusus."),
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
cerita = ("Auditor meminta perusahaan membuktikan cadangan kerugian piutangnya tidak asal tebak. "
          "Ada pelanggan besar yang baru dinyatakan pailit — PT Sinar Abadi — dan ada mesin yang "
          "nilai pasarnya jatuh jauh di bawah nilai bukunya. Rina minta dihitung: berapa cadangan "
          "yang seharusnya, berapa kerugian penurunan nilai mesinnya, dan berapa total beban yang "
          "harus diakui bulan ini.")
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Cerita"); c.font = section_font; r += 1
tinggi_cerita = max(32, math.ceil(len(cerita) / 125) * 15 + 4)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita); c.font = body_font; c.alignment = wrap
ws.row_dimensions[r].height = math.ceil(tinggi_cerita / 2)
ws.row_dimensions[r + 1].height = math.ceil(tinggi_cerita / 2)
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = section_font; r += 1
steps = [
    "1.  Buka sheet \u201cData Piutang dan Aset\u201d. Di sana ada tabel aging piutang 5 kelompok umur dengan persen cadangan berjenjang, saldo piutang PT Sinar Abadi yang pailit, cadangan yang sudah ada, dan data 2 mesin.",
    "2.  Isi Blok 1 di sheet \u201cPerhitungan Cadangan\u201d: Saldo setelah Dikurangi Pailit tiap kelompok \u2014 untuk kelompok \u201c> 90 hari\u201d, kurangi dulu Saldo Piutang dengan Saldo Piutang Pailit \u2014 contoh: =B10-'Data Piutang dan Aset'!B15. Untuk kelompok lain, saldonya sama dengan Saldo Piutang \u2014 contoh: =B6. Pelanggan pailit JANGAN dicadangkan dengan persen umum.",
    "3.  Isi Cadangan tiap kelompok = Saldo setelah Dikurangi Pailit \u00d7 % Cadangan \u2014 contoh: =C6*D6. Lalu isi Cadangan Pelanggan Pailit = Saldo Piutang Pailit \u00d7 100% \u2014 contoh: ='Data Piutang dan Aset'!B15*100% \u2014 dan Total Cadangan yang Dibutuhkan = SUM Cadangan 5 kelompok + Cadangan Pelanggan Pailit \u2014 contoh: =SUM(E6:E10)+E11.",
    "4.  Isi Blok 2: Beban Cadangan Piutang yang Diakui = Total Cadangan yang Dibutuhkan \u2212 Cadangan yang Sudah Ada \u2014 contoh: =E12-F15.",
    "5.  Isi Blok 3: Nilai Terpulihkan tiap mesin = MAX(Nilai Jual Bersih, Nilai Pakai) \u2014 ambil yang LEBIH TINGGI \u2014 contoh Mesin Cetak A: =MAX(C20,D20). Lalu Kerugian Penurunan Nilai = MAX(Nilai Buku \u2212 Nilai Terpulihkan, 0) \u2014 contoh: =MAX(B20-E20,0). Bila nilai terpulihkan lebih tinggi dari nilai buku, kerugiannya 0, bukan negatif.",
    "6.  Isi Total Kerugian Penurunan Nilai = SUM Kerugian 2 mesin \u2014 contoh: =SUM(F20:F21). Lalu isi Blok 4 \u2014 Rekap: Beban Cadangan Piutang \u2014 contoh: =F16 \u2014 dan Total Kerugian Penurunan Nilai \u2014 contoh: =F22 \u2014 lalu Total Beban yang Diakui = Beban Cadangan Piutang + Total Kerugian Penurunan Nilai \u2014 contoh: =F25+F26.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 85 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, math.ceil(len(s) / 125) * 15 + 4); r += 1
r += 1
catatan = ("Catatan penilaian: yang diperiksa adalah semua sel kuning di sheet Perhitungan Cadangan: "
           "saldo setelah dikurangi pailit dan cadangan tiap kelompok umur, cadangan pelanggan pailit, "
           "total cadangan yang dibutuhkan, beban cadangan piutang, nilai terpulihkan dan kerugian tiap "
           "mesin, total kerugian, dan ketiga baris Rekap. Saldo pailit harus dikeluarkan dari kelompok "
           "\u201c> 90 hari\u201d dulu; nilai terpulihkan harus MAX dari nilai jual bersih dan nilai pakai; "
           "kerugian tidak boleh negatif.")
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan); c.font = small_font; c.alignment = wrap
tinggi_catatan = max(32, math.ceil(len(catatan) / 125) * 15 + 4)
ws.row_dimensions[r].height = math.ceil(tinggi_catatan / 2)
ws.row_dimensions[r + 1].height = math.ceil(tinggi_catatan / 2)

# ---------- Sheet 2: Data Piutang dan Aset ----------
ds = wb.create_sheet("Data Piutang dan Aset")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:3"
for i, w in enumerate([34, 24, 24, 24], 1):
    ds.column_dimensions[get_column_letter(i)].width = w
judul_sheet(ds, 4, "Data Piutang dan Aset — Aging, Pailit, dan Mesin",
            "X-17  •  Cadangan Kerugian Piutang dan Penurunan Nilai Aset  •  Pemberi: Rina",
            "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk menghitung di sheet Perhitungan Cadangan.")

judul_blok(ds, 5, "Tabel Aging Piutang")
header_tabel(ds, 6, ["Kelompok Umur", "Saldo Piutang (Rp)", "% Cadangan", "Keterangan"])
KETERANGAN_AGING = ["1% \u00d7 saldo", "5% \u00d7 saldo", "10% \u00d7 saldo", "25% \u00d7 saldo",
                    "Termasuk saldo pailit PT Sinar Abadi \u2014 dikeluarkan dulu, lalu 50% \u00d7 saldo"]
for j, (kelompok, saldo, persen) in enumerate(AGING):
    rr = 7 + j
    genap = j % 2 == 0
    sel_teks(ds, rr, 1, kelompok, genap)
    sel_angka(ds, rr, 2, saldo, genap)
    sel_angka(ds, rr, 3, float(persen), genap, fmt="0%")
    sel_teks(ds, rr, 4, KETERANGAN_AGING[j], genap)
    ds.row_dimensions[rr].height = 16

judul_blok(ds, 13, "Pelanggan Pailit — Dicadangkan Khusus 100%")
header_tabel(ds, 14, ["Nama Pelanggan", "Saldo Piutang Pailit (Rp)", "Cadangan Khusus", "Keterangan"])
sel_teks(ds, 15, 1, PELANGGAN_PAILIT, True)
sel_angka(ds, 15, 2, SALDO_PAILIT, True)
sel_angka(ds, 15, 3, 1.0, True, fmt="0%")
sel_teks(ds, 15, 4, "Dicadangkan penuh \u2014 bukan persen umum", True)
ds.row_dimensions[15].height = 16
ds.merge_cells("A16:D16")
c = ds.cell(row=16, column=1, value="Catatan: saldo piutang PT Sinar Abadi ini SUDAH termasuk di dalam Saldo Piutang kelompok \u201c> 90 hari\u201d pada Tabel Aging di atas. Keluarkan dulu dari kelompok itu sebelum mengalikan persen cadangan umum.")
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = wrap
ds.row_dimensions[16].height = 28

judul_blok(ds, 18, "Cadangan yang Sudah Ada")
ds.merge_cells("A19:B19")
c = ds.cell(row=19, column=1, value="Cadangan Kerugian Piutang yang Sudah Ada (Rp)")
c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
c = ds.cell(row=19, column=2); c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
sel_angka(ds, 19, 3, CADANGAN_SUDAH_ADA, True)
sel_teks(ds, 19, 4, "Saldo awal sebelum penyesuaian", True)
ds.row_dimensions[19].height = 20

judul_blok(ds, 21, "Data Mesin")
header_tabel(ds, 22, ["Mesin", "Nilai Buku (Rp)", "Nilai Jual Bersih (Rp)", "Nilai Pakai (Rp)"])
for j, (nama, buku, jual, pakai) in enumerate(MESIN):
    rr = 23 + j
    genap = j % 2 == 0
    sel_teks(ds, rr, 1, nama, genap)
    sel_angka(ds, rr, 2, buku, genap)
    sel_angka(ds, rr, 3, jual, genap)
    sel_angka(ds, rr, 4, pakai, genap)
    ds.row_dimensions[rr].height = 16
ds.freeze_panes = "A4"

# ---------- Sheet 3: Perhitungan Cadangan ----------
pc = wb.create_sheet("Perhitungan Cadangan")
pc.sheet_properties.pageSetUpPr.fitToPage = True
pc.page_setup.orientation = "portrait"; pc.page_setup.paperSize = pc.PAPERSIZE_A4
pc.page_setup.fitToWidth = 1; pc.page_setup.fitToHeight = 0
pc.print_title_rows = "1:3"
for i, w in enumerate([34, 22, 26, 12, 22, 26], 1):
    pc.column_dimensions[get_column_letter(i)].width = w
judul_sheet(pc, 6, "Perhitungan Cadangan — Piutang dan Penurunan Nilai Mesin",
            "X-17  •  Cadangan Kerugian Piutang dan Penurunan Nilai Aset  •  Pemberi: Rina",
            "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Saldo pailit dikeluarkan dulu dari kelompok \u201c> 90 hari\u201d; nilai terpulihkan = MAX(nilai jual bersih, nilai pakai).")

KETERANGAN_BLOK1 = ["1% \u00d7 saldo", "5% \u00d7 saldo", "10% \u00d7 saldo", "25% \u00d7 saldo",
                    "Dikurangi saldo pailit, lalu 50% \u00d7 saldo"]
judul_blok(pc, 4, "Blok 1 — Cadangan Piutang per Kelompok Umur", 6)
header_tabel(pc, 5, ["Kelompok Umur", "Saldo Piutang (Rp)", "Saldo setelah Dikurangi Pailit (Rp)", "% Cadangan", "Cadangan (Rp)", "Keterangan"])
for j, (kelompok, saldo, persen) in enumerate(AGING):
    rr = 6 + j
    genap = j % 2 == 0
    sel_teks(pc, rr, 1, kelompok, genap)
    sel_angka(pc, rr, 2, saldo, genap)
    sel_angka(pc, rr, 3, None, genap, kuning=True)          # jawaban: saldo setelah pailit
    sel_angka(pc, rr, 4, float(persen), genap, fmt="0%")
    sel_angka(pc, rr, 5, None, genap, kuning=True)          # jawaban: cadangan
    sel_teks(pc, rr, 6, KETERANGAN_BLOK1[j], genap)
    pc.row_dimensions[rr].height = 16

def baris_subtotal(pc_, row, label, nilai, genap, kuning, tebal=True):
    pc_.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    c = pc_.cell(row=row, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
    for col in (2, 3, 4):
        cc = pc_.cell(row=row, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    sel_angka(pc_, row, 5, nilai, genap, tebal=tebal, kuning=kuning)
    pc_.row_dimensions[row].height = 20

baris_subtotal(pc, 11, "Cadangan Pelanggan Pailit (100%)", None, True, kuning=True)
sel_teks(pc, 11, 6, "100% \u00d7 saldo pailit", True)
baris_subtotal(pc, 12, "Total Cadangan yang Dibutuhkan", None, False, kuning=True)
sel_teks(pc, 12, 6, "SUM 5 kelompok + pailit", False)

judul_blok(pc, 14, "Blok 2 — Penyesuaian Cadangan", 6)
pc.merge_cells("A15:E15")
c = pc.cell(row=15, column=1, value="Cadangan yang Sudah Ada"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
for col in (2, 3, 4, 5):
    cc = pc.cell(row=15, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
sel_angka(pc, 15, 6, CADANGAN_SUDAH_ADA, True)
pc.row_dimensions[15].height = 20
pc.merge_cells("A16:E16")
c = pc.cell(row=16, column=1, value="Beban Cadangan Piutang yang Diakui"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
for col in (2, 3, 4, 5):
    cc = pc.cell(row=16, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
sel_angka(pc, 16, 6, None, False, tebal=True, kuning=True)
pc.row_dimensions[16].height = 20

judul_blok(pc, 18, "Blok 3 — Penurunan Nilai Mesin", 6)
header_tabel(pc, 19, ["Mesin", "Nilai Buku (Rp)", "Nilai Jual Bersih (Rp)", "Nilai Pakai (Rp)", "Nilai Terpulihkan (Rp)", "Kerugian Penurunan Nilai (Rp)"])
for j, (nama, buku, jual, pakai) in enumerate(MESIN):
    rr = 20 + j
    genap = j % 2 == 0
    sel_teks(pc, rr, 1, nama, genap)
    sel_angka(pc, rr, 2, buku, genap)
    sel_angka(pc, rr, 3, jual, genap)
    sel_angka(pc, rr, 4, pakai, genap)
    sel_angka(pc, rr, 5, None, genap, kuning=True)          # jawaban: nilai terpulihkan
    sel_angka(pc, rr, 6, None, genap, kuning=True)          # jawaban: kerugian
    pc.row_dimensions[rr].height = 16

pc.merge_cells("A22:E22")
c = pc.cell(row=22, column=1, value="Total Kerugian Penurunan Nilai"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
for col in (2, 3, 4, 5):
    cc = pc.cell(row=22, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
sel_angka(pc, 22, 6, None, True, tebal=True, kuning=True)
pc.row_dimensions[22].height = 20

judul_blok(pc, 24, "Blok 4 — Rekap", 6)
for rr, label in ((25, "Beban Cadangan Piutang"), (26, "Total Kerugian Penurunan Nilai"),
                  (27, "Total Beban yang Diakui")):
    pc.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=5)
    c = pc.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
    for col in (2, 3, 4, 5):
        cc = pc.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    sel_angka(pc, rr, 6, None, rr % 2 == 1, tebal=(rr == 27), kuning=True)
    pc.row_dimensions[rr].height = 20
pc.freeze_panes = "A6"

# ---------- meta.json ----------
meta = {
    "aging_harapan": AGING_HARAPAN,
    "beban_cadangan": BEBAN_CADANGAN,
    "cadangan_pailit": CADANGAN_PAILIT,
    "cadangan_sudah_ada": CADANGAN_SUDAH_ADA,
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-17",
    "mesin_harapan": MESIN_HARAPAN,
    "pelanggan_pailit": PELANGGAN_PAILIT,
    "saldo_pailit": SALDO_PAILIT,
    "sheets": ["Instruksi", "Data Piutang dan Aset", "Perhitungan Cadangan"],
    "skor_minimum": 85,
    "slug": "tantangan-ekstra-sulit-x-17-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-17",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-17 Office Quest",
    "total_beban": TOTAL_BEBAN,
    "total_cadangan_dibutuhkan": TOTAL_DIBUTUHKAN,
    "total_kerugian": TOTAL_KERUGIAN,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
print("Total cadangan dibutuhkan:", TOTAL_DIBUTUHKAN,
      "| Beban cadangan:", BEBAN_CADANGAN,
      "| Kerugian mesin:", [m["kerugian"] for m in MESIN_HARAPAN],
      "| Total beban:", TOTAL_BEBAN)
