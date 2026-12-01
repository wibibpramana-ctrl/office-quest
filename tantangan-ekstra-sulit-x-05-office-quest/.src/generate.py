#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-05 Office Quest (xlsx).

Due diligence akuisisi UMKM: normalisasi laporan laba rugi 2 tahun —
penjualan tak terbukti dibuang, gaji pemilik dan sewa disesuaikan ke harga
pasar — lalu EBITDA ternormalisasi dan kisaran harga beli wajar (3x-5x EBITDA).
"""
import json
import math
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-05-office-quest.xlsx")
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

# ---------- Data (semua dalam rupiah; kelipatan 1.000.000) ----------
# Laporan laba rugi yang diserahkan pemilik (TERISI di sheet Laporan Pemilik).
LAPORAN = {
    1: {"pendapatan": 900000000, "hpp": 420000000, "gaji_karyawan": 96000000,
        "sewa": 36000000, "beban_lain": 48000000},
    2: {"pendapatan": 1080000000, "hpp": 480000000, "gaji_karyawan": 108000000,
        "sewa": 36000000, "beban_lain": 56000000},
}
# Data pendukung (TERISI di sheet Laporan Pemilik).
PENDUKUNG = {
    1: {"pos": 840000000, "gaji_pemilik_bln": 7000000, "sewa_dicat_bln": 3000000,
        "sewa_pasar_bln": 5000000, "depresiasi": 30000000},
    2: {"pos": 990000000, "gaji_pemilik_bln": 8000000, "sewa_dicat_bln": 3000000,
        "sewa_pasar_bln": 6000000, "depresiasi": 30000000},
}
KELIPATAN_BAWAH = 3
KELIPATAN_ATAS = 5

# ---------- Hitungan harapan (satu sumber kebenaran) ----------
def laba_kotor(lr):
    return lr["pendapatan"] - lr["hpp"]

def laba_bersih_dilaporkan(lr):
    return laba_kotor(lr) - lr["gaji_karyawan"] - lr["sewa"] - lr["beban_lain"]

laba_dilaporkan = {}
for th in (1, 2):
    lr = LAPORAN[th]
    laba_dilaporkan[th] = laba_bersih_dilaporkan(lr)
    assert laba_kotor(lr) == lr["pendapatan"] - lr["hpp"]
    assert lr["sewa"] == PENDUKUNG[th]["sewa_dicat_bln"] * 12, (th, lr["sewa"])

normalisasi = {}   # tahun -> {uraian: nilai}
for th in (1, 2):
    lr = LAPORAN[th]
    pk = PENDUKUNG[th]
    tak_terbukti = lr["pendapatan"] - pk["pos"]
    pend_ternorm = lr["pendapatan"] - tak_terbukti
    lk_ternorm = pend_ternorm - lr["hpp"]
    gaji_pemilik = pk["gaji_pemilik_bln"] * 12
    tambah_sewa = (pk["sewa_pasar_bln"] - pk["sewa_dicat_bln"]) * 12
    lb_ternorm = (lk_ternorm - lr["gaji_karyawan"] - gaji_pemilik
                  - lr["sewa"] - tambah_sewa - lr["beban_lain"])
    ebitda = lb_ternorm + pk["depresiasi"]
    normalisasi[th] = {
        "Pendapatan Dilaporkan": lr["pendapatan"],
        "Penjualan Tak Terbukti": tak_terbukti,
        "Pendapatan Ternormalisasi": pend_ternorm,
        "HPP": lr["hpp"],
        "Laba Kotor Ternormalisasi": lk_ternorm,
        "Gaji Karyawan": lr["gaji_karyawan"],
        "Gaji Pemilik Harga Pasar": gaji_pemilik,
        "Sewa Dilaporkan": lr["sewa"],
        "Tambahan Sewa ke Harga Pasar": tambah_sewa,
        "Beban Operasi Lain": lr["beban_lain"],
        "Laba Bersih Ternormalisasi": lb_ternorm,
        "Depresiasi": pk["depresiasi"],
        "EBITDA Ternormalisasi": ebitda,
    }

ebitda_harapan = {1: normalisasi[1]["EBITDA Ternormalisasi"],
                  2: normalisasi[2]["EBITDA Ternormalisasi"]}
# Asersi rancangan (gagal keras bila angka melanggar syarat).
assert laba_dilaporkan[1] == 300000000 and laba_dilaporkan[2] == 400000000
assert all(v % 1000000 == 0
           for th in (1, 2) for v in list(LAPORAN[th].values()) + list(PENDUKUNG[th].values())
           + list(normalisasi[th].values()))
# Ketiga penyesuaian: tidak nol di kedua tahun, berbeda antar tahun.
for kunci in ("Penjualan Tak Terbukti", "Gaji Pemilik Harga Pasar", "Tambahan Sewa ke Harga Pasar"):
    assert normalisasi[1][kunci] != 0 and normalisasi[2][kunci] != 0, kunci
    assert normalisasi[1][kunci] != normalisasi[2][kunci], kunci
# EBITDA ternormalisasi jauh lebih rendah dari laba yang dilaporkan.
assert ebitda_harapan[1] < 0.7 * laba_dilaporkan[1]
assert ebitda_harapan[2] < 0.7 * laba_dilaporkan[2]
# Usaha tumbuh: EBITDA Tahun 2 > Tahun 1.
assert ebitda_harapan[2] > ebitda_harapan[1]

harga_bawah = ebitda_harapan[2] * KELIPATAN_BAWAH
harga_atas = ebitda_harapan[2] * KELIPATAN_ATAS
assert harga_bawah < harga_atas
assert harga_bawah % 1000000 == 0 and harga_atas % 1000000 == 0

URAIAN_NORMALISASI = list(normalisasi[1].keys())
# Baris jawaban (kuning) di sheet Normalisasi: semua kecuali yang TERISI.
TERISI = {"Pendapatan Dilaporkan", "HPP", "Gaji Karyawan", "Sewa Dilaporkan",
          "Beban Operasi Lain", "Depresiasi"}

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-05 Office Quest"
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
c = ws["A1"]; c.value = "X-05 — Due Diligence Akuisisi UMKM"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-05"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Studi Kasus — Akuisisi / Due Diligence"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian) + EKS-12 Lencana Konsultan Internal"),
    ("Syarat lulus", "Skor ≥ 85"),
    ("Perkiraan", "Inti due diligence sungguhan: laba yang dilaporkan bukan laba yang dibeli."),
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
cerita = ("Investor mau membeli sebuah UMKM kuliner. Laporan pemiliknya terlihat sangat untung — "
          "tapi di dalamnya ada gaji pemilik yang tidak dicatat, sewa tempat milik keluarga yang "
          "dibebankan di bawah harga pasar, dan penjualan tunai yang tidak semua tercatat. "
          "Pak Bima minta laporan itu dinormalisasi dulu sebelum harga beli dinegosiasikan: "
          "laba yang dilaporkan bukan laba yang dibeli.")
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
    "1.  Buka sheet \u201cLaporan Pemilik\u201d. Bandingkan Pendapatan yang dicatat pemilik dengan Penjualan menurut data kasir/POS \u2014 selisihnya adalah Penjualan Tak Terbukti \u2014 contoh Tahun 1: =B6-'Laporan Pemilik'!B17. Penjualan yang tidak bisa dibuktikan dengan struk/kasir TIDAK BOLEH dihitung \u2014 itu bukan pendapatan yang dibeli.",
    "2.  Isi Pendapatan Ternormalisasi = Pendapatan Dilaporkan \u2212 Penjualan Tak Terbukti \u2014 contoh Tahun 1: =B6-B7 \u2014 lalu Laba Kotor Ternormalisasi = Pendapatan Ternormalisasi \u2212 HPP \u2014 contoh: =B8-B9.",
    "3.  Isi Gaji Pemilik Harga Pasar: pemilik bekerja penuh tapi gajinya tidak dicatat sama sekali \u2014 pembeli harus menggaji orang untuk pekerjaan itu, jadi ini biaya nyata \u2014 contoh Tahun 1: ='Laporan Pemilik'!B18*12.",
    "4.  Isi Tambahan Sewa ke Harga Pasar: sewa yang dicatat pemilik di bawah harga pasar karena tempatnya milik keluarga \u2014 pembeli harus membayar sewa pasar \u2014 contoh Tahun 1: =('Laporan Pemilik'!B20-'Laporan Pemilik'!B19)*12.",
    "5.  Isi Laba Bersih Ternormalisasi = Laba Kotor Ternormalisasi \u2212 Gaji Karyawan \u2212 Gaji Pemilik \u2212 Sewa Dilaporkan \u2212 Tambahan Sewa \u2212 Beban Operasi Lain \u2014 contoh Tahun 1: =B10-B11-B12-B13-B14-B15. Lalu isi EBITDA Ternormalisasi = Laba Bersih Ternormalisasi + Depresiasi \u2014 contoh: =B16+B17.",
    "6.  Isi blok Valuasi memakai EBITDA Tahun 2 (tahun terakhir, paling relevan): Harga Beli Wajar \u2014 Bawah = EBITDA Tahun 2 \u00d7 3 \u2014 contoh: =C21*C22 \u2014 dan Harga Beli Wajar \u2014 Atas = EBITDA Tahun 2 \u00d7 5 \u2014 contoh: =C21*C24.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 85 = lulus, hadiah 15.000 koin + EKS-12 Lencana Konsultan Internal diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, math.ceil(len(s) / 125) * 15 + 4); r += 1
r += 1
catatan = ("Catatan penilaian: yang diperiksa adalah semua sel kuning di sheet Normalisasi: "
           "Penjualan Tak Terbukti, Pendapatan Ternormalisasi, Laba Kotor Ternormalisasi, "
           "Gaji Pemilik Harga Pasar, Tambahan Sewa ke Harga Pasar, Laba Bersih Ternormalisasi, "
           "dan EBITDA Ternormalisasi di kedua tahun, plus Harga Beli Wajar Bawah dan Atas di blok "
           "Valuasi. EBITDA Tahun 2 harus lebih besar dari Tahun 1; Harga Bawah harus lebih kecil "
           "dari Harga Atas. Satu sel salah mengurangi skor; syarat lulus skor \u2265 85.")
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan); c.font = small_font; c.alignment = wrap
tinggi_catatan = max(32, math.ceil(len(catatan) / 125) * 15 + 4)
ws.row_dimensions[r].height = math.ceil(tinggi_catatan / 2)
ws.row_dimensions[r + 1].height = math.ceil(tinggi_catatan / 2)

# ---------- Helper sheet data ----------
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
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
    ws_.row_dimensions[3].height = 28

def judul_blok(ws_, row, teks, ncols=3):
    ws_.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws_.cell(row=row, column=1, value=teks); c.font = section_font
    ws_.row_dimensions[row].height = 20

def header_tabel(ws_, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws_.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws_.row_dimensions[row].height = 22

def baris_nilai(ws_, row, label, nilai1, nilai2, genap, tebal=False):
    fill = PatternFill("solid", fgColor=CREAM) if genap else PatternFill("solid", fgColor=WHITE)
    f = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    c = ws_.cell(row=row, column=1, value=label); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col, v in ((2, nilai1), (3, nilai2)):
        c = ws_.cell(row=row, column=col, value=v); c.font = f; c.fill = fill; c.border = border
        c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    ws_.row_dimensions[row].height = 16

def baris_jawaban(ws_, row, label, genap, tebal=False):
    fill = PatternFill("solid", fgColor=CREAM) if genap else PatternFill("solid", fgColor=WHITE)
    f = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    c = ws_.cell(row=row, column=1, value=label); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in (2, 3):
        c = ws_.cell(row=row, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        c.number_format = "#,##0"
    ws_.row_dimensions[row].height = 16

# ---------- Sheet 2: Laporan Pemilik ----------
lp = wb.create_sheet("Laporan Pemilik")
lp.sheet_properties.pageSetUpPr.fitToPage = True
lp.page_setup.orientation = "portrait"; lp.page_setup.paperSize = lp.PAPERSIZE_A4
lp.page_setup.fitToWidth = 1; lp.page_setup.fitToHeight = 0
lp.print_title_rows = "1:3"
for i, w in enumerate([44, 22, 22], 1):
    lp.column_dimensions[get_column_letter(i)].width = w
judul_sheet(lp, 3, "Laporan Pemilik — Laporan Laba Rugi & Data Pendukung",
            "X-05  •  Due Diligence Akuisisi UMKM  •  Pemberi: Pak Bima",
            "Semua angka di bawah ini sudah terisi — ini laporan yang diserahkan pemilik beserta data pendukungnya (penjualan kasir/POS, gaji dan sewa harga pasar, depresiasi).")

judul_blok(lp, 5, "Laporan Laba Rugi (Rp)")
header_tabel(lp, 6, ["Pos", "Tahun 1 (Rp)", "Tahun 2 (Rp)"])
lr_label = [("Pendapatan", "pendapatan", False),
            ("HPP", "hpp", False),
            ("Laba Kotor", None, True),
            ("Gaji Karyawan", "gaji_karyawan", False),
            ("Sewa (dicatat)", "sewa", False),
            ("Beban Operasi Lain", "beban_lain", False),
            ("Laba Bersih", None, True)]
rr = 7
for label, kunci, tebal in lr_label:
    if kunci is None:
        v1 = laba_kotor(LAPORAN[1]) if label == "Laba Kotor" else laba_dilaporkan[1]
        v2 = laba_kotor(LAPORAN[2]) if label == "Laba Kotor" else laba_dilaporkan[2]
    else:
        v1, v2 = LAPORAN[1][kunci], LAPORAN[2][kunci]
    baris_nilai(lp, rr, label, v1, v2, (rr - 7) % 2 == 0, tebal=tebal)
    rr += 1

judul_blok(lp, 15, "Data Pendukung")
header_tabel(lp, 16, ["Data", "Tahun 1", "Tahun 2"])
dukung_label = [("Penjualan menurut data kasir/POS (Rp)", "pos"),
                ("Gaji pemilik harga pasar (Rp/bulan)", "gaji_pemilik_bln"),
                ("Sewa dicatat pemilik (Rp/bulan)", "sewa_dicat_bln"),
                ("Sewa harga pasar (Rp/bulan)", "sewa_pasar_bln"),
                ("Depresiasi peralatan (Rp/tahun)", "depresiasi")]
rr = 17
for label, kunci in dukung_label:
    baris_nilai(lp, rr, label, PENDUKUNG[1][kunci], PENDUKUNG[2][kunci], (rr - 17) % 2 == 0)
    rr += 1
lp.freeze_panes = "A4"

# ---------- Sheet 3: Normalisasi ----------
ns = wb.create_sheet("Normalisasi")
ns.sheet_properties.pageSetUpPr.fitToPage = True
ns.page_setup.orientation = "portrait"; ns.page_setup.paperSize = ns.PAPERSIZE_A4
ns.page_setup.fitToWidth = 1; ns.page_setup.fitToHeight = 0
ns.print_title_rows = "1:3"
for i, w in enumerate([44, 22, 22], 1):
    ns.column_dimensions[get_column_letter(i)].width = w
judul_sheet(ns, 3, "Normalisasi Laporan Laba Rugi — UMKM Kuliner",
            "X-05  •  Due Diligence Akuisisi UMKM  •  Pemberi: Pak Bima",
            "Isi sel kuning. Pendapatan yang tidak bisa dibuktikan dengan data kasir/POS tidak dihitung; gaji pemilik dan sewa disesuaikan ke harga pasar.")

header_tabel(ns, 5, ["Uraian", "Tahun 1 (Rp)", "Tahun 2 (Rp)"])
rr = 6
for j, uraian in enumerate(URAIAN_NORMALISASI):
    tebal = uraian in ("Laba Kotor Ternormalisasi", "Laba Bersih Ternormalisasi", "EBITDA Ternormalisasi")
    if uraian in TERISI:
        baris_nilai(ns, rr, uraian, normalisasi[1][uraian], normalisasi[2][uraian],
                    j % 2 == 0, tebal=tebal)
    else:
        baris_jawaban(ns, rr, uraian, j % 2 == 0, tebal=tebal)
    rr += 1

# --- Valuasi (baris 20-25): label digabung A:B, nilai di C ---
judul_blok(ns, 20, "Valuasi — Harga Beli Wajar")
valuasi_baris = [
    (21, "EBITDA Tahun 2 (dasar valuasi)", ebitda_harapan[2], False),
    (22, "Kelipatan bawah (3×)", KELIPATAN_BAWAH, False),
    (23, "Harga Beli Wajar — Bawah", None, True),
    (24, "Kelipatan atas (5×)", KELIPATAN_ATAS, False),
    (25, "Harga Beli Wajar — Atas", None, True),
]
for rrow, label, nilai, kuning in valuasi_baris:
    ns.merge_cells(start_row=rrow, start_column=1, end_row=rrow, end_column=2)
    c = ns.cell(row=rrow, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    cc = ns.cell(row=rrow, column=2); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    c = ns.cell(row=rrow, column=3, value=nilai)
    c.fill = PatternFill("solid", fgColor=YELLOW if kuning else CREAM); c.border = border
    c.number_format = "#,##0"
    c.font = Font(name="Calibri", size=11, bold=kuning, color=BLACK)
    c.alignment = Alignment(vertical="center", horizontal="right")
    ns.row_dimensions[rrow].height = 20
ns.freeze_panes = "A6"

# ---------- meta.json ----------
normalisasi_harapan = []
for th in (1, 2):
    for uraian in URAIAN_NORMALISASI:
        normalisasi_harapan.append({"tahun": th, "uraian": uraian, "nilai": normalisasi[th][uraian]})
meta = {
    "ebitda_harapan": {"tahun_1": ebitda_harapan[1], "tahun_2": ebitda_harapan[2]},
    "format": "xlsx",
    "hadiah_item_eksklusif": "EKS-12 Lencana Konsultan Internal",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-05",
    "laba_dilaporkan": {"tahun_1": laba_dilaporkan[1], "tahun_2": laba_dilaporkan[2]},
    "normalisasi_harapan": normalisasi_harapan,
    "sheets": ["Instruksi", "Laporan Pemilik", "Normalisasi"],
    "skor_minimum": 85,
    "slug": "tantangan-ekstra-sulit-x-05-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-05",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-05 Office Quest",
    "type": "spreadsheet",
    "valuasi_harapan": {"ebitda_dasar": ebitda_harapan[2], "harga_atas": harga_atas,
                        "harga_bawah": harga_bawah, "kelipatan_atas": KELIPATAN_ATAS,
                        "kelipatan_bawah": KELIPATAN_BAWAH},
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
print("EBITDA ternormalisasi: T1 =", ebitda_harapan[1], "| T2 =", ebitda_harapan[2],
      "| Harga beli wajar:", harga_bawah, "-", harga_atas)
