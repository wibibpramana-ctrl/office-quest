#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-03 Office Quest (xlsx).

Menulis workbook + meta.json dari data yang sama (satu sumber kebenaran,
pola M-09/M-13/S-04/U-19).

Rekonstruksi laporan arus kas metode tidak langsung dari neraca
perbandingan 2025 vs 2026 dan laporan laba rugi 2026. Tanda penyesuaian
modal kerja: piutang naik = kurangi, persediaan naik = kurangi, utang
usaha naik = tambah. Pembuktian akhir: Kas Akhir = Kas di Neraca 2026
(selisih 0).
"""
import json
import math
import os
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-03-office-quest.xlsx")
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

# ---------- Data sumber (semua kelipatan 1.000.000) ----------
# Neraca perbandingan: Kas, Piutang Usaha, Persediaan, Aset Tetap (bruto),
# Akumulasi Depresiasi (negatif), Utang Usaha, Utang Bank, Modal Saham,
# Laba Ditahan. Total Aktiva = Kas + Piutang + Persediaan + Aset Tetap
# + Akumulasi Depresiasi; Total Pasiva = Utang Usaha + Utang Bank +
# Modal Saham + Laba Ditahan.
NERACA_2025 = {
    "Kas": 80_000_000,
    "Piutang Usaha": 120_000_000,
    "Persediaan": 150_000_000,
    "Aset Tetap": 600_000_000,
    "Akumulasi Depresiasi": -180_000_000,
    "Utang Usaha": 90_000_000,
    "Utang Bank": 200_000_000,
    "Modal Saham": 300_000_000,
    "Laba Ditahan": 180_000_000,
}
NERACA_2026 = {
    "Kas": 60_000_000,
    "Piutang Usaha": 160_000_000,
    "Persediaan": 130_000_000,
    "Aset Tetap": 680_000_000,
    "Akumulasi Depresiasi": -200_000_000,
    "Utang Usaha": 110_000_000,
    "Utang Bank": 150_000_000,
    "Modal Saham": 300_000_000,
    "Laba Ditahan": 270_000_000,
}
# Laba Rugi 2026: Beban Operasi sudah termasuk Beban Depresiasi.
LABA_RUGI = {
    "Penjualan": 900_000_000,
    "Harga Pokok Penjualan": 540_000_000,
    "Laba Kotor": 360_000_000,
    "Beban Operasi": 210_000_000,
    "Beban Depresiasi": 30_000_000,
    "Laba Bersih": 150_000_000,
}
# Penjualan satu aset selama 2026 (diberikan di Instruksi).
ASET_JUAL = {
    "harga_pokok": 40_000_000,
    "akumulasi_depresiasi": 10_000_000,
    "nilai_buku": 30_000_000,
    "harga_jual": 35_000_000,
    "laba": 5_000_000,
}

# ---------- Hitung jawaban harapan (Fraction, lalu int) ----------
def total_aktiva(n):
    return (n["Kas"] + n["Piutang Usaha"] + n["Persediaan"] + n["Aset Tetap"]
            + n["Akumulasi Depresiasi"])


def total_pasiva(n):
    return (n["Utang Usaha"] + n["Utang Bank"] + n["Modal Saham"]
            + n["Laba Ditahan"])


for n in (NERACA_2025, NERACA_2026):
    for v in n.values():
        assert v % 1_000_000 == 0, f"nilai neraca {v} bukan kelipatan 1.000.000"
for v in LABA_RUGI.values():
    assert v % 1_000_000 == 0, f"nilai laba rugi {v} bukan kelipatan 1.000.000"
assert total_aktiva(NERACA_2025) == total_pasiva(NERACA_2025), "neraca 2025 tidak balance"
assert total_aktiva(NERACA_2026) == total_pasiva(NERACA_2026), "neraca 2026 tidak balance"
assert (LABA_RUGI["Penjualan"] - LABA_RUGI["Harga Pokok Penjualan"]
        == LABA_RUGI["Laba Kotor"]), "laba kotor tidak cocok"
assert (LABA_RUGI["Laba Kotor"] - LABA_RUGI["Beban Operasi"]
        == LABA_RUGI["Laba Bersih"]), "laba bersih tidak cocok"
assert (ASET_JUAL["harga_pokok"] - ASET_JUAL["akumulasi_depresiasi"]
        == ASET_JUAL["nilai_buku"]), "nilai buku aset yang dijual tidak cocok"
assert (ASET_JUAL["harga_jual"] - ASET_JUAL["nilai_buku"]
        == ASET_JUAL["laba"]), "laba penjualan aset tidak cocok"

pembelian_aset = (NERACA_2026["Aset Tetap"] - NERACA_2025["Aset Tetap"]
                 + ASET_JUAL["harga_pokok"])
assert pembelian_aset % 1_000_000 == 0, "pembelian aset bukan kelipatan 1.000.000"
assert (-NERACA_2026["Akumulasi Depresiasi"]
        == -NERACA_2025["Akumulasi Depresiasi"] + LABA_RUGI["Beban Depresiasi"]
        - ASET_JUAL["akumulasi_depresiasi"]), "akumulasi depresiasi tidak konsisten"
dividen = (NERACA_2025["Laba Ditahan"] + LABA_RUGI["Laba Bersih"]
           - NERACA_2026["Laba Ditahan"])
assert dividen % 1_000_000 == 0, "dividen bukan kelipatan 1.000.000"

d_piutang = NERACA_2026["Piutang Usaha"] - NERACA_2025["Piutang Usaha"]
d_persediaan = NERACA_2026["Persediaan"] - NERACA_2025["Persediaan"]
d_utang = NERACA_2026["Utang Usaha"] - NERACA_2025["Utang Usaha"]
perubahan = [d_piutang, d_persediaan, d_utang]
assert any(x > 0 for x in perubahan) and any(x < 0 for x in perubahan), \
    "perubahan modal kerja harus campuran naik dan turun"
d_bank = NERACA_2026["Utang Bank"] - NERACA_2025["Utang Bank"]

laba_bersih = LABA_RUGI["Laba Bersih"]
beban_dep = LABA_RUGI["Beban Depresiasi"]
laba_jual = ASET_JUAL["laba"]
# Penyesuaian modal kerja (bertanda): piutang naik = kurangi,
# persediaan naik = kurangi, utang usaha naik = tambah.
adj_piutang = -d_piutang
adj_persediaan = -d_persediaan
adj_utang = d_utang
cfo = laba_bersih + beban_dep - laba_jual + adj_piutang + adj_persediaan + adj_utang
cfi = -pembelian_aset + ASET_JUAL["harga_jual"]
cff = d_bank - dividen
kenaikan_kas = cfo + cfi + cff
kas_awal = NERACA_2025["Kas"]
kas_akhir = kas_awal + kenaikan_kas
kas_neraca = NERACA_2026["Kas"]
selisih = kas_akhir - kas_neraca
assert cfo != 0 and cfi != 0 and cff != 0, "ketiga bagian arus kas harus bukan nol"
assert len({cfo, cfi, cff}) == 3, "ketiga bagian arus kas harus berbeda"
assert selisih == 0, f"kas akhir {kas_akhir} != kas neraca {kas_neraca}"

harapan = [
    {"bagian": "Operasi", "uraian": "Laba Bersih", "nilai": laba_bersih},
    {"bagian": "Operasi", "uraian": "Beban Depresiasi", "nilai": beban_dep},
    {"bagian": "Operasi", "uraian": "Laba Penjualan Aset", "nilai": -laba_jual},
    {"bagian": "Operasi", "uraian": "Perubahan Piutang Usaha", "nilai": adj_piutang},
    {"bagian": "Operasi", "uraian": "Perubahan Persediaan", "nilai": adj_persediaan},
    {"bagian": "Operasi", "uraian": "Perubahan Utang Usaha", "nilai": adj_utang},
    {"bagian": "Operasi", "uraian": "Arus Kas Operasi", "nilai": cfo},
    {"bagian": "Investasi", "uraian": "Pembelian Aset Tetap", "nilai": -pembelian_aset},
    {"bagian": "Investasi", "uraian": "Penjualan Aset Tetap",
     "nilai": ASET_JUAL["harga_jual"]},
    {"bagian": "Investasi", "uraian": "Arus Kas Investasi", "nilai": cfi},
    {"bagian": "Pendanaan", "uraian": "Pinjaman Baru / (Pelunasan) Utang Bank",
     "nilai": d_bank},
    {"bagian": "Pendanaan", "uraian": "Pembayaran Dividen", "nilai": -dividen},
    {"bagian": "Pendanaan", "uraian": "Arus Kas Pendanaan", "nilai": cff},
    {"bagian": "Rekap", "uraian": "Kenaikan (Penurunan) Kas Bersih",
     "nilai": kenaikan_kas},
    {"bagian": "Rekap", "uraian": "Kas Akhir (31 Des 2026)", "nilai": kas_akhir},
    {"bagian": "Rekap", "uraian": "Selisih (Kas Akhir - Kas di Neraca)",
     "nilai": selisih},
]
assert len(harapan) == 16, "harus 16 sel jawaban"

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-03 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, karakter_per_baris, tinggi_baris=15):
    """Tinggi total (pt) yang dibutuhkan teks wrap."""
    baris = max(1, math.ceil(len(teks) / karakter_per_baris))
    return baris * tinggi_baris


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
c = ws["A1"]; c.value = "X-03 — Rekonstruksi Laporan Arus Kas Metode Tidak Langsung"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-03"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Rina"),
    ("Jenis", "Studi Kasus — Laporan Arus Kas"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 85"),
    ("Perkiraan", "Tanda plus-minus perubahan modal kerja adalah bagian yang paling sering terbalik."),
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
cerita = ("Akuntan perusahaan dagang tempat Rina bekerja resign di tengah tahun dan hanya "
          "meninggalkan neraca perbandingan dua tahun serta laporan laba rugi. Bank meminta "
          "laporan arus kas — dan laporan itu harus dibuat dari nol dari dua dokumen itu.")
tinggi = tinggi_teks(cerita, 115)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita)
c.font = body_font; c.alignment = wrap
ws.row_dimensions[r].height = math.ceil(tinggi / 2)
ws.row_dimensions[r + 1].height = math.ceil(tinggi / 2)
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cArus Kas\u201d. Di sana ada laporan arus kas metode tidak langsung yang masih kosong (sel kuning). Angka sumbernya ada di sheet \u201cNeraca & Laba Rugi\u201d.",
    "2.  Isi baris \u201cLaba Bersih\u201d \u2014 contoh: ='Neraca & Laba Rugi'!B26. Lalu isi \u201cBeban Depresiasi\u201d \u2014 contoh: ='Neraca & Laba Rugi'!B25 (depresiasi bukan kas, jadi ditambahkan kembali), dan \u201cLaba Penjualan Aset\u201d dengan -5.000.000 \u2014 contoh: =-5000000 (laba = harga jual 35.000.000 dikurangi nilai buku 30.000.000; laba ini bukan dari operasi, jadi dikurangkan).",
    "3.  Isi perubahan modal kerja \u2014 PERHATIAN tanda: Piutang NAIK berarti kas belum masuk = kurangi \u2014 contoh: ='Neraca & Laba Rugi'!B8-'Neraca & Laba Rugi'!C8 (120.000.000 dikurangi 160.000.000 = -40.000.000); Persediaan NAIK = kurangi, TURUN = tambah \u2014 contoh: ='Neraca & Laba Rugi'!B9-'Neraca & Laba Rugi'!C9 (150.000.000 dikurangi 130.000.000 = +20.000.000); Utang Usaha NAIK = tambah (belum dibayar) \u2014 contoh: ='Neraca & Laba Rugi'!C13-'Neraca & Laba Rugi'!B13 (110.000.000 dikurangi 90.000.000 = +20.000.000). Ini bagian yang paling sering terbalik. Lalu \u201cArus Kas Operasi\u201d \u2014 contoh: =SUM(B6:B11).",
    "4.  Isi bagian Investasi: \u201cPembelian Aset Tetap\u201d \u2014 contoh: =-('Neraca & Laba Rugi'!C10-'Neraca & Laba Rugi'!B10+40000000) (Aset Tetap naik 80.000.000 ditambah harga pokok aset yang dijual 40.000.000 = beli 120.000.000, bertanda negatif), dan \u201cPenjualan Aset Tetap\u201d \u2014 contoh: =35000000 (harga jual). Lalu \u201cArus Kas Investasi\u201d \u2014 contoh: =SUM(B15:B16).",
    "5.  Isi bagian Pendanaan: \u201cPinjaman Baru / (Pelunasan) Utang Bank\u201d \u2014 contoh: ='Neraca & Laba Rugi'!C14-'Neraca & Laba Rugi'!B14 (150.000.000 dikurangi 200.000.000 = -50.000.000, pelunasan), dan \u201cPembayaran Dividen\u201d \u2014 contoh: =-('Neraca & Laba Rugi'!B16+'Neraca & Laba Rugi'!B26-'Neraca & Laba Rugi'!C16) (dividen = Laba Ditahan 2025 + Laba Bersih dikurangi Laba Ditahan 2026 = 60.000.000, bertanda negatif). Lalu \u201cArus Kas Pendanaan\u201d \u2014 contoh: =SUM(B20:B21).",
    "6.  Isi blok Rekap: \u201cKenaikan (Penurunan) Kas Bersih\u201d \u2014 contoh: =B12+B17+B22; \u201cKas Akhir (31 Des 2026)\u201d \u2014 contoh: =B25+B26; \u201cSelisih\u201d \u2014 contoh: =B27-B28. Selisih HARUS 0 \u2014 bila tidak 0, periksa lagi tanda perubahan modal kerja.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 85 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, tinggi_teks(s, 115))
    r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Informasi Tambahan — Penjualan Aset Tetap selama 2026"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
info_tambahan = ("Selama 2026 perusahaan menjual satu aset tetap: harga pokok aset yang dijual "
                 "40.000.000, akumulasi depresiasi aset itu 10.000.000 (nilai buku 30.000.000), "
                 "harga jual 35.000.000, sehingga laba penjualan aset 5.000.000. Angka-angka ini "
                 "sudah konsisten dengan perubahan Aset Tetap dan Akumulasi Depresiasi di neraca.")
tinggi = tinggi_teks(info_tambahan, 115)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=info_tambahan)
c.font = body_font; c.alignment = wrap
ws.row_dimensions[r].height = math.ceil(tinggi / 2)
ws.row_dimensions[r + 1].height = math.ceil(tinggi / 2)
r += 3
catatan = ("Catatan penilaian: yang diperiksa adalah semua baris Arus Kas Operasi (Laba Bersih, "
           "Beban Depresiasi, Laba Penjualan Aset, tiga perubahan modal kerja, dan totalnya), "
           "Arus Kas Investasi (Pembelian dan Penjualan Aset Tetap serta totalnya), Arus Kas "
           "Pendanaan (Utang Bank dan Dividen serta totalnya), dan blok Rekap (Kenaikan Kas "
           "Bersih, Kas Akhir, dan Selisih yang harus 0). Satu sel salah mengurangi skor; "
           "syarat lulus skor \u2265 85.")
tinggi = tinggi_teks(catatan, 115)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan)
c.font = small_font; c.alignment = wrap
ws.row_dimensions[r].height = math.ceil(tinggi / 2)
ws.row_dimensions[r + 1].height = math.ceil(tinggi / 2)

# ---------- Sheet 2: Neraca & Laba Rugi ----------
ds = wb.create_sheet("Neraca & Laba Rugi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [36, 22, 22]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:C1")
c = ds["A1"]; c.value = "Neraca Perbandingan & Laporan Laba Rugi — Dokumen yang Ditinggalkan Akuntan"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:C2")
c = ds["A2"]; c.value = "X-03  •  Rekonstruksi Laporan Arus Kas Metode Tidak Langsung  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:C3")
c = ds["A3"]; c.value = "Semua angka di sheet ini sudah terisi — ini dokumen sumbernya. Akumulasi Depresiasi ditampilkan negatif (pengurang Aset Tetap)."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

# --- Neraca Perbandingan ---
ds.merge_cells("A5:C5")
c = ds["A5"]; c.value = "Neraca Perbandingan (Rp)"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[5].height = 20
for i, h in enumerate(["Pos", "31 Des 2025 (Rp)", "31 Des 2026 (Rp)"], 1):
    c = ds.cell(row=6, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[6].height = 22

neraca_baris = [
    ("Kas", "Kas"),
    ("Piutang Usaha", "Piutang Usaha"),
    ("Persediaan", "Persediaan"),
    ("Aset Tetap", "Aset Tetap"),
    ("Akumulasi Depresiasi", "Akumulasi Depresiasi"),
    ("Total Aktiva", None),
    ("Utang Usaha", "Utang Usaha"),
    ("Utang Bank", "Utang Bank"),
    ("Modal Saham", "Modal Saham"),
    ("Laba Ditahan", "Laba Ditahan"),
    ("Total Pasiva", None),
]
rr = 7
for label, kunci in neraca_baris:
    is_total = kunci is None
    fill = PatternFill("solid", fgColor=CREAM2) if is_total else (
        PatternFill("solid", fgColor=CREAM) if (rr % 2 == 1) else PatternFill("solid", fgColor=WHITE))
    fnt = label_font if is_total else body_font
    c = ds.cell(row=rr, column=1, value=label); c.font = fnt; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    if is_total:
        v25 = total_aktiva(NERACA_2025) if label == "Total Aktiva" else total_pasiva(NERACA_2025)
        v26 = total_aktiva(NERACA_2026) if label == "Total Aktiva" else total_pasiva(NERACA_2026)
    else:
        v25, v26 = NERACA_2025[kunci], NERACA_2026[kunci]
    for col, v in ((2, v25), (3, v26)):
        c = ds.cell(row=rr, column=col, value=v); c.font = fnt; c.fill = fill; c.border = border
        c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    ds.row_dimensions[rr].height = 16
    rr += 1
# rr sekarang 18 (baris kosong pemisah)

# --- Laporan Laba Rugi 2026 ---
ds.merge_cells(start_row=19, start_column=1, end_row=19, end_column=3)
c = ds.cell(row=19, column=1, value="Laporan Laba Rugi Tahun 2026 (Rp)"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[19].height = 20
ds.merge_cells(start_row=20, start_column=1, end_row=20, end_column=1)
c = ds.cell(row=20, column=1, value="Pos"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.merge_cells(start_row=20, start_column=2, end_row=20, end_column=3)
c = ds.cell(row=20, column=2, value="Jumlah (Rp)"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.cell(row=20, column=3).fill = PatternFill("solid", fgColor=GREEN)
ds.cell(row=20, column=3).border = border
ds.row_dimensions[20].height = 22

lr_baris = [
    ("Penjualan", "Penjualan", False),
    ("Harga Pokok Penjualan", "Harga Pokok Penjualan", False),
    ("Laba Kotor", "Laba Kotor", True),
    ("Beban Operasi", "Beban Operasi", False),
    ("    di antaranya: Beban Depresiasi", "Beban Depresiasi", False),
    ("Laba Bersih", "Laba Bersih", True),
]
rr = 21
for label, kunci, is_total in lr_baris:
    fill = PatternFill("solid", fgColor=CREAM2) if is_total else (
        PatternFill("solid", fgColor=CREAM) if (rr % 2 == 1) else PatternFill("solid", fgColor=WHITE))
    fnt = label_font if is_total else body_font
    c = ds.cell(row=rr, column=1, value=label); c.font = fnt; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    ds.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=3)
    c = ds.cell(row=rr, column=2, value=LABA_RUGI[kunci]); c.font = fnt; c.fill = fill; c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    ds.cell(row=rr, column=3).fill = fill
    ds.cell(row=rr, column=3).border = border
    ds.row_dimensions[rr].height = 16
    rr += 1
# rr sekarang 27 (baris kosong pemisah)
info_nota = ("Catatan: dividen tahun 2026 TIDAK ditulis di sheet ini — hitung sendiri dari "
             "perubahan Laba Ditahan (Laba Ditahan 2025 + Laba Bersih \u2212 Laba Ditahan 2026). "
             "Beban Operasi sudah termasuk Beban Depresiasi di atas.")
tinggi = tinggi_teks(info_nota, 95)
ds.merge_cells(start_row=28, start_column=1, end_row=29, end_column=3)
c = ds.cell(row=28, column=1, value=info_nota)
c.font = small_font; c.alignment = wrap
ds.row_dimensions[28].height = math.ceil(tinggi / 2)
ds.row_dimensions[29].height = math.ceil(tinggi / 2)

ds.freeze_panes = "A7"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Arus Kas ----------
ak = wb.create_sheet("Arus Kas")
ak.sheet_properties.pageSetUpPr.fitToPage = True
ak.page_setup.orientation = "portrait"; ak.page_setup.paperSize = ak.PAPERSIZE_A4
ak.page_setup.fitToWidth = 1; ak.page_setup.fitToHeight = 1
ak.print_title_rows = "1:4"
widths = [52, 24]
for i, w in enumerate(widths, 1):
    ak.column_dimensions[get_column_letter(i)].width = w

ak.merge_cells("A1:B1")
c = ak["A1"]; c.value = "Laporan Arus Kas — Metode Tidak Langsung Tahun 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ak.row_dimensions[1].height = 30
ak.merge_cells("A2:B2")
c = ak["A2"]; c.value = "X-03  •  Rekonstruksi Laporan Arus Kas Metode Tidak Langsung  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ak.row_dimensions[2].height = 18
ak.merge_cells("A3:B3")
c = ak["A3"]; c.value = "Isi sel kuning dengan angka bertanda: kenaikan piutang/persediaan negatif, kenaikan utang usaha positif, pembelian aset dan dividen negatif."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ak.row_dimensions[3].height = 28
c = ak.cell(row=4, column=1, value="Uraian"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
c = ak.cell(row=4, column=2, value="Jumlah (Rp)"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ak.row_dimensions[4].height = 22

blok = [
    ("Arus Kas dari Aktivitas Operasi", [
        ("Laba Bersih", False),
        ("Beban Depresiasi", False),
        ("Laba Penjualan Aset", False),
        ("Perubahan Piutang Usaha", False),
        ("Perubahan Persediaan", False),
        ("Perubahan Utang Usaha", False),
        ("Arus Kas Operasi", True),
    ]),
    ("Arus Kas dari Aktivitas Investasi", [
        ("Pembelian Aset Tetap", False),
        ("Penjualan Aset Tetap", False),
        ("Arus Kas Investasi", True),
    ]),
    ("Arus Kas dari Aktivitas Pendanaan", [
        ("Pinjaman Baru / (Pelunasan) Utang Bank", False),
        ("Pembayaran Dividen", False),
        ("Arus Kas Pendanaan", True),
    ]),
    ("Rekap Kas", [
        ("Kas Awal (1 Jan 2026)", "terisi"),
        ("Kenaikan (Penurunan) Kas Bersih", False),
        ("Kas Akhir (31 Des 2026)", True),
        ("Kas di Neraca 31 Des 2026", "terisi"),
        ("Selisih (Kas Akhir - Kas di Neraca)", True),
    ]),
]
rr = 5
for judul, baris in blok:
    ak.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    c = ak.cell(row=rr, column=1, value=judul); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
    ak.row_dimensions[rr].height = 20
    rr += 1
    for label, jenis in baris:
        is_total = jenis is True
        if jenis == "terisi":
            v = kas_awal if "Kas Awal" in label else kas_neraca
            fill = PatternFill("solid", fgColor=CREAM2)
            fnt = label_font
            c = ak.cell(row=rr, column=1, value=label); c.font = fnt; c.fill = fill; c.border = border
            c.alignment = Alignment(vertical="center")
            c = ak.cell(row=rr, column=2, value=v); c.font = fnt; c.fill = fill; c.border = border
            c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
        else:
            fnt = label_font if is_total else body_font
            fill_row = PatternFill("solid", fgColor=CREAM2) if is_total else (
                PatternFill("solid", fgColor=CREAM) if (rr % 2 == 0) else PatternFill("solid", fgColor=WHITE))
            c = ak.cell(row=rr, column=1, value=label); c.font = fnt; c.fill = fill_row; c.border = border
            c.alignment = Alignment(vertical="center")
            c = ak.cell(row=rr, column=2, value=None)
            c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
            c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
        ak.row_dimensions[rr].height = 16
        rr += 1
    rr += 1  # baris kosong pemisah antar blok

ak.freeze_panes = "A5"
ak.sheet_properties.pageSetUpPr.fitToPage = True
print(f"Neraca 2025: Aktiva {total_aktiva(NERACA_2025):,} = Pasiva {total_pasiva(NERACA_2025):,}")
print(f"Neraca 2026: Aktiva {total_aktiva(NERACA_2026):,} = Pasiva {total_pasiva(NERACA_2026):,}")
print(f"Laba Bersih: {laba_bersih:,}; Pembelian Aset: {pembelian_aset:,}; Dividen: {dividen:,}")
print(f"CFO: {cfo:,}; CFI: {cfi:,}; CFF: {cff:,}; Kenaikan Kas: {kenaikan_kas:,}")
print(f"Kas Awal: {kas_awal:,}; Kas Akhir: {kas_akhir:,}; Kas Neraca: {kas_neraca:,}; Selisih: {selisih}")
wb.save(OUT)
print("Saved:", OUT)

# ---------- meta.json (satu sumber kebenaran dengan generator) ----------
meta = {
    "arus_kas_harapan": harapan,
    "arus_kas_investasi": cfi,
    "arus_kas_operasional": cfo,
    "arus_kas_pendanaan": cff,
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kas_akhir": kas_akhir,
    "kas_awal": kas_awal,
    "kas_neraca": kas_neraca,
    "kode_tantangan": "X-03",
    "selisih": selisih,
    "sheets": ["Instruksi", "Neraca & Laba Rugi", "Arus Kas"],
    "skor_minimum": 85,
    "slug": "tantangan-ekstra-sulit-x-03-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-03",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-03 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")
print("Saved:", META)
