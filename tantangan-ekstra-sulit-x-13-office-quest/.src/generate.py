#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-13 Office Quest (xlsx).

Konsolidasi multi mata uang: neraca dan laba rugi anak perusahaan (USD)
diterjemahkan ke rupiah — aset & utang memakai kurs penutup, modal memakai
kurs historis, laba rugi memakai kurs rata-rata — lalu selisih kurs
penjabaran dihitung sebagai angka penyeimbang dan digabungkan ke laporan
induk dengan eliminasi investasi pada anak perusahaan.
"""
import json
import math
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-13-office-quest.xlsx")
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

# ---------- Data (semua nilai USD kelipatan 2.000) ----------
# Neraca anak perusahaan (USD) — TERISI di sheet Laporan Anak Perusahaan.
NERACA_USD = {
    "Kas": 60000,
    "Piutang": 100000,
    "Persediaan": 80000,
    "Aset Tetap": 260000,
    "Utang Usaha": 70000,
    "Utang Bank": 130000,
    "Modal Saham": 180000,
    "Laba Ditahan Awal": 80000,
    "Laba Bersih Tahun Berjalan": 40000,
}
# Laba rugi anak perusahaan (USD).
LABA_RUGI_USD = {
    "Penjualan": 600000,
    "HPP": 360000,
    "Beban Operasi": 200000,
}
# Kurs yang diberikan (Rp/USD).
KURS_PENUTUP = 16000
KURS_HISTORIS = 15000
KURS_RATA_RATA = 15500
# Laporan induk (Rp).
INDUK = {
    "Aktiva Induk": 12000000000,
    "Utang Induk": 5000000000,
    "Modal Induk": 7000000000,
    "Penjualan Induk": 20000000000,
    "Laba Bersih Induk": 2000000000,
}

# ---------- Hitungan harapan (satu sumber kebenaran) ----------
AKTIVA_USD = (NERACA_USD["Kas"] + NERACA_USD["Piutang"]
              + NERACA_USD["Persediaan"] + NERACA_USD["Aset Tetap"])
UTANG_USD = NERACA_USD["Utang Usaha"] + NERACA_USD["Utang Bank"]
MODAL_USD = (NERACA_USD["Modal Saham"] + NERACA_USD["Laba Ditahan Awal"]
             + NERACA_USD["Laba Bersih Tahun Berjalan"])
LABA_KOTOR_USD = LABA_RUGI_USD["Penjualan"] - LABA_RUGI_USD["HPP"]
LABA_BERSIH_USD = LABA_KOTOR_USD - LABA_RUGI_USD["Beban Operasi"]
INVESTASI = NERACA_USD["Modal Saham"] * KURS_HISTORIS

# Asersi rancangan (gagal keras bila angka melanggar syarat).
assert AKTIVA_USD == UTANG_USD + MODAL_USD, (AKTIVA_USD, UTANG_USD, MODAL_USD)
assert LABA_BERSIH_USD == NERACA_USD["Laba Bersih Tahun Berjalan"], LABA_BERSIH_USD
assert all(v % 2000 == 0 for v in list(NERACA_USD.values()) + list(LABA_RUGI_USD.values()))
assert INDUK["Aktiva Induk"] == INDUK["Utang Induk"] + INDUK["Modal Induk"]
assert INVESTASI == 2700000000

JENIS_KURS_NERACA = {
    "Kas": "Penutup", "Piutang": "Penutup", "Persediaan": "Penutup",
    "Aset Tetap": "Penutup", "Total Aktiva": "Penutup",
    "Utang Usaha": "Penutup", "Utang Bank": "Penutup", "Total Utang": "Penutup",
    "Modal Saham": "Historis",
}


def kurs_untuk(jenis):
    return {"Penutup": KURS_PENUTUP, "Historis": KURS_HISTORIS,
            "Rata-rata": KURS_RATA_RATA}[jenis]


# Terjemahan neraca (per akun).
NERACA_URUTAN = ["Kas", "Piutang", "Persediaan", "Aset Tetap", "Total Aktiva",
                 "Utang Usaha", "Utang Bank", "Total Utang", "Modal Saham"]
NERACA_USD_LENGKAP = dict(NERACA_USD)
NERACA_USD_LENGKAP["Total Aktiva"] = AKTIVA_USD
NERACA_USD_LENGKAP["Total Utang"] = UTANG_USD
terjemahan = {}
for akun in NERACA_URUTAN:
    jenis = JENIS_KURS_NERACA[akun]
    kurs = kurs_untuk(jenis)
    terjemahan[akun] = {"usd": NERACA_USD_LENGKAP[akun], "jenis_kurs": jenis,
                        "kurs": kurs, "nilai_rp": NERACA_USD_LENGKAP[akun] * kurs}

# Terjemahan laba rugi (per baris).
LABA_RUGI_URUTAN = ["Penjualan", "HPP", "Laba Kotor", "Beban Operasi", "Laba Bersih"]
LABA_RUGI_USD_LENGKAP = dict(LABA_RUGI_USD)
LABA_RUGI_USD_LENGKAP["Laba Kotor"] = LABA_KOTOR_USD
LABA_RUGI_USD_LENGKAP["Laba Bersih"] = LABA_BERSIH_USD
laba_rugi = {}
for baris in LABA_RUGI_URUTAN:
    laba_rugi[baris] = {"usd": LABA_RUGI_USD_LENGKAP[baris], "jenis_kurs": "Rata-rata",
                        "kurs": KURS_RATA_RATA,
                        "nilai_rp": LABA_RUGI_USD_LENGKAP[baris] * KURS_RATA_RATA}

# Laba ditahan, selisih kurs, total modal anak.
LDA_AWAL_RP = NERACA_USD["Laba Ditahan Awal"] * KURS_HISTORIS
LB_RP = laba_rugi["Laba Bersih"]["nilai_rp"]
LDA_AKHIR_RP = LDA_AWAL_RP + LB_RP
SELISIH_KURS = (terjemahan["Total Aktiva"]["nilai_rp"]
                - terjemahan["Total Utang"]["nilai_rp"]
                - terjemahan["Modal Saham"]["nilai_rp"] - LDA_AKHIR_RP)
TOTAL_MODAL_ANAK_RP = (terjemahan["Modal Saham"]["nilai_rp"] + LDA_AKHIR_RP + SELISIH_KURS)
PEMBUKTIAN_ANAK = (terjemahan["Total Aktiva"]["nilai_rp"]
                   - terjemahan["Total Utang"]["nilai_rp"] - TOTAL_MODAL_ANAK_RP)

# Konsolidasi dengan induk.
AKTIVA_GAB = INDUK["Aktiva Induk"] + terjemahan["Total Aktiva"]["nilai_rp"] - INVESTASI
UTANG_GAB = INDUK["Utang Induk"] + terjemahan["Total Utang"]["nilai_rp"]
MODAL_GAB = INDUK["Modal Induk"] + TOTAL_MODAL_ANAK_RP - INVESTASI
PEMBUKTIAN_GAB = AKTIVA_GAB - UTANG_GAB - MODAL_GAB

# Asersi rancangan lanjutan.
assert SELISIH_KURS != 0, "selisih kurs harus tidak nol supaya benar-benar diuji"
assert SELISIH_KURS == 280000000
assert PEMBUKTIAN_ANAK == 0 and PEMBUKTIAN_GAB == 0
assert AKTIVA_GAB > 0 and UTANG_GAB > 0 and MODAL_GAB > 0
semua_rp = ([t["nilai_rp"] for t in terjemahan.values()]
            + [l["nilai_rp"] for l in laba_rugi.values()]
            + [LDA_AWAL_RP, LB_RP, LDA_AKHIR_RP, SELISIH_KURS, TOTAL_MODAL_ANAK_RP,
               AKTIVA_GAB, UTANG_GAB, MODAL_GAB] + list(INDUK.values()) + [INVESTASI])
assert all(v % 1000000 == 0 for v in semua_rp), "semua nilai Rp harus kelipatan 1.000.000"
assert laba_rugi["Laba Kotor"]["nilai_rp"] == (laba_rugi["Penjualan"]["nilai_rp"]
                                               - laba_rugi["HPP"]["nilai_rp"])
assert laba_rugi["Laba Bersih"]["nilai_rp"] == (laba_rugi["Laba Kotor"]["nilai_rp"]
                                                - laba_rugi["Beban Operasi"]["nilai_rp"])

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-13 Office Quest"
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
c = ws["A1"]; c.value = "X-13 — Konsolidasi Multi Mata Uang"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-13"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Rina"),
    ("Jenis", "Studi Kasus — Konsolidasi / Selisih Kurs"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 85"),
    ("Perkiraan", "Memakai kurs yang salah untuk satu kelompok akun membuat selisih kursnya tidak masuk akal — dan itu yang dinilai."),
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
cerita = ("Anak perusahaan di Singapura melaporkan dalam dolar AS, sementara kantor pusat di Jakarta "
          "menyusun laporan dalam rupiah. Rina minta laporan anak itu diterjemahkan ke rupiah — aset, utang, "
          "modal, dan pendapatan masing-masing punya aturan kursnya sendiri — lalu digabungkan ke laporan induk. "
          "Satu kurs yang salah dipakai bisa membuat selisih kursnya tidak masuk akal.")
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita); c.font = body_font; c.alignment = wrap
ws.row_dimensions[r].height = 28; ws.row_dimensions[r + 1].height = 28
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = section_font; r += 1
steps = [
    "1.  Buka sheet “Laporan Anak Perusahaan”. Di sana sudah terisi Neraca dan Laba Rugi anak perusahaan dalam dolar AS (USD), tiga kurs yang diberikan, dan Laporan Induk dalam rupiah. Aturan kurs: Aset dan Utang memakai Kurs Penutup; Modal Saham dan Laba Ditahan Awal memakai Kurs Historis; semua baris Laba Rugi memakai Kurs Rata-rata.",
    "2.  Isi Blok 1 sheet “Konsolidasi” — Terjemahan Neraca. Tulis kurs yang dipakai tiap akun di kolom Kurs — contoh Kas: ='Laporan Anak Perusahaan'!B30 — lalu Nilai Rp = USD × Kurs — contoh: =B7*D7. Total Aktiva dan Total Utang dijumlah dari baris di atasnya — contoh: =SUM(E7:E10).",
    "3.  Isi Blok 2 — Terjemahan Laba Rugi. Semua baris memakai Kurs Rata-rata — contoh Penjualan: ='Laporan Anak Perusahaan'!B32, lalu Nilai Rp =B19*D19. Laba Kotor = Penjualan − HPP — contoh: =E19-E20 — dan Laba Bersih = Laba Kotor − Beban Operasi — contoh: =E21-E22.",
    "4.  Isi Blok 3 — Laba Ditahan Akhir. Laba Ditahan Awal (Rp) = Laba Ditahan Awal (USD) × Kurs Historis — contoh: ='Laporan Anak Perusahaan'!B16*'Laporan Anak Perusahaan'!B31. Laba Bersih Tahun Berjalan (Rp) diambil dari Blok 2 — contoh: =E23 — lalu Laba Ditahan Akhir = keduanya dijumlah — contoh: =E27+E28.",
    "5.  Isi Selisih Kurs Penjabaran = Total Aktiva Rp − Total Utang Rp − Modal Saham Rp − Laba Ditahan Akhir Rp — contoh: =E11-E14-E30-E29. Ini angka penyeimbang — boleh positif atau negatif, jangan dipaksa 0. Lalu Total Modal Anak = Modal Saham Rp + Laba Ditahan Akhir Rp + Selisih Kurs — contoh: =E30+E29+E31 — dan Pembuktian Neraca Anak = Total Aktiva Rp − Total Utang Rp − Total Modal Anak — contoh: =E11-E14-E32 — HARUS 0.",
    "6.  Isi Konsolidasi dengan Induk. Total Aktiva Gabungan = Aktiva Induk + Total Aktiva Anak Rp − Investasi pada Anak — contoh: ='Laporan Anak Perusahaan'!B36+E11-'Laporan Anak Perusahaan'!B41. Total Utang Gabungan = Utang Induk + Total Utang Anak Rp — contoh: ='Laporan Anak Perusahaan'!B37+E14. Total Modal Gabungan = Modal Induk + Total Modal Anak Rp − Investasi pada Anak — contoh: ='Laporan Anak Perusahaan'!B38+E32-'Laporan Anak Perusahaan'!B41. Investasi pada Anak dieliminasi di Aktiva dan di Modal — jangan dieliminasi di Utang.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 85 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, math.ceil(len(s) / 130) * 15)
    r += 1
r += 1
catatan = ("Catatan penilaian: yang diperiksa adalah semua sel kuning di sheet Konsolidasi: terjemahan tiap akun "
           "neraca dan tiap baris laba rugi, Laba Ditahan Akhir, Selisih Kurs Penjabaran, Total Modal Anak, kedua "
           "Pembuktian (harus 0), dan tiga total gabungan. Memakai kurs yang salah untuk satu kelompok akun membuat "
           "selisih kursnya tidak masuk akal — dan itu yang dinilai.")
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan); c.font = small_font; c.alignment = wrap
ws.row_dimensions[r].height = 28; ws.row_dimensions[r + 1].height = 28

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


def baris_nilai(ws_, row, label, nilai, ket, genap, tebal=False):
    fill = PatternFill("solid", fgColor=CREAM) if genap else PatternFill("solid", fgColor=WHITE)
    f = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    c = ws_.cell(row=row, column=1, value=label); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ws_.cell(row=row, column=2, value=nilai); c.font = f; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    c = ws_.cell(row=row, column=3, value=ket); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws_.row_dimensions[row].height = 16


def baris_terjemahan(ws_, row, label, usd, jenis, genap, tebal=False):
    """Satu baris Blok 1/2: USD + Jenis Kurs terisi, Kurs + Nilai Rp kuning kosong."""
    fill = PatternFill("solid", fgColor=CREAM) if genap else PatternFill("solid", fgColor=WHITE)
    f = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    c = ws_.cell(row=row, column=1, value=label); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ws_.cell(row=row, column=2, value=usd); c.font = f; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    c = ws_.cell(row=row, column=3, value=jenis); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    for col in (4, 5):
        c = ws_.cell(row=row, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        c.number_format = "#,##0"
    ws_.row_dimensions[row].height = 16


def baris_blok3(ws_, row, label, genap, tebal=False):
    """Satu baris Blok 3: label digabung A:D, jawaban kuning kosong di E."""
    ws_.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    c = ws_.cell(row=row, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    for col in (2, 3, 4):
        cc = ws_.cell(row=row, column=col)
        cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    c = ws_.cell(row=row, column=5, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    c.font = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    c.alignment = Alignment(vertical="center", horizontal="right")
    ws_.row_dimensions[row].height = 20

# ---------- Sheet 2: Laporan Anak Perusahaan ----------
lp = wb.create_sheet("Laporan Anak Perusahaan")
lp.sheet_properties.pageSetUpPr.fitToPage = True
lp.page_setup.orientation = "portrait"; lp.page_setup.paperSize = lp.PAPERSIZE_A4
lp.page_setup.fitToWidth = 1; lp.page_setup.fitToHeight = 0
lp.print_title_rows = "1:3"
for i, w in enumerate([44, 22, 44], 1):
    lp.column_dimensions[get_column_letter(i)].width = w
judul_sheet(lp, 3, "Laporan Anak Perusahaan — Neraca & Laba Rugi (USD) dan Laporan Induk (Rp)",
            "X-13  •  Konsolidasi Multi Mata Uang  •  Pemberi: Rina",
            "Semua angka di bawah ini sudah terisi — ini laporan anak perusahaan dalam USD, kurs yang diberikan, dan laporan induk dalam rupiah. Jangan mengubahnya; pakai untuk menghitung sheet “Konsolidasi”.")

judul_blok(lp, 5, "Neraca Anak Perusahaan (USD)")
header_tabel(lp, 6, ["Uraian", "Nilai (USD)", "Keterangan"])
neraca_label = [
    ("Kas", NERACA_USD["Kas"], "Aset lancar", False),
    ("Piutang", NERACA_USD["Piutang"], "Aset lancar", False),
    ("Persediaan", NERACA_USD["Persediaan"], "Aset lancar", False),
    ("Aset Tetap", NERACA_USD["Aset Tetap"], "Aset tidak lancar", False),
    ("Total Aktiva", AKTIVA_USD, "Jumlah aset", True),
    ("Utang Usaha", NERACA_USD["Utang Usaha"], "Utang lancar", False),
    ("Utang Bank", NERACA_USD["Utang Bank"], "Utang jangka panjang", False),
    ("Total Utang", UTANG_USD, "Jumlah utang", True),
    ("Modal Saham", NERACA_USD["Modal Saham"], "Modal disetor anak", False),
    ("Laba Ditahan Awal", NERACA_USD["Laba Ditahan Awal"], "Saldo awal tahun berjalan", False),
    ("Laba Bersih Tahun Berjalan", NERACA_USD["Laba Bersih Tahun Berjalan"], "Sama dengan Laba Bersih di Laba Rugi", False),
    ("Total Modal", MODAL_USD, "Jumlah modal", True),
]
rr = 7
for label, nilai, ket, tebal in neraca_label:
    baris_nilai(lp, rr, label, nilai, ket, (rr - 7) % 2 == 0, tebal=tebal)
    rr += 1

judul_blok(lp, 20, "Laba Rugi Anak Perusahaan (USD)")
header_tabel(lp, 21, ["Uraian", "Nilai (USD)", "Keterangan"])
lr_label = [
    ("Penjualan", LABA_RUGI_USD["Penjualan"], "Pendapatan tahun berjalan", False),
    ("HPP", LABA_RUGI_USD["HPP"], "Harga pokok penjualan", False),
    ("Laba Kotor", LABA_KOTOR_USD, "Penjualan − HPP", True),
    ("Beban Operasi", LABA_RUGI_USD["Beban Operasi"], "Beban usaha tahun berjalan", False),
    ("Laba Bersih", LABA_BERSIH_USD, "Laba Kotor − Beban Operasi", True),
]
rr = 22
for label, nilai, ket, tebal in lr_label:
    baris_nilai(lp, rr, label, nilai, ket, (rr - 22) % 2 == 0, tebal=tebal)
    rr += 1

judul_blok(lp, 28, "Kurs yang Diberikan (Rp/USD)")
header_tabel(lp, 29, ["Kurs", "Nilai (Rp/USD)", "Dipakai untuk"])
kurs_label = [
    ("Kurs Penutup", KURS_PENUTUP, "Aset dan Utang", False),
    ("Kurs Historis", KURS_HISTORIS, "Modal Saham dan Laba Ditahan Awal", False),
    ("Kurs Rata-rata", KURS_RATA_RATA, "Semua baris Laba Rugi", False),
]
rr = 30
for label, nilai, ket, tebal in kurs_label:
    baris_nilai(lp, rr, label, nilai, ket, (rr - 30) % 2 == 0, tebal=tebal)
    rr += 1

judul_blok(lp, 34, "Laporan Induk (Rp)")
header_tabel(lp, 35, ["Uraian", "Nilai (Rp)", "Keterangan"])
induk_label = [
    ("Aktiva Induk", INDUK["Aktiva Induk"], "Total aktiva kantor pusat", False),
    ("Utang Induk", INDUK["Utang Induk"], "Total utang kantor pusat", False),
    ("Modal Induk", INDUK["Modal Induk"], "Total modal kantor pusat", False),
    ("Penjualan Induk", INDUK["Penjualan Induk"], "Pendapatan kantor pusat", False),
    ("Laba Bersih Induk", INDUK["Laba Bersih Induk"], "Laba bersih kantor pusat", False),
    ("Investasi pada Anak Perusahaan", INVESTASI, "Modal Saham Anak × Kurs Historis — dieliminasi di konsolidasi", False),
]
rr = 36
for label, nilai, ket, tebal in induk_label:
    baris_nilai(lp, rr, label, nilai, ket, (rr - 36) % 2 == 0, tebal=tebal)
    rr += 1
lp.freeze_panes = "A4"

# ---------- Sheet 3: Konsolidasi ----------
ks = wb.create_sheet("Konsolidasi")
ks.sheet_properties.pageSetUpPr.fitToPage = True
ks.page_setup.orientation = "portrait"; ks.page_setup.paperSize = ks.PAPERSIZE_A4
ks.page_setup.fitToWidth = 1; ks.page_setup.fitToHeight = 0
ks.print_title_rows = "1:3"
for i, w in enumerate([38, 20, 14, 18, 22], 1):
    ks.column_dimensions[get_column_letter(i)].width = w
judul_sheet(ks, 5, "Konsolidasi — Terjemahan & Laporan Gabungan",
            "X-13  •  Konsolidasi Multi Mata Uang  •  Pemberi: Rina",
            "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Kurs Penutup untuk aset dan utang, Kurs Historis untuk modal, Kurs Rata-rata untuk laba rugi. Kedua Pembuktian harus 0.")

judul_blok(ks, 5, "Blok 1 — Terjemahan Neraca Anak (USD → Rp)", ncols=5)
header_tabel(ks, 6, ["Akun", "Nilai (USD)", "Jenis Kurs", "Kurs (Rp/USD)", "Nilai (Rp)"])
rr = 7
for j, akun in enumerate(NERACA_URUTAN):
    tebal = akun in ("Total Aktiva", "Total Utang")
    baris_terjemahan(ks, rr, akun, terjemahan[akun]["usd"], terjemahan[akun]["jenis_kurs"],
                     j % 2 == 0, tebal=tebal)
    rr += 1

judul_blok(ks, 17, "Blok 2 — Terjemahan Laba Rugi Anak (USD → Rp)", ncols=5)
header_tabel(ks, 18, ["Baris", "Nilai (USD)", "Jenis Kurs", "Kurs (Rp/USD)", "Nilai (Rp)"])
rr = 19
for j, baris in enumerate(LABA_RUGI_URUTAN):
    tebal = baris in ("Laba Kotor", "Laba Bersih")
    baris_terjemahan(ks, rr, baris, laba_rugi[baris]["usd"], laba_rugi[baris]["jenis_kurs"],
                     j % 2 == 0, tebal=tebal)
    rr += 1

judul_blok(ks, 25, "Blok 3 — Laba Ditahan, Selisih Kurs & Konsolidasi", ncols=5)
ks.merge_cells("A26:D26")
c = ks.cell(row=26, column=1, value="Uraian"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
for col in (2, 3, 4):
    cc = ks.cell(row=26, column=col)
    cc.fill = PatternFill("solid", fgColor=GREEN); cc.border = border
c = ks.cell(row=26, column=5, value="Nilai (Rp)"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ks.row_dimensions[26].height = 22
blok3_a = [
    (27, "Laba Ditahan Awal (Rp)", False),
    (28, "+ Laba Bersih Tahun Berjalan (Rp)", False),
    (29, "Laba Ditahan Akhir (Rp)", True),
    (30, "Modal Saham (Rp)", False),
    (31, "Selisih Kurs Penjabaran (Rp)", False),
    (32, "Total Modal Anak (Rp)", True),
    (33, "Pembuktian Neraca Anak (Rp) — HARUS 0", True),
]
for rrow, label, tebal in blok3_a:
    baris_blok3(ks, rrow, label, (rrow - 27) % 2 == 0, tebal=tebal)
judul_blok(ks, 34, "Konsolidasi dengan Induk", ncols=5)
blok3_b = [
    (35, "Total Aktiva Gabungan (Rp)", True),
    (36, "Total Utang Gabungan (Rp)", True),
    (37, "Total Modal Gabungan (Rp)", True),
    (38, "Pembuktian Gabungan (Rp) — HARUS 0", True),
]
for rrow, label, tebal in blok3_b:
    baris_blok3(ks, rrow, label, (rrow - 35) % 2 == 0, tebal=tebal)
ks.freeze_panes = "A4"

# ---------- meta.json ----------
terjemahan_harapan = [{"akun": a, "usd": terjemahan[a]["usd"],
                       "jenis_kurs": terjemahan[a]["jenis_kurs"],
                       "kurs": terjemahan[a]["kurs"],
                       "nilai_rp": terjemahan[a]["nilai_rp"]} for a in NERACA_URUTAN]
laba_rugi_harapan = [{"baris": b, "usd": laba_rugi[b]["usd"],
                      "jenis_kurs": laba_rugi[b]["jenis_kurs"],
                      "kurs": laba_rugi[b]["kurs"],
                      "nilai_rp": laba_rugi[b]["nilai_rp"]} for b in LABA_RUGI_URUTAN]
meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-13",
    "konsolidasi_harapan": {
        "investasi_pada_anak": INVESTASI,
        "pembuktian_gabungan": PEMBUKTIAN_GAB,
        "pembuktian_neraca_anak": PEMBUKTIAN_ANAK,
        "total_aktiva_gabungan": AKTIVA_GAB,
        "total_modal_anak_rp": TOTAL_MODAL_ANAK_RP,
        "total_modal_gabungan": MODAL_GAB,
        "total_utang_gabungan": UTANG_GAB,
    },
    "kurs_harapan": {"historis": KURS_HISTORIS, "penutup": KURS_PENUTUP,
                     "rata_rata": KURS_RATA_RATA},
    "laba_ditahan_harapan": {"akhir_rp": LDA_AKHIR_RP, "awal_rp": LDA_AWAL_RP,
                             "awal_usd": NERACA_USD["Laba Ditahan Awal"],
                             "laba_bersih_rp": LB_RP},
    "laba_rugi_harapan": laba_rugi_harapan,
    "selisih_kurs": SELISIH_KURS,
    "sheets": ["Instruksi", "Laporan Anak Perusahaan", "Konsolidasi"],
    "skor_minimum": 85,
    "slug": "tantangan-ekstra-sulit-x-13-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-13",
    "terjemahan_harapan": terjemahan_harapan,
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-13 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)

wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
print(f"Aktiva anak Rp {terjemahan['Total Aktiva']['nilai_rp']:,}; "
      f"selisih kurs {SELISIH_KURS:,}; aktiva gabungan {AKTIVA_GAB:,}")
