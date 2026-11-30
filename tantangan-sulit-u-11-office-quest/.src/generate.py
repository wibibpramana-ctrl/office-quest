#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-11 Office Quest (xlsx).

Empat sheet: "Instruksi", "Mutasi Bank" (123 baris), "Buku Kas" (127 baris),
"Rekonsiliasi Bank" (17 selisih + blok rekonsiliasi). Generator juga menulis
meta.json dari data yang sama (satu sumber kebenaran).

Desain data (total 250 baris sumber):
- 115 transaksi SAMA PERSIS di kedua sheet (tanggal, keterangan, jumlah sama).
- 3 kesalahan catat: transaksi yang sama di kedua sheet TAPI jumlahnya berbeda
  (selisih bertanda Bank - Buku).
- Hanya di Buku Kas: 5 setoran dalam perjalanan (28-30 Nov) + 4 cek belum cair.
- Hanya di Mutasi Bank: 3 biaya admin + 2 bunga.
- Semua Jumlah kelipatan 1.000 dan UNIK di dalam tiap sheet (supaya
  COUNTIF/VLOOKUP aman, seperti S-10).
"""
import datetime
import json
import math
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-11-office-quest.xlsx")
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

D = datetime.date

TOKO = [
    "Toko Berkah Jaya", "Toko Sinar Abadi", "Toko Maju Bersama",
    "Toko Sumber Rezeki", "Toko Cahaya Baru", "Toko Anugerah",
    "Toko Makmur Jaya", "Toko Sejahtera", "Toko Harapan Baru",
    "Toko Bintang Timur", "Toko Pelita", "Toko Damai", "Toko Rizki",
    "Toko Amanah", "Toko Fajar", "Toko Surya", "Toko Mekar",
    "Toko Jaya Abadi", "Toko Lancar", "Toko Berkat", "Toko Sari",
    "Toko Wijaya", "Toko Putra", "Toko Dewi", "Toko Lestari",
    "Toko Utama", "Toko Prima", "Toko Sentosa", "Toko Bahagia",
    "Toko Cemerlang", "Toko Gemilang", "Toko Harmoni", "Toko Indah",
    "Toko Jaya", "Toko Karya", "Toko Laris", "Toko Manis",
    "Toko Nusantara", "Toko Purnama", "Toko Rukun", "Toko Setia",
    "Toko Tunas", "Toko Wira", "Toko Yakin", "Toko Zamrud",
    "Toko Melati",
]

# --- 3 kesalahan catat: (tanggal, toko, jumlah_bank, jumlah_buku) ---
ERRORS = [
    (D(2026, 11, 12), "Toko Berkah Jaya", 1520000, 1250000),   # +270.000
    (D(2026, 11, 18), "Toko Sinar Abadi", 860000, 680000),    # +180.000
    (D(2026, 11, 24), "Toko Maju Bersama", 445000, 544000),   # -99.000
]
# --- Hanya di Buku Kas: 5 setoran dalam perjalanan (tanggal 28-30 Nov) ---
SETORAN = [
    (D(2026, 11, 28), "Toko Cahaya Baru", 1850000),
    (D(2026, 11, 29), "Toko Anugerah", 2400000),
    (D(2026, 11, 29), "Toko Makmur Jaya", 975000),
    (D(2026, 11, 30), "Toko Sejahtera", 1320000),
    (D(2026, 11, 30), "Toko Harapan Baru", 2150000),
]
# --- Hanya di Buku Kas: 4 cek belum cair ---
CEK = [
    (D(2026, 11, 20), "Cek keluar — PT Sinar Kemas", 3500000),
    (D(2026, 11, 23), "Cek keluar — PT Mitra Logistik", 1750000),
    (D(2026, 11, 25), "Cek keluar — Sewa Gudang Cikarang", 2800000),
    (D(2026, 11, 27), "Cek keluar — Gaji Karyawan November", 950000),
]
# --- Hanya di Mutasi Bank: 3 biaya admin ---
BIAYA = [
    (D(2026, 11, 7), "Biaya admin bank — transfer antarbank", 125000),
    (D(2026, 11, 14), "Biaya admin bank — kliring", 85000),
    (D(2026, 11, 21), "Biaya admin bank — layanan bulanan", 150000),
]
# --- Hanya di Mutasi Bank: 2 bunga ---
BUNGA = [
    (D(2026, 11, 15), "Bunga bank — simpanan", 420000),
    (D(2026, 11, 30), "Bunga bank — deposito", 185000),
]

EXPLICIT_AMOUNTS = set()
for _, _, b, k in ERRORS:
    EXPLICIT_AMOUNTS.add(b); EXPLICIT_AMOUNTS.add(k)
for _, _, j in SETORAN + CEK + BIAYA + BUNGA:
    EXPLICIT_AMOUNTS.add(j)
assert len(EXPLICIT_AMOUNTS) == 20, f"jumlah eksplisit harus 20, dapat {len(EXPLICIT_AMOUNTS)}"

# --- 115 transaksi sama persis (tanggal, toko) tanpa duplikat pasangan ---
rng = random.Random(11)
dates = [D(2026, 11, d) for d in range(2, 28)]
error_pairs = {(tgl, toko) for tgl, toko, _, _ in ERRORS}
pairs = [(d, t) for d in dates for t in TOKO if (d, t) not in error_pairs]
rng.shuffle(pairs)
pairs = pairs[:115]
pool = [a for a in range(25000, 2500001, 1000) if a not in EXPLICIT_AMOUNTS]
common_amounts = rng.sample(pool, 115)
COMMON = []  # (tanggal, keterangan, jumlah)
for (d, t), amt in zip(sorted(pairs), common_amounts):
    COMMON.append((d, f"Setoran {t}", amt))

# --- Mutasi Bank: 115 sama + 3 sisi bank kesalahan + 3 biaya + 2 bunga = 123 ---
BANK = [(d, f"Setoran {t}", b) for d, t, b, _ in ERRORS]
BANK += [(d, k, j) for d, k, j in BIAYA]
BANK += [(d, k, j) for d, k, j in BUNGA]
BANK += COMMON
BANK.sort(key=lambda x: (x[0], x[1]))
# --- Buku Kas: 115 sama + 3 sisi buku kesalahan + 5 setoran + 4 cek = 127 ---
BUKU = [(d, f"Setoran {t}", k) for d, t, _, k in ERRORS]
BUKU += [(d, f"Setoran {t}", j) for d, t, j in SETORAN]
BUKU += [(d, k, j) for d, k, j in CEK]
BUKU += COMMON
random.Random(29).shuffle(BUKU)

assert len(BANK) == 123, len(BANK)
assert len(BUKU) == 127, len(BUKU)
assert len({j for _, _, j in BANK}) == 123, "Jumlah Mutasi Bank harus unik"
assert len({j for _, _, j in BUKU}) == 127, "Jumlah Buku Kas harus unik"
assert all(j % 1000 == 0 for _, _, j in BANK + BUKU), "Jumlah harus kelipatan 1.000"
assert all(28 <= d.day <= 30 for d, _, _ in SETORAN), "Setoran harus 28-30 Nov"
# 115 triple sama persis di kedua sheet
common_set = set(COMMON)
assert sum(1 for row in BANK if row in common_set) == 115
assert sum(1 for row in BUKU if row in common_set) == 115

# --- Daftar Selisih: 17 baris, urutan diacak (bukan per kategori) ---
SELISIH = []  # (tanggal, keterangan, jumlah, klasifikasi)
for d, t, j in SETORAN:
    SELISIH.append((d, f"Setoran {t}", j, "Setoran dalam perjalanan"))
for d, k, j in CEK:
    SELISIH.append((d, k, j, "Cek belum cair"))
for d, k, j in BIAYA:
    SELISIH.append((d, k, j, "Biaya admin"))
for d, k, j in BUNGA:
    SELISIH.append((d, k, j, "Bunga"))
for d, t, b, k in ERRORS:
    ket = (f"Selisih catat — {t} — Bank Rp{f'{b:,}'.replace(',', '.')}, "
           f"Buku Rp{f'{k:,}'.replace(',', '.')}")
    SELISIH.append((d, ket, b - k, "Kesalahan catat"))
assert len(SELISIH) == 17
random.Random(23).shuffle(SELISIH)

# --- Rekonsiliasi: kedua sisi harus sama persis (selisih 0) ---
S = sum(j for _, _, j in SETORAN)        # 8.695.000
C = sum(j for _, _, j in CEK)            # 9.000.000
A = sum(j for _, _, j in BIAYA)          # 360.000
B = sum(j for _, _, j in BUNGA)          # 605.000
K = sum(b - k for _, _, b, k in ERRORS)  # +351.000
SALDO_BUKU = 125000000
SALDO_BANK = SALDO_BUKU + B - A + K - S + C   # 125.901.000
ADJ = SALDO_BANK + S - C
assert ADJ == SALDO_BUKU + B - A + K, "kedua sisi harus sama"
assert ADJ == 125596000, ADJ

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-11 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, per_baris=110):
    """Perkiraan tinggi baris (pt) untuk teks wrap di 6 kolom lebar 22."""
    return max(28, 14 * math.ceil(len(teks) / per_baris))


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
c = ws["A1"]; c.value = "U-11 — Rekonsiliasi Bank vs Kas Perusahaan Distributor"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-11"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Audit — studi kasus distributor"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Rekonsiliasi bank adalah pekerjaan bulanan nyata di hampir semua perusahaan."),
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
c = ws.cell(row=r, column=1, value="Perusahaan distributor FMCG mencatat kas masuk dari ratusan toko, tapi saldo menurut rekening koran tidak pernah sama dengan buku kas. Selisihnya harus dijelaskan satu per satu, bukan ditutup dengan angka penyeimbang.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Mutasi Bank” (123 baris) dan sheet “Buku Kas” (127 baris). Bandingkan keduanya — cari transaksi yang hanya ada di satu sisi dan yang jumlahnya berbeda antara bank dan buku (boleh pakai VLOOKUP atau COUNTIF). Yang harus ditemukan: 5 setoran dalam perjalanan, 4 cek belum cair, 3 biaya admin, 2 bunga, dan 3 kesalahan catat.",
    "2.  Buka sheet “Rekonsiliasi Bank”. Di tabel “Daftar Selisih” ada 17 baris — Tanggal, Keterangan, dan Jumlah sudah terisi. Isi kolom “Klasifikasi” (kuning) tiap baris dengan satu dari 5 kategori: “Setoran dalam perjalanan”, “Cek belum cair”, “Biaya admin”, “Bunga”, atau “Kesalahan catat”. Perhatian: untuk kesalahan catat, jumlahnya sudah bertanda (Bank − Buku) — bisa negatif, jangan diubah tandanya.",
    "3.  Isi sisi Bank di blok “Rekonsiliasi” di bawah tabel: “+ Setoran dalam perjalanan” dengan SUMIF dari tabel selisih — contoh: =SUMIF(E5:E21,\"Setoran dalam perjalanan\",D5:D21); “− Cek belum cair” dengan =SUMIF(E5:E21,\"Cek belum cair\",D5:D21); lalu “Saldo Disesuaikan (dari Bank)” dengan =E25+E26-E27. Saldo menurut Rekening Koran sudah terisi.",
    "4.  Isi sisi Buku: “+ Bunga” dengan =SUMIF(E5:E21,\"Bunga\",D5:D21); “− Biaya admin” dengan =SUMIF(E5:E21,\"Biaya admin\",D5:D21); “+ Koreksi Kesalahan Catat” dengan =SUMIF(E5:E21,\"Kesalahan catat\",D5:D21); lalu “Saldo Disesuaikan (dari Buku)” dengan =E30+E31-E32+E33. Saldo menurut Buku Kas sudah terisi.",
    "5.  Isi “Selisih (harus 0)” dengan =E28-E34. Bila hasilnya bukan 0, berarti ada klasifikasi yang salah atau rumus SUMIF yang keliru — periksa lagi langkah 2 sampai 4 sebelum mengumpulkan.",
    "6.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus (tantangan audit menuntut lebih teliti), hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = tinggi_teks(s); r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom “Klasifikasi” di tabel Daftar Selisih — tepat 5 “Setoran dalam perjalanan”, 4 “Cek belum cair”, 3 “Biaya admin”, 2 “Bunga”, dan 3 “Kesalahan catat”; serta blok Rekonsiliasi — tiap SUMIF, kedua Saldo Disesuaikan, dan Selisih harus tepat 0. Satu klasifikasi salah mengurangi skor; syarat lulus skor ≥ 80.")
c.font = small_font; c.alignment = wrap


def banner_data(ws, title, subtitle, legend, ncols):
    """Banner 2 baris + legenda, seperti M-02/S-10. Mengembalikan baris header."""
    last = get_column_letter(ncols)
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]; c.value = title; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]; c.value = subtitle
    c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 18
    ws.merge_cells(f"A3:{last}3")
    c = ws["A3"]; c.value = legend
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[3].height = 16


def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 22


# ---------- Sheet 2: Mutasi Bank ----------
mb = wb.create_sheet("Mutasi Bank")
mb.sheet_properties.pageSetUpPr.fitToPage = True
mb.page_setup.orientation = "landscape"; mb.page_setup.paperSize = mb.PAPERSIZE_A4
mb.page_setup.fitToWidth = 1; mb.page_setup.fitToHeight = 0
mb.print_title_rows = "1:4"
for i, w in enumerate([6, 14, 46, 18], 1):
    mb.column_dimensions[get_column_letter(i)].width = w
banner_data(mb, "Mutasi Bank — November 2026",
            "U-11  •  Rekonsiliasi Bank vs Kas Perusahaan Distributor  •  Pemberi: Pak Bima",
            "123 mutasi bank bulan November 2026. Jangan ubah isinya — bandingkan dengan Buku Kas untuk menemukan selisihnya.",
            4)
header_row(mb, 4, ["No", "Tanggal", "Keterangan", "Jumlah (Rp)"])
for idx, (tgl, ket, jumlah) in enumerate(BANK, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = mb.cell(row=rr, column=1, value=idx); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = mb.cell(row=rr, column=2, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "DD/MM/YYYY"; c.alignment = Alignment(vertical="center", horizontal="center")
    c = mb.cell(row=rr, column=3, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = mb.cell(row=rr, column=4, value=jumlah); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    mb.row_dimensions[rr].height = 16
mb.freeze_panes = "A5"
mb.auto_filter.ref = f"A4:D{4 + len(BANK)}"
mb.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Buku Kas ----------
bk = wb.create_sheet("Buku Kas")
bk.sheet_properties.pageSetUpPr.fitToPage = True
bk.page_setup.orientation = "landscape"; bk.page_setup.paperSize = bk.PAPERSIZE_A4
bk.page_setup.fitToWidth = 1; bk.page_setup.fitToHeight = 0
bk.print_title_rows = "1:4"
for i, w in enumerate([6, 14, 46, 18], 1):
    bk.column_dimensions[get_column_letter(i)].width = w
banner_data(bk, "Buku Kas — November 2026",
            "U-11  •  Rekonsiliasi Bank vs Kas Perusahaan Distributor  •  Pemberi: Pak Bima",
            "127 catatan buku kas bulan November 2026. Urutannya sengaja berbeda dari Mutasi Bank — cocokkan berdasarkan isi (Tanggal, Keterangan, Jumlah), bukan posisi baris.",
            4)
header_row(bk, 4, ["No", "Tanggal", "Keterangan", "Jumlah (Rp)"])
for idx, (tgl, ket, jumlah) in enumerate(BUKU, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = bk.cell(row=rr, column=1, value=idx); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = bk.cell(row=rr, column=2, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "DD/MM/YYYY"; c.alignment = Alignment(vertical="center", horizontal="center")
    c = bk.cell(row=rr, column=3, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = bk.cell(row=rr, column=4, value=jumlah); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    bk.row_dimensions[rr].height = 16
bk.freeze_panes = "A5"
bk.auto_filter.ref = f"A4:D{4 + len(BUKU)}"
bk.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 4: Rekonsiliasi Bank ----------
rk = wb.create_sheet("Rekonsiliasi Bank")
rk.sheet_properties.pageSetUpPr.fitToPage = True
rk.page_setup.orientation = "landscape"; rk.page_setup.paperSize = rk.PAPERSIZE_A4
rk.page_setup.fitToWidth = 1; rk.page_setup.fitToHeight = 0
rk.print_title_rows = "1:4"
for i, w in enumerate([6, 14, 46, 18, 26], 1):
    rk.column_dimensions[get_column_letter(i)].width = w
banner_data(rk, "Rekonsiliasi Bank — November 2026",
            "U-11  •  Rekonsiliasi Bank vs Kas Perusahaan Distributor  •  Pemberi: Pak Bima",
            "Isi kolom “Klasifikasi” (kuning) di tabel Daftar Selisih, lalu isi blok “Rekonsiliasi” di bawah tabel dengan SUMIF. Selisih akhir harus tepat 0.",
            5)
header_row(rk, 4, ["No", "Tanggal", "Keterangan", "Jumlah (Rp)", "Klasifikasi"])
for idx, (tgl, ket, jumlah, _kl) in enumerate(SELISIH, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = rk.cell(row=rr, column=1, value=idx); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = rk.cell(row=rr, column=2, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "DD/MM/YYYY"; c.alignment = Alignment(vertical="center", horizontal="center")
    c = rk.cell(row=rr, column=3, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = rk.cell(row=rr, column=4, value=jumlah); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    # Kolom Klasifikasi: kosong, kuning — diisi pemain.
    c = rk.cell(row=rr, column=5, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    rk.row_dimensions[rr].height = 16

# Blok Rekonsiliasi: baris 22 pemisah, heading 23, sisi Bank 24-28, sisi Buku 29-34, selisih 35.
# Label digabung A:D (pola Rekap S-10), nilai di kolom E.
rk.merge_cells(start_row=23, start_column=1, end_row=23, end_column=5)
c = rk.cell(row=23, column=1, value="Rekonsiliasi — Saldo Disesuaikan")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
rk.row_dimensions[23].height = 20

def blok_judul(row, teks):
    rk.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    c = rk.cell(row=row, column=1, value=teks)
    c.font = Font(name="Calibri", size=11, bold=True, color=GREEN_DARK)
    c.fill = PatternFill("solid", fgColor=CREAM2)
    rk.row_dimensions[row].height = 18

def blok_baris(row, label, nilai=None, jawaban=False, tebal=False):
    rk.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    c = rk.cell(row=row, column=1, value=label)
    c.font = Font(name="Calibri", size=11, bold=tebal, color=BLACK) if tebal else body_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 5):
        cc = rk.cell(row=row, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    c = rk.cell(row=row, column=5, value=nilai)
    c.number_format = "#,##0"; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="right")
    if jawaban:
        c.fill = PatternFill("solid", fgColor=YELLOW)
    else:
        c.fill = PatternFill("solid", fgColor=CREAM)
    rk.row_dimensions[row].height = 16

blok_judul(24, "Sisi Bank — dari Rekening Koran")
blok_baris(25, "Saldo menurut Rekening Koran", SALDO_BANK, jawaban=False)
blok_baris(26, "+ Setoran dalam perjalanan", None, jawaban=True)
blok_baris(27, "− Cek belum cair", None, jawaban=True)
blok_baris(28, "Saldo Disesuaikan (dari Bank)", None, jawaban=True, tebal=True)
blok_judul(29, "Sisi Buku — dari Buku Kas")
blok_baris(30, "Saldo menurut Buku Kas", SALDO_BUKU, jawaban=False)
blok_baris(31, "+ Bunga", None, jawaban=True)
blok_baris(32, "− Biaya admin", None, jawaban=True)
blok_baris(33, "+ Koreksi Kesalahan Catat", None, jawaban=True)
blok_baris(34, "Saldo Disesuaikan (dari Buku)", None, jawaban=True, tebal=True)
blok_baris(35, "Selisih (harus 0)", None, jawaban=True, tebal=True)

rk.freeze_panes = "A5"
rk.auto_filter.ref = "A4:E21"
rk.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
selisih_harapan = [
    {"tanggal": d.isoformat(), "keterangan": k, "jumlah": j, "klasifikasi": kl}
    for d, k, j, kl in SELISIH
]
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-11",
    "saldo_buku_kas": SALDO_BUKU,
    "saldo_disesuaikan": ADJ,
    "saldo_rekening_koran": SALDO_BANK,
    "selisih_akhir": 0,
    "selisih_harapan": selisih_harapan,
    "sheets": ["Instruksi", "Mutasi Bank", "Buku Kas", "Rekonsiliasi Bank"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-11-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-11",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-11 Office Quest",
    "total_biaya_admin": A,
    "total_bunga": B,
    "total_cek_belum_cair": C,
    "total_koreksi_kesalahan_catat": K,
    "total_setoran_dalam_perjalanan": S,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: Mutasi Bank {len(BANK)} (5..{4 + len(BANK)}); Buku Kas {len(BUKU)} (5..{4 + len(BUKU)}); selisih {len(SELISIH)}")
print(f"Setoran {S}; Cek {C}; Biaya {A}; Bunga {B}; Koreksi {K}")
print(f"Saldo Bank {SALDO_BANK}; Saldo Buku {SALDO_BUKU}; Disesuaikan {ADJ}; selisih 0")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
