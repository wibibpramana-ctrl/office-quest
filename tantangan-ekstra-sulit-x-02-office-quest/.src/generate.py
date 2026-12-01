#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-02 Office Quest (xlsx).

Konsolidasi tiga anak perusahaan: jumlahkan Neraca + Laba Rugi ketiga anak,
lalu eliminasi transaksi internal (penjualan internal, piutang-utang internal,
laba belum terealisasi di persediaan akhir) sampai neraca konsolidasi balance.
"""
import json
import math
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-02-office-quest.xlsx")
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
AKTIVA = ["Kas", "Piutang Usaha", "Persediaan", "Aset Tetap"]
PASIVA = ["Utang Usaha", "Utang Bank", "Modal", "Laba Ditahan"]

ANAK = [
    {
        "nama": "PT Alpha",
        "neraca": {"Kas": 180000000, "Piutang Usaha": 150000000, "Persediaan": 120000000,
                   "Aset Tetap": 350000000, "Utang Usaha": 110000000, "Utang Bank": 190000000,
                   "Modal": 350000000, "Laba Ditahan": 150000000},
        "lr": {"Penjualan": 600000000, "HPP": 360000000, "Beban Operasi": 90000000},
    },
    {
        "nama": "PT Beta",
        "neraca": {"Kas": 100000000, "Piutang Usaha": 120000000, "Persediaan": 110000000,
                   "Aset Tetap": 270000000, "Utang Usaha": 130000000, "Utang Bank": 120000000,
                   "Modal": 260000000, "Laba Ditahan": 90000000},
        "lr": {"Penjualan": 450000000, "HPP": 300000000, "Beban Operasi": 60000000},
    },
    {
        "nama": "PT Gamma",
        "neraca": {"Kas": 70000000, "Piutang Usaha": 60000000, "Persediaan": 80000000,
                   "Aset Tetap": 190000000, "Utang Usaha": 90000000, "Utang Bank": 70000000,
                   "Modal": 190000000, "Laba Ditahan": 50000000},
        "lr": {"Penjualan": 300000000, "HPP": 210000000, "Beban Operasi": 40000000},
    },
]

# Daftar eliminasi: (no, butir, akun, jumlah) — satu baris per dampak akun.
ELIMINASI = [
    (1, "Penjualan internal Alpha \u2192 Beta", "Penjualan", -120000000),
    (1, "Penjualan internal Alpha \u2192 Beta", "HPP", -120000000),
    (2, "Penjualan internal Beta \u2192 Gamma", "Penjualan", -80000000),
    (2, "Penjualan internal Beta \u2192 Gamma", "HPP", -80000000),
    (3, "Piutang-utang internal (Beta berutang ke Alpha)", "Piutang Usaha", -45000000),
    (3, "Piutang-utang internal (Beta berutang ke Alpha)", "Utang Usaha", -45000000),
    (4, "Piutang-utang internal (Gamma berutang ke Beta)", "Piutang Usaha", -30000000),
    (4, "Piutang-utang internal (Gamma berutang ke Beta)", "Utang Usaha", -30000000),
    (5, "Laba belum terealisasi di persediaan akhir", "Persediaan", -8000000),
    (5, "Laba belum terealisasi di persediaan akhir", "HPP", 8000000),
]
LABA_BELUM_TEREALISASI = 8000000

# ---------- Hitungan harapan (satu sumber kebenaran) ----------
def total_aktiva(n):
    return sum(n[a] for a in AKTIVA)

def total_pasiva(n):
    return sum(n[a] for a in PASIVA)

def laba_kotor(lr):
    return lr["Penjualan"] - lr["HPP"]

def laba_bersih(lr):
    return laba_kotor(lr) - lr["Beban Operasi"]

anak_harapan = []
for a in ANAK:
    ta, tp = total_aktiva(a["neraca"]), total_pasiva(a["neraca"])
    assert ta == tp, (a["nama"], ta, tp)
    assert laba_bersih(a["lr"]) == a["neraca"]["Laba Ditahan"]
    anak_harapan.append({
        "nama": a["nama"],
        "total_aktiva": ta,
        "total_pasiva": tp,
        "laba_bersih": laba_bersih(a["lr"]),
    })
assert len({e["laba_bersih"] for e in anak_harapan}) == 3
assert len({e["total_aktiva"] for e in anak_harapan}) == 3

TOTAL_AKUN = {}
for akun in AKTIVA + PASIVA:
    TOTAL_AKUN[akun] = sum(a["neraca"][akun] for a in ANAK)
for akun in ["Penjualan", "HPP", "Beban Operasi"]:
    TOTAL_AKUN[akun] = sum(a["lr"][akun] for a in ANAK)
TOTAL_AKUN["Laba Kotor"] = TOTAL_AKUN["Penjualan"] - TOTAL_AKUN["HPP"]
TOTAL_AKUN["Laba Bersih"] = TOTAL_AKUN["Laba Kotor"] - TOTAL_AKUN["Beban Operasi"]
TOTAL_AKUN["Total Aktiva"] = sum(TOTAL_AKUN[a] for a in AKTIVA)
TOTAL_AKUN["Total Pasiva"] = sum(TOTAL_AKUN[a] for a in PASIVA)

ELIM_PER_AKUN = {}
for _, _, akun, jumlah in ELIMINASI:
    ELIM_PER_AKUN[akun] = ELIM_PER_AKUN.get(akun, 0) + jumlah
ELIM_PER_AKUN["Laba Kotor"] = ELIM_PER_AKUN.get("Penjualan", 0) - ELIM_PER_AKUN.get("HPP", 0)
ELIM_PER_AKUN["Laba Bersih"] = ELIM_PER_AKUN["Laba Kotor"]  # Beban Operasi tidak terkena
ELIM_PER_AKUN["Total Aktiva"] = sum(ELIM_PER_AKUN.get(a, 0) for a in AKTIVA)
ELIM_PER_AKUN["Total Pasiva"] = sum(ELIM_PER_AKUN.get(a, 0) for a in PASIVA)
# Laba Ditahan konsolidasi = jumlah Laba Ditahan 3 anak - laba belum terealisasi.
ELIM_PER_AKUN["Laba Ditahan"] = -LABA_BELUM_TEREALISASI
ELIM_PER_AKUN["Total Pasiva"] = sum(ELIM_PER_AKUN.get(a, 0) for a in PASIVA)

NERACA_AKUN = AKTIVA + ["Total Aktiva"] + PASIVA + ["Total Pasiva"]
LR_AKUN = ["Penjualan", "HPP", "Laba Kotor", "Beban Operasi", "Laba Bersih"]

konsolidasi_harapan = []
for bagian, akun_list in (("Neraca", NERACA_AKUN), ("Laba Rugi", LR_AKUN)):
    for akun in akun_list:
        total = TOTAL_AKUN[akun]
        elim = ELIM_PER_AKUN.get(akun, 0)
        konsolidasi_harapan.append({
            "bagian": bagian,
            "akun": akun,
            "total": total,
            "eliminasi": elim,
            "konsolidasi": total + elim,
        })

laba_konsolidasi = TOTAL_AKUN["Laba Bersih"] + ELIM_PER_AKUN["Laba Bersih"]
assert laba_konsolidasi == sum(e["laba_bersih"] for e in anak_harapan) - LABA_BELUM_TEREALISASI
total_aktiva_kons = TOTAL_AKUN["Total Aktiva"] + ELIM_PER_AKUN["Total Aktiva"]
total_pasiva_kons = TOTAL_AKUN["Total Pasiva"] + ELIM_PER_AKUN["Total Pasiva"]
selisih_neraca = total_aktiva_kons - total_pasiva_kons
assert selisih_neraca == 0, selisih_neraca
assert all(v % 1000000 == 0 for e in konsolidasi_harapan for v in (e["total"], e["eliminasi"], e["konsolidasi"]))

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-02 Office Quest"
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
c = ws["A1"]; c.value = "X-02 — Konsolidasi Tiga Anak Perusahaan"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-02"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Studi Kasus — Konsolidasi Laporan Keuangan"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 85"),
    ("Perkiraan", "Satu eliminasi yang terlewat membuat seluruh laporan konsolidasi salah."),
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
cerita = ("Grup usaha punya 3 anak perusahaan yang saling berjualan: PT Alpha menjual ke PT Beta, "
          "PT Beta menjual ke PT Gamma. Kalau laporan ketiganya asal dijumlahkan, penjualan dan "
          "piutang grup terlihat jauh lebih besar dari kenyataannya — karena transaksi antar "
          "perusahaan ikut terhitung. Pak Bima minta laporan konsolidasi yang benar: jumlahkan "
          "ketiganya, lalu eliminasi semua transaksi internal sampai neracanya balance.")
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
    "1.  Buka sheet \u201cData Anak Perusahaan\u201d dan periksa datanya: Neraca tiap anak perusahaan balance (Total Aktiva = Total Pasiva) dan Laba Bersih = Penjualan \u2212 HPP \u2212 Beban Operasi. Semua angka sudah terisi \u2014 tugasmu ada di sheet \u201cKonsolidasi\u201d.",
    "2.  Isi kolom Total 3 Anak di kedua tabel Konsolidasi dengan menjumlahkan ketiga anak perusahaan \u2014 contoh untuk Kas (baris 20): ='Data Anak Perusahaan'!B7+'Data Anak Perusahaan'!B28+'Data Anak Perusahaan'!B49.",
    "3.  Isi kolom Eliminasi dari tabel Daftar Eliminasi: jumlahkan dampak tiap butir per akun \u2014 contoh Piutang Usaha: =D11+D13 (\u221245.000.000 dan \u221230.000.000); contoh HPP: =D8+D10+D16 (\u2212120.000.000, \u221280.000.000, dan +8.000.000). Penjualan internal mengurangi Penjualan DAN HPP; piutang-utang internal mengurangi Piutang DAN Utang Usaha; laba belum terealisasi mengurangi Persediaan DAN menambah HPP. Akun yang tidak terkena eliminasi diisi 0.",
    "4.  Isi kolom Konsolidasi = Total + Eliminasi \u2014 contoh Kas: =B20+C20. Laba Kotor dan Laba Bersih dihitung dari baris di atasnya di kolom yang sama \u2014 contoh Laba Kotor: =B33-B34.",
    "5.  PERHATIAN: Laba Ditahan Konsolidasi = jumlah Laba Ditahan 3 anak \u2212 laba belum terealisasi 8.000.000 \u2014 karena laba konsolidasi berkurang sebesar itu. Isi Total Aktiva dan Total Pasiva Konsolidasi dengan SUM komponennya \u2014 contoh Total Aktiva: =SUM(B20:B23).",
    "6.  Isi blok Pembuktian: Selisih Neraca = Total Aktiva Konsolidasi \u2212 Total Pasiva Konsolidasi \u2014 contoh: =D24-D29 \u2014 HARUS 0; bila tidak 0, ada eliminasi yang terlewat atau salah tanda. Laba Konsolidasi = Laba Bersih Konsolidasi \u2014 contoh: =D37.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 85 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, math.ceil(len(s) / 125) * 15 + 4); r += 1
r += 1
catatan = ("Catatan penilaian: yang diperiksa adalah kolom Total 3 Anak (harus sama dengan jumlah "
           "ketiga anak perusahaan), kolom Eliminasi (harus sama dengan jumlah dampak Daftar Eliminasi "
           "per akun \u2014 termasuk 0 untuk akun yang tidak terkena eliminasi), kolom Konsolidasi "
           "(= Total + Eliminasi), Laba Konsolidasi (harus sama dengan jumlah Laba Bersih 3 anak "
           "dikurangi laba belum terealisasi 8.000.000), dan Selisih Neraca (harus 0). Satu sel salah "
           "mengurangi skor; syarat lulus skor \u2265 85.")
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan); c.font = small_font; c.alignment = wrap
tinggi_catatan = max(32, math.ceil(len(catatan) / 125) * 15 + 4)
ws.row_dimensions[r].height = math.ceil(tinggi_catatan / 2)
ws.row_dimensions[r + 1].height = math.ceil(tinggi_catatan / 2)

# ---------- Sheet 2: Data Anak Perusahaan ----------
ds = wb.create_sheet("Data Anak Perusahaan")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
for i, w in enumerate([30, 22], 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:B1")
c = ds["A1"]; c.value = "Data Anak Perusahaan — Neraca & Laba Rugi"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:B2")
c = ds["A2"]; c.value = "X-02  •  Konsolidasi Tiga Anak Perusahaan  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:B3")
c = ds["A3"]; c.value = "Semua angka sudah terisi. Neraca tiap anak perusahaan balance dan Laba Bersih = Penjualan \u2212 HPP \u2212 Beban Operasi."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

def judul_blok(ws_, row, teks):
    ws_.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    c = ws_.cell(row=row, column=1, value=teks)
    c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
    ws_.row_dimensions[row].height = 20

def header_tabel(ws_, row):
    for i, h in enumerate(["Akun", "Nilai (Rp)"], 1):
        c = ws_.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws_.row_dimensions[row].height = 22

def baris_nilai(ws_, row, label, nilai, genap, tebal=False):
    fill = PatternFill("solid", fgColor=CREAM) if genap else PatternFill("solid", fgColor=WHITE)
    f = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    c = ws_.cell(row=row, column=1, value=label); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ws_.cell(row=row, column=2, value=nilai); c.font = f; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    ws_.row_dimensions[row].height = 16

# Baris blok per anak: Neraca mulai baris 5/26/47; Laba Rugi mulai baris 18/39/60.
MULAI = [5, 26, 47]
for idx, a in enumerate(ANAK):
    b0 = MULAI[idx]
    judul_blok(ds, b0, f"{a['nama']} — Neraca")
    header_tabel(ds, b0 + 1)
    rr = b0 + 2
    for j, akun in enumerate(AKTIVA):
        baris_nilai(ds, rr, akun, a["neraca"][akun], j % 2 == 0); rr += 1
    baris_nilai(ds, rr, "Total Aktiva", total_aktiva(a["neraca"]), True, tebal=True); rr += 1
    for j, akun in enumerate(PASIVA):
        baris_nilai(ds, rr, akun, a["neraca"][akun], j % 2 == 1); rr += 1
    baris_nilai(ds, rr, "Total Pasiva", total_pasiva(a["neraca"]), False, tebal=True)
    l0 = b0 + 13
    judul_blok(ds, l0, f"{a['nama']} — Laba Rugi")
    header_tabel(ds, l0 + 1)
    rr = l0 + 2
    baris_nilai(ds, rr, "Penjualan", a["lr"]["Penjualan"], True); rr += 1
    baris_nilai(ds, rr, "HPP", a["lr"]["HPP"], False); rr += 1
    baris_nilai(ds, rr, "Laba Kotor", laba_kotor(a["lr"]), True, tebal=True); rr += 1
    baris_nilai(ds, rr, "Beban Operasi", a["lr"]["Beban Operasi"], False); rr += 1
    baris_nilai(ds, rr, "Laba Bersih", laba_bersih(a["lr"]), True, tebal=True)

ds.freeze_panes = "A5"

# ---------- Sheet 3: Konsolidasi ----------
ks = wb.create_sheet("Konsolidasi")
ks.sheet_properties.pageSetUpPr.fitToPage = True
ks.page_setup.orientation = "landscape"; ks.page_setup.paperSize = ks.PAPERSIZE_A4
ks.page_setup.fitToWidth = 1; ks.page_setup.fitToHeight = 0
ks.print_title_rows = "1:3"
for i, w in enumerate([38, 20, 20, 20], 1):
    ks.column_dimensions[get_column_letter(i)].width = w

ks.merge_cells("A1:D1")
c = ks["A1"]; c.value = "Konsolidasi — Neraca & Laba Rugi Grup"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ks.row_dimensions[1].height = 30
ks.merge_cells("A2:D2")
c = ks["A2"]; c.value = "X-02  •  Konsolidasi Tiga Anak Perusahaan  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ks.row_dimensions[2].height = 18
ks.merge_cells("A3:D3")
c = ks["A3"]; c.value = "Isi sel kuning: Total 3 Anak dari sheet Data, Eliminasi dari Daftar Eliminasi, Konsolidasi = Total + Eliminasi."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ks.row_dimensions[3].height = 28

# --- Daftar Eliminasi (baris 5-16) ---
ks.merge_cells("A5:D5")
c = ks.cell(row=5, column=1, value="Daftar Eliminasi"); c.font = section_font
ks.row_dimensions[5].height = 20
for i, h in enumerate(["No", "Butir Eliminasi", "Akun", "Jumlah (Rp)"], 1):
    c = ks.cell(row=6, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ks.row_dimensions[6].height = 22
for j, (no, butir, akun, jumlah) in enumerate(ELIMINASI):
    rr = 7 + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ks.cell(row=rr, column=1, value=no); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(horizontal="center", vertical="center")
    c = ks.cell(row=rr, column=2, value=butir); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ks.cell(row=rr, column=3, value=akun); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ks.cell(row=rr, column=4, value=jumlah); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    ks.row_dimensions[rr].height = 16

def header_konsolidasi(row):
    for i, h in enumerate(["Akun", "Total 3 Anak (Rp)", "Eliminasi (Rp)", "Konsolidasi (Rp)"], 1):
        c = ks.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ks.row_dimensions[row].height = 22

def baris_jawaban(row, label, genap, tebal=False):
    fill = PatternFill("solid", fgColor=CREAM) if genap else PatternFill("solid", fgColor=WHITE)
    f = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    c = ks.cell(row=row, column=1, value=label); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in (2, 3, 4):
        c = ks.cell(row=row, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        c.number_format = "#,##0"
    ks.row_dimensions[row].height = 16

# --- Neraca Konsolidasi (baris 18-29) ---
ks.merge_cells("A18:D18")
c = ks.cell(row=18, column=1, value="Neraca Konsolidasi"); c.font = section_font
ks.row_dimensions[18].height = 20
header_konsolidasi(19)
for j, akun in enumerate(NERACA_AKUN):
    baris_jawaban(20 + j, akun, j % 2 == 0, tebal=akun.startswith("Total"))

# --- Laba Rugi Konsolidasi (baris 31-37) ---
ks.merge_cells("A31:D31")
c = ks.cell(row=31, column=1, value="Laba Rugi Konsolidasi"); c.font = section_font
ks.row_dimensions[31].height = 20
header_konsolidasi(32)
for j, akun in enumerate(LR_AKUN):
    baris_jawaban(33 + j, akun, j % 2 == 0, tebal=akun in ("Laba Kotor", "Laba Bersih"))

# --- Pembuktian (baris 39-41) ---
ks.merge_cells("A39:D39")
c = ks.cell(row=39, column=1, value="Pembuktian"); c.font = section_font
ks.row_dimensions[39].height = 20
for rr, label in ((40, "Selisih Neraca (Total Aktiva Konsolidasi \u2212 Total Pasiva Konsolidasi)"),
                  (41, "Laba Konsolidasi")):
    ks.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    c = ks.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    for col in (2, 3):
        cc = ks.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    c = ks.cell(row=rr, column=4, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    ks.row_dimensions[rr].height = 20

ks.freeze_panes = "A4"

# ---------- meta.json ----------
meta = {
    "anak_harapan": anak_harapan,
    "eliminasi_harapan": [
        {"no": no, "butir": butir, "akun": akun, "jumlah": jumlah}
        for no, butir, akun, jumlah in ELIMINASI
    ],
    "eliminasi_per_akun": {akun: ELIM_PER_AKUN.get(akun, 0)
                           for akun in NERACA_AKUN + LR_AKUN},
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-02",
    "konsolidasi_harapan": konsolidasi_harapan,
    "laba_konsolidasi": laba_konsolidasi,
    "selisih_neraca": selisih_neraca,
    "sheets": ["Instruksi", "Data Anak Perusahaan", "Konsolidasi"],
    "skor_minimum": 85,
    "slug": "tantangan-ekstra-sulit-x-02-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-02",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-02 Office Quest",
    "total_aktiva_konsolidasi": total_aktiva_kons,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
print("Laba konsolidasi:", laba_konsolidasi, "| Selisih neraca:", selisih_neraca,
      "| Total aktiva konsolidasi:", total_aktiva_kons)
