#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-13 Office Quest (xlsx).

Pola batch M-02/M-03/M-04 + S-05/S-13 (IF bertingkat + jebakan batas)
+ S-19 (blok Rekap di bawah tabel + jawaban teks).
Data dirancang sekali jalan (lihat ~/workspace/oq-test/desain-u13.py):
60 faktur, 40 toko (20 x 2 faktur, 20 x 1 faktur), tanggal acuan 30 Nov 2026.
Generator ini juga menulis meta.json dari data yang sama (satu sumber kebenaran).
"""
import json
import os
from collections import Counter, defaultdict
from datetime import date, datetime

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-13-office-quest.xlsx")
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

ACUAN = date(2026, 11, 30)
BUCKETS = ["Lancar", "1–30 hari", "31–60 hari", "61–90 hari", ">90 hari"]


def bucket_of(umur):
    if umur <= 0:
        return "Lancar"
    if umur <= 30:
        return "1–30 hari"
    if umur <= 60:
        return "31–60 hari"
    if umur <= 90:
        return "61–90 hari"
    return ">90 hari"


# (pelanggan, tanggal faktur, tanggal jatuh tempo, jumlah piutang)
# Jatuh tempo = faktur + 14..120 hari. Urutan baris sudah diacak (seed tetap).
ROWS = [
    ("Toko Maju Bersama", "2026-10-06", "2026-10-31", 1430000),
    ("Toko Lestari Abadi", "2026-10-05", "2026-12-16", 11220000),
    ("Toko Eka Jaya", "2026-06-13", "2026-08-28", 15240000),
    ("Toko Jaya Abadi", "2026-10-14", "2026-11-16", 8270000),
    ("Toko Kencana Wungu", "2026-04-20", "2026-07-07", 15030000),
    ("Toko Makmur Sentosa", "2026-06-21", "2026-09-16", 17000000),
    ("Toko Permata Hati", "2026-10-21", "2026-11-27", 19240000),
    ("Toko Sumber Rezeki", "2026-06-15", "2026-09-01", 9570000),
    ("Toko Rezeki Lancar", "2026-06-21", "2026-09-06", 13000000),
    ("Toko Citra Mandiri", "2026-08-08", "2026-11-16", 19010000),
    ("Toko Sinar Jaya", "2026-09-29", "2026-10-23", 2370000),
    ("Toko Budi Luhur", "2026-11-08", "2026-12-19", 1420000),
    ("Toko Cahaya Baru", "2026-06-14", "2026-10-06", 14000000),
    ("Toko Purnama Indah", "2026-07-05", "2026-10-25", 1540000),
    ("Toko Sari Rasa", "2026-09-27", "2026-11-24", 9980000),
    ("Toko Utama Jaya", "2026-06-15", "2026-09-09", 9580000),
    ("Toko Maju Bersama", "2026-05-02", "2026-07-16", 1540000),
    ("Toko Anugerah Baru", "2026-09-11", "2026-10-19", 5970000),
    ("Toko Berkah Jaya", "2026-05-26", "2026-08-02", 24000000),
    ("Toko Pelita Jaya", "2026-02-26", "2026-06-13", 7470000),
    ("Toko Mitra Usaha", "2026-09-09", "2026-12-10", 3000000),
    ("Toko Mitra Usaha", "2026-08-03", "2026-09-20", 9440000),
    ("Toko Tunas Harapan", "2026-09-14", "2026-12-17", 17380000),
    ("Toko Nusantara Jaya", "2026-11-29", "2026-12-15", 9280000),
    ("Toko Cahaya Baru", "2026-07-02", "2026-08-22", 15000000),
    ("Toko Garuda Mas", "2026-11-15", "2026-12-23", 11060000),
    ("Toko Cahaya Fajar", "2026-09-17", "2026-12-17", 3370000),
    ("Toko Makmur Sentosa", "2026-09-17", "2026-11-12", 16000000),
    ("Toko Rezeki Lancar", "2026-07-04", "2026-09-26", 12000000),
    ("Toko Sinar Abadi", "2026-08-27", "2026-11-05", 18000000),
    ("Toko Pelita Jaya", "2026-05-24", "2026-08-13", 3690000),
    ("Toko Cahaya Fajar", "2026-08-01", "2026-09-28", 1040000),
    ("Toko Harapan Baru", "2026-08-30", "2026-10-08", 10960000),
    ("Toko Bintang Timur", "2026-10-29", "2026-12-07", 7850000),
    ("Toko Sumber Rezeki", "2026-06-22", "2026-08-15", 3900000),
    ("Toko Wijaya Kusuma", "2026-09-28", "2026-12-13", 8880000),
    ("Toko Berkah Jaya", "2026-07-22", "2026-10-16", 22000000),
    ("Toko Mentari Pagi", "2026-08-02", "2026-09-10", 8480000),
    ("Toko Dewi Sartika", "2026-09-12", "2026-10-22", 19810000),
    ("Toko Sari Rasa", "2026-08-23", "2026-12-14", 2530000),
    ("Toko Intan Permata", "2026-11-18", "2026-12-10", 10250000),
    ("Toko Bintang Timur", "2026-08-15", "2026-10-27", 9570000),
    ("Toko Harmoni Jaya", "2026-09-22", "2026-11-16", 13830000),
    ("Toko Keluarga Bahagia", "2026-06-06", "2026-09-21", 10050000),
    ("Toko Damai Sejahtera", "2026-05-05", "2026-07-03", 6670000),
    ("Toko Sinar Abadi", "2026-06-19", "2026-07-03", 20000000),
    ("Toko Sinar Jaya", "2026-07-08", "2026-11-03", 8680000),
    ("Toko Harapan Baru", "2026-09-17", "2026-10-05", 1640000),
    ("Toko Keluarga Bahagia", "2026-07-01", "2026-09-28", 6300000),
    ("Toko Damai Sejahtera", "2026-08-03", "2026-11-30", 6620000),
    ("Toko Setia Kawan", "2026-11-01", "2026-11-20", 14760000),
    ("Toko Sejahtera Abadi", "2026-10-16", "2026-11-15", 10670000),
    ("Toko Jaya Abadi", "2026-07-12", "2026-10-01", 3070000),
    ("Toko Ratu Jaya", "2026-10-02", "2026-11-14", 12510000),
    ("Toko Fajar Indah", "2026-10-31", "2026-11-21", 17640000),
    ("Toko Melati Indah", "2026-08-15", "2026-10-07", 8880000),
    ("Toko Purnama Indah", "2026-06-09", "2026-10-06", 3050000),
    ("Toko Sejahtera Abadi", "2026-06-12", "2026-08-04", 7220000),
    ("Toko Melati Indah", "2026-09-23", "2026-11-17", 5880000),
    ("Toko Yudha Pratama", "2026-06-12", "2026-07-21", 19350000),
]

# ---------- Asersi rancangan (gagal keras bila data tidak memenuhi syarat) ----------
assert len(ROWS) == 60
_cust = Counter(r[0] for r in ROWS)
assert len(_cust) == 40, len(_cust)
assert sorted(_cust.values()) == [1] * 20 + [2] * 20
_umurs = []
for _nama, _tf, _jt, _j in ROWS:
    _tf_d = date.fromisoformat(_tf)
    _jt_d = date.fromisoformat(_jt)
    assert _tf_d < _jt_d
    assert _j % 10000 == 0 and 1000000 <= _j <= 25000000
    assert 14 <= (_jt_d - _tf_d).days <= 120
    _umurs.append((ACUAN - _jt_d).days)
_bc = Counter(bucket_of(u) for u in _umurs)
assert _bc == Counter({"Lancar": 12, "1–30 hari": 14, "31–60 hari": 12,
                       "61–90 hari": 10, ">90 hari": 12}), dict(_bc)
for _trap in (0, 30, 60, 90):
    assert _umurs.count(_trap) == 1, (_trap, _umurs.count(_trap))
_tunggak = defaultdict(int)
for (_nama, _tf, _jt, _j), _u in zip(ROWS, _umurs):
    if _u > 0:
        _tunggak[_nama] += _j
_top = sorted(_tunggak.items(), key=lambda kv: -kv[1])
assert _top[0][1] - _top[1][1] >= 5000000, _top[:2]
assert _top[4][1] - _top[5][1] >= 1000000, _top[4:6]

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-13 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, lebar_kolom=132):
    """Tinggi baris (pt) untuk teks wrap: ~15 pt per baris, min 28."""
    import math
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
c = ws["A1"]; c.value = "U-13 — Analisis Umur Piutang Perusahaan Dagang"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-13"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Rina"),
    ("Jenis", "Keuangan & Anggaran — studi kasus piutang"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Aging schedule adalah laporan standar yang diminta bank saat pengajuan kredit."),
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
_cerita = "Perusahaan dagang menjual secara kredit ke 40 toko. Beberapa faktur sudah lewat jatuh tempo 90 hari dan pemiliknya baru sadar kasnya seret karena piutang menumpuk. Rina minta analisis umur piutang supaya jelas berapa yang masih lancar dan berapa yang sudah menunggak."
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value=_cerita)
c.font = body_font; c.alignment = wrap
# Tinggi eksplisit: teks wrap di sel gabung tidak menyesuaikan sendiri di Excel.
_h = tinggi_teks(_cerita)
ws.row_dimensions[r].height = _h / 2
ws.row_dimensions[r + 1].height = _h / 2
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cUmur Piutang\u201d. Di sana ada 60 faktur dari 40 toko (No. Faktur, Pelanggan, Tanggal Faktur, Tanggal Jatuh Tempo, Jumlah Piutang), plus kolom \u201cUmur (hari)\u201d dan \u201cBucket\u201d yang masih kosong. Tanggal Acuan 30 November 2026 ada di sel G3.",
    "2.  Di kolom \u201cUmur (hari)\u201d (sel kuning), isi tiap baris dengan Tanggal Acuan dikurangi Tanggal Jatuh Tempo \u2014 contoh untuk baris 5: =$G$3-D5. Umur boleh negatif: negatif berarti faktur belum jatuh tempo.",
    "3.  Di kolom \u201cBucket\u201d (sel kuning), isi tiap baris dengan IF bertingkat \u2014 contoh untuk baris 5: =IF(F5<=0,\"Lancar\",IF(F5<=30,\"1\u201330 hari\",IF(F5<=60,\"31\u201360 hari\",IF(F5<=90,\"61\u201390 hari\",\">90 hari\")))). PERHATIAN jebakan batasnya: umur TEPAT 0 = \u201cLancar\u201d, TEPAT 30 = \u201c1\u201330 hari\u201d, TEPAT 60 = \u201c31\u201360 hari\u201d, TEPAT 90 = \u201c61\u201390 hari\u201d.",
    "4.  Di blok \u201cRekap \u2014 Total Piutang per Bucket\u201d di bawah tabel, isi tiap bucket dengan SUMIF \u2014 contoh untuk \u201cLancar\u201d (baris 67): =SUMIF($G$5:$G$64,$A67,$E$5:$E$64). Lalu isi \u201cTotal Piutang\u201d dengan =SUM(E5:E64).",
    "5.  Di blok \u201c5 Pelanggan dengan Tunggakan Terbesar\u201d, hitung total tunggakan tiap pelanggan \u2014 hanya faktur dengan Umur di atas 0 (sudah lewat jatuh tempo) yang dihitung; pelanggan yang punya 2 faktur dijumlahkan keduanya bila keduanya sudah lewat jatuh tempo \u2014 lalu tulis 5 pelanggan dengan total tunggakan terbesar beserta jumlahnya, dari yang terbesar.",
    "6.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = tinggi_teks(s); r += 1
r += 1
_catatan = "Catatan penilaian: yang diperiksa adalah kolom Umur (hari) dan Bucket tiap faktur \u2014 Umur harus sama dengan 30 November 2026 dikurangi Tanggal Jatuh Tempo, Bucket \u201cLancar\u201d hanya bila umur 0 ke bawah, \u201c1\u201330 hari\u201d bila 1\u201330, \u201c31\u201360 hari\u201d bila 31\u201360, \u201c61\u201390 hari\u201d bila 61\u201390, dan \u201c>90 hari\u201d bila di atas 90; tiap Total per Bucket harus sama dengan hitungan SUMIF; Total Piutang harus sama dengan jumlah seluruh Jumlah Piutang; dan 5 Pelanggan dengan Tunggakan Terbesar harus 5 pelanggan dengan total tunggakan (hanya faktur lewat jatuh tempo) terbesar, dari yang terbesar. Satu baris salah mengurangi skor; syarat lulus skor \u2265 80."
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value=_catatan)
c.font = small_font; c.alignment = wrap
_h = tinggi_teks(_catatan)
ws.row_dimensions[r].height = _h / 2
ws.row_dimensions[r + 1].height = _h / 2

# ---------- Sheet 2: Umur Piutang ----------
ds = wb.create_sheet("Umur Piutang")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [14, 26, 16, 18, 18, 13, 16]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:G1")
c = ds["A1"]; c.value = "Umur Piutang — 60 Faktur per 30 November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:G2")
c = ds["A2"]; c.value = "U-13  •  Analisis Umur Piutang Perusahaan Dagang  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Sel kuning = sel jawaban. Isi kolom Umur (hari) dan Bucket. Jangan mengubah data faktur (kolom A–E)."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
c = ds.cell(row=3, column=6, value="Tanggal Acuan:"); c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
c.alignment = Alignment(horizontal="right", vertical="center")
c = ds.cell(row=3, column=7, value=datetime(2026, 11, 30)); c.font = Font(name="Calibri", size=11, bold=True, color=GREEN_DARK)
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
c.number_format = "DD/MM/YYYY"; c.alignment = Alignment(horizontal="center", vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No. Faktur", "Pelanggan", "Tanggal Faktur", "Tanggal Jatuh Tempo",
           "Jumlah Piutang (Rp)", "Umur (hari)", "Bucket"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

FIRST = 5
for idx, (nama, tf, jt, jumlah) in enumerate(ROWS, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=f"INV-{idx:03d}"); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=2, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ds.cell(row=rr, column=3, value=datetime.fromisoformat(tf)); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "DD/MM/YYYY"; c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=4, value=datetime.fromisoformat(jt)); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "DD/MM/YYYY"; c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=5, value=jumlah); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    # Kolom Umur dan Bucket: kosong, kuning — diisi pemain.
    for col in (6, 7):
        c = ds.cell(row=rr, column=col, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c = ds.cell(row=rr, column=6); c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=7); c.alignment = Alignment(vertical="center", horizontal="center")
    ds.row_dimensions[rr].height = 16
LAST = 4 + len(ROWS)

# ---------- Blok Rekap per Bucket ----------
r = LAST + 1  # 65: baris kosong pemisah
ds.row_dimensions[r].height = 8
r += 1        # 66: judul blok
ds.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
c = ds.cell(row=r, column=1, value="Rekap — Total Piutang per Bucket"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
REKAP_FIRST = r + 1  # 67
for i, b in enumerate(BUCKETS):
    rr = REKAP_FIRST + i
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=5)
    a = ds.cell(row=rr, column=1, value=b); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.border = border
    a.alignment = Alignment(vertical="center")
    for col in range(2, 6):
        cc = ds.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    ds.merge_cells(start_row=rr, start_column=6, end_row=rr, end_column=7)
    c = ds.cell(row=rr, column=6, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    cc = ds.cell(row=rr, column=7); cc.fill = PatternFill("solid", fgColor=YELLOW); cc.border = border
    ds.row_dimensions[rr].height = 18
TOTAL_ROW = REKAP_FIRST + 5  # 72
ds.merge_cells(start_row=TOTAL_ROW, start_column=1, end_row=TOTAL_ROW, end_column=5)
a = ds.cell(row=TOTAL_ROW, column=1, value="Total Piutang"); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.border = border
a.alignment = Alignment(vertical="center")
for col in range(2, 6):
    cc = ds.cell(row=TOTAL_ROW, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
ds.merge_cells(start_row=TOTAL_ROW, start_column=6, end_row=TOTAL_ROW, end_column=7)
c = ds.cell(row=TOTAL_ROW, column=6, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
cc = ds.cell(row=TOTAL_ROW, column=7); cc.fill = PatternFill("solid", fgColor=YELLOW); cc.border = border
ds.row_dimensions[TOTAL_ROW].height = 18

# ---------- Blok 5 Pelanggan dengan Tunggakan Terbesar ----------
r = TOTAL_ROW + 1  # 73: baris kosong pemisah
ds.row_dimensions[r].height = 8
r += 1  # 74: judul blok
ds.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
c = ds.cell(row=r, column=1, value="5 Pelanggan dengan Tunggakan Terbesar"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
r += 1  # 75: header
c = ds.cell(row=r, column=1, value="Peringkat"); c.font = head_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
c = ds.cell(row=r, column=2, value="Pelanggan"); c.font = head_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
for col in (3, 4):
    cc = ds.cell(row=r, column=col); cc.fill = PatternFill("solid", fgColor=GREEN); cc.border = border
ds.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
c = ds.cell(row=r, column=5, value="Total Tunggakan (Rp)"); c.font = head_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
for col in (6, 7):
    cc = ds.cell(row=r, column=col); cc.fill = PatternFill("solid", fgColor=GREEN); cc.border = border
ds.row_dimensions[r].height = 22
TOP_FIRST = r + 1  # 76
for i in range(5):
    rr = TOP_FIRST + i
    fill = PatternFill("solid", fgColor=CREAM) if (i + 1) % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=i + 1); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    ds.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=4)
    c = ds.cell(row=rr, column=2, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.alignment = Alignment(vertical="center")
    for col in (3, 4):
        cc = ds.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=YELLOW); cc.border = border
    ds.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=7)
    c = ds.cell(row=rr, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    for col in (6, 7):
        cc = ds.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=YELLOW); cc.border = border
    ds.row_dimensions[rr].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:G{LAST}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran: dari data yang sama) ----------
faktur_harapan = []
for idx, ((nama, tf, jt, jumlah), umur) in enumerate(zip(ROWS, _umurs), 1):
    faktur_harapan.append({
        "no_faktur": f"INV-{idx:03d}",
        "pelanggan": nama,
        "tanggal_faktur": tf,
        "tanggal_jatuh_tempo": jt,
        "jumlah_piutang": jumlah,
        "umur": umur,
        "bucket": bucket_of(umur),
    })
total_per_bucket = []
for b in BUCKETS:
    total_per_bucket.append({
        "bucket": b,
        "total": sum(j for (_n, _t, _j, j), u in zip(ROWS, _umurs) if bucket_of(u) == b),
    })
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-13",
    "sheets": ["Instruksi", "Umur Piutang"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-13-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-13",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-13 Office Quest",
    "type": "spreadsheet",
    "faktur_harapan": faktur_harapan,
    "total_per_bucket": total_per_bucket,
    "total_piutang": sum(j for *_r, j in ROWS),
    "pelanggan_tunggakan_terbesar": [
        {"pelanggan": n, "total_tunggakan": t} for n, t in _top[:5]
    ],
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

wb.save(OUT)
print(f"Rows: {len(ROWS)} faktur, baris {FIRST}..{LAST}; Rekap baris {REKAP_FIRST}..{TOTAL_ROW}; Top-5 baris {TOP_FIRST}..{TOP_FIRST + 4}")
print(f"Total piutang: {meta['total_piutang']}; per bucket: {[(t['bucket'], t['total']) for t in total_per_bucket]}")
print(f"Top-5 tunggakan: {[(t['pelanggan'], t['total_tunggakan']) for t in meta['pelanggan_tunggakan_terbesar']]}")
print("Saved:", OUT)
print("Meta:", META)
