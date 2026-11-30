#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-24 Office Quest (xlsx).

Menulis tantangan-mudah-m-24-office-quest.xlsx dan meta.json dari data yang
sama (satu sumber kebenaran, seperti M-09/M-13/M-14).
"""
import datetime
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-24-office-quest.xlsx")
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

# ---------- Data: 30 catatan donasi, November 2026, dikelompokkan per minggu ----------
# Minggu 1: 1-7 Nov, Minggu 2: 8-14 Nov, Minggu 3: 15-21 Nov, Minggu 4: 22-30 Nov.
# Total mingguan: 270.000 / 410.000 / 265.000 / 315.000 (semua berbeda);
# total bulan 1.260.000 habis dibagi 4 (rata-rata 315.000); minggu terbesar Minggu 2.
DATA = [
    # (tanggal, minggu, donasi)
    (datetime.date(2026, 11, 1), "Minggu 1", 25000),
    (datetime.date(2026, 11, 2), "Minggu 1", 50000),
    (datetime.date(2026, 11, 3), "Minggu 1", 10000),
    (datetime.date(2026, 11, 4), "Minggu 1", 75000),
    (datetime.date(2026, 11, 5), "Minggu 1", 20000),
    (datetime.date(2026, 11, 6), "Minggu 1", 30000),
    (datetime.date(2026, 11, 7), "Minggu 1", 15000),
    (datetime.date(2026, 11, 7), "Minggu 1", 45000),
    (datetime.date(2026, 11, 8), "Minggu 2", 100000),
    (datetime.date(2026, 11, 9), "Minggu 2", 40000),
    (datetime.date(2026, 11, 10), "Minggu 2", 60000),
    (datetime.date(2026, 11, 11), "Minggu 2", 25000),
    (datetime.date(2026, 11, 12), "Minggu 2", 80000),
    (datetime.date(2026, 11, 13), "Minggu 2", 35000),
    (datetime.date(2026, 11, 14), "Minggu 2", 55000),
    (datetime.date(2026, 11, 14), "Minggu 2", 15000),
    (datetime.date(2026, 11, 15), "Minggu 3", 30000),
    (datetime.date(2026, 11, 16), "Minggu 3", 20000),
    (datetime.date(2026, 11, 17), "Minggu 3", 65000),
    (datetime.date(2026, 11, 18), "Minggu 3", 45000),
    (datetime.date(2026, 11, 19), "Minggu 3", 10000),
    (datetime.date(2026, 11, 20), "Minggu 3", 70000),
    (datetime.date(2026, 11, 21), "Minggu 3", 25000),
    (datetime.date(2026, 11, 22), "Minggu 4", 50000),
    (datetime.date(2026, 11, 23), "Minggu 4", 15000),
    (datetime.date(2026, 11, 24), "Minggu 4", 90000),
    (datetime.date(2026, 11, 25), "Minggu 4", 35000),
    (datetime.date(2026, 11, 26), "Minggu 4", 55000),
    (datetime.date(2026, 11, 27), "Minggu 4", 30000),
    (datetime.date(2026, 11, 30), "Minggu 4", 40000),
]

# Rentang baris tiap minggu (baris data mulai baris 5).
FIRST = 5
ranges = {}
for i, (_, minggu, _) in enumerate(DATA):
    rr = FIRST + i
    ranges.setdefault(minggu, [rr, rr])
    ranges[minggu][1] = rr
totals = {}
for minggu in ("Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4"):
    totals[minggu] = sum(d for _, m, d in DATA if m == minggu)
total_bulan = sum(totals.values())
rata_rata = total_bulan // 4
minggu_terbesar = max(totals, key=totals.get)
assert len(set(totals.values())) == 4, "total mingguan harus berbeda semua"
assert total_bulan % 4 == 0, "total bulan harus habis dibagi 4"

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-24 Office Quest"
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
c = ws["A1"]; c.value = "M-24 — Rekap Donasi Kotak Amal Kantor"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-24"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Rina"),
    ("Jenis", "Rekap & Laporan"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Gabungan SUM, AVERAGE, dan MAX dalam satu rekap kecil."),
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
c = ws.cell(row=r, column=1, value="Kotak amal kantor dibuka akhir bulan. Rina ditugasi membuat rekap yang bisa ditempel transparan untuk semua karyawan, supaya semua orang bisa melihat berapa donasi yang terkumpul tiap minggu.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
w1 = ranges["Minggu 1"]; w2 = ranges["Minggu 2"]; w3 = ranges["Minggu 3"]; w4 = ranges["Minggu 4"]
steps = [
    "1.  Buka sheet \u201cDonasi\u201d. Di sana ada 30 catatan donasi selama November 2026, sudah dikelompokkan per minggu (Minggu 1: 1\u20137 Nov, Minggu 2: 8\u201314 Nov, Minggu 3: 15\u201321 Nov, Minggu 4: 22\u201330 Nov).",
    f"2.  Di blok \u201cRekap\u201d di bawah tabel, isi \u201cTotal Minggu 1\u201d sampai \u201cTotal Minggu 4\u201d (sel kuning) dengan SUM dari baris-baris minggu itu \u2014 contoh untuk Minggu 1: =SUM(D{w1[0]}:D{w1[1]}). Lanjutkan untuk Minggu 2 (=SUM(D{w2[0]}:D{w2[1]})), Minggu 3 (=SUM(D{w3[0]}:D{w3[1]})), dan Minggu 4 (=SUM(D{w4[0]}:D{w4[1]})).",
    "3.  Isi \u201cTotal Bulan\u201d dengan =SUM(D37:D40) \u2014 jumlah keempat total mingguan. Isi \u201cRata-rata per Minggu\u201d dengan =AVERAGE(D37:D40).",
    "4.  Isi \u201cMinggu Terbesar\u201d dengan menulis nama minggunya sebagai teks (misalnya \u201cMinggu 2\u201d) \u2014 minggu yang total donasinya paling besar. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok Rekap \u2014 tiap total mingguan harus sama dengan jumlah donasi minggu itu, Total Bulan sama dengan jumlah keempat total mingguan, Rata-rata per Minggu sama dengan Total Bulan dibagi 4, dan Minggu Terbesar harus minggu dengan total donasi paling besar.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Donasi ----------
ds = wb.create_sheet("Donasi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [10, 16, 14, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "Donasi Kotak Amal — November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "M-24  •  Rekap Donasi Kotak Amal Kantor  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Donasi sudah dikelompokkan per minggu. Isi blok \u201cRekap\u201d di bawah tabel (sel kuning) dengan SUM, AVERAGE, dan nama minggu terbesar."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No", "Tanggal", "Minggu", "Donasi (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

last = FIRST + len(DATA) - 1
for idx, (tgl, minggu, donasi) in enumerate(DATA, 1):
    rr = FIRST + idx - 1
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    vals = [idx, tgl, minggu, donasi]
    for col, v in enumerate(vals, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        if col == 2:
            c.number_format = "DD/MM/YYYY"
        if col == 4:
            c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# Blok Rekap: baris 35 kosong pemisah, heading baris 36, jawaban baris 37-43.
ds.row_dimensions[35].height = 8
ds.merge_cells("A36:D36")
c = ds["A36"]; c.value = "Rekap — Total Donasi November 2026"
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[36].height = 22
rekap_labels = [
    "Total Minggu 1", "Total Minggu 2", "Total Minggu 3", "Total Minggu 4",
    "Total Bulan", "Rata-rata per Minggu", "Minggu Terbesar",
]
for i, label in enumerate(rekap_labels):
    rr = 37 + i
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    a = ds.cell(row=rr, column=1, value=label); a.font = label_font; a.alignment = Alignment(vertical="center")
    c = ds.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.font = body_font; c.alignment = Alignment(vertical="center", horizontal="center")
    if label != "Minggu Terbesar":
        c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:D{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 500,
    "kode_tantangan": "M-24",
    "sheets": ["Instruksi", "Donasi"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-24-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-24",
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-24 Office Quest",
    "type": "spreadsheet",
    "total_mingguan": [
        {"minggu": m, "total": totals[m]} for m in ("Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4")
    ],
    "total_bulan": total_bulan,
    "rata_rata_per_minggu": rata_rata,
    "minggu_terbesar": minggu_terbesar,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, separators=(",", ":"))

print(f"Rows: {len(DATA)} catatan, baris {FIRST}..{last}; rentang minggu: {ranges}")
print(f"Total mingguan: {totals}; total bulan {total_bulan}; rata-rata {rata_rata}; minggu terbesar {minggu_terbesar}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
