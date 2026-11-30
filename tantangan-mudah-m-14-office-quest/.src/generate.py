#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-14 Office Quest (xlsx).

Juga menulis meta.json dari data yang sama (satu sumber kebenaran).
"""
import datetime
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-14-office-quest.xlsx")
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

# 22 baris laporan, tanggal ACAK (tidak terurut), semuanya berbeda, satu bulan
# yang sama (November 2026). Jumlah bilangan bulat 50.000-500.000.
# Total harapan: 4.230.000.
rows = [
    (datetime.date(2026, 11, 3), "Penjualan kopi tubruk", 185000),
    (datetime.date(2026, 11, 7), "Penjualan buku tulis", 240000),
    (datetime.date(2026, 11, 1), "Jasa fotokopi", 95000),
    (datetime.date(2026, 11, 12), "Penjualan permen mint", 120000),
    (datetime.date(2026, 11, 5), "Penjualan teh melati", 175000),
    (datetime.date(2026, 11, 18), "Penjualan biskuit cokelat", 210000),
    (datetime.date(2026, 11, 9), "Penjualan pulpen gel", 135000),
    (datetime.date(2026, 11, 22), "Jasa cetak kartu nama", 320000),
    (datetime.date(2026, 11, 14), "Penjualan gula pasir", 275000),
    (datetime.date(2026, 11, 2), "Penjualan air mineral", 80000),
    (datetime.date(2026, 11, 26), "Penjualan kopi susu", 310000),
    (datetime.date(2026, 11, 8), "Penjualan sabun cuci", 145000),
    (datetime.date(2026, 11, 15), "Penjualan cokelat batang", 265000),
    (datetime.date(2026, 11, 20), "Jasa penjilidan", 195000),
    (datetime.date(2026, 11, 4), "Penjualan penghapus", 60000),
    (datetime.date(2026, 11, 11), "Penjualan susu kotak", 230000),
    (datetime.date(2026, 11, 24), "Penjualan penggaris", 110000),
    (datetime.date(2026, 11, 6), "Penjualan teh botol", 160000),
    (datetime.date(2026, 11, 17), "Penjualan buku bekas", 290000),
    (datetime.date(2026, 11, 28), "Penjualan kopi sachet", 205000),
    (datetime.date(2026, 11, 10), "Penjualan pensil 2B", 75000),
    (datetime.date(2026, 11, 21), "Jasa antar paket", 350000),
]
# Baris kosong yang tersebar di antara baris data (harus dihapus pemain).
BARIS_KOSONG = [11, 19, 26]

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-14 Office Quest"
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
c = ws["A1"]; c.value = "M-14 — Lembur: Rapikan Laporan Kemarin"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-14"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Lembur / Rapikan Data"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Gabungan tiga langkah ringan dari M-01 dan M-02."),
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
c = ws.cell(row=r, column=1, value="Laporan penjualan kemarin dikirim apa adanya dan belum sempat dirapikan: tanggalnya acak, ada baris kosong nyelip di tengah tabel, dan totalnya belum dihitung. Pak Bima minta tolong dibereskan malam ini juga.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Laporan”. Di sana ada 22 baris laporan penjualan dengan tanggal acak, 3 baris kosong yang tersebar, dan baris “Total” di paling bawah.",
    "2.  Urutkan baris data berdasarkan Tanggal, dari yang paling lama ke yang paling baru — HANYA baris data (baris 5–29); jangan ikut mengurutkan baris “Total” di bawah.",
    "3.  Hapus 3 baris kosong yang tersebar di tabel.",
    "4.  Isi sel “Total” (kuning) di baris terakhir dengan rumus =SUM dari kolom Jumlah. Sesudah baris kosong dihapus, baris data adalah 5–26, jadi rumusnya =SUM(C5:C26). Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 42 if len(s) > 160 else 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah urutan tanggal (paling lama ke paling baru), tidak adanya baris kosong di tabel, dan sel Total yang sama dengan jumlah seluruh Jumlah. Satu baris salah tempat atau Total yang salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Laporan ----------
ds = wb.create_sheet("Laporan")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [16, 42, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:C1")
c = ds["A1"]; c.value = "Laporan — Penjualan Kemarin"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:C2")
c = ds["A2"]; c.value = "M-14  •  Lembur: Rapikan Laporan Kemarin  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:C3")
c = ds["A3"]; c.value = "Urutkan baris data berdasarkan Tanggal, hapus 3 baris kosong, lalu isi sel Total (kuning) dengan =SUM."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Tanggal", "Keterangan", "Jumlah (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# Tata letak: data baris 5-10 (6), kosong 11, data 12-18 (7), kosong 19,
# data 20-25 (6), kosong 26, data 27-29 (3), Total baris 30.
data_rows = [5, 6, 7, 8, 9, 10, 12, 13, 14, 15, 16, 17, 18,
            20, 21, 22, 23, 24, 25, 27, 28, 29]
assert len(data_rows) == len(rows) == 22
for idx, (rr, (tgl, ket, jml)) in enumerate(zip(data_rows, rows), 1):
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "DD/MM/YYYY"
    c = ds.cell(row=rr, column=2, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    c = ds.cell(row=rr, column=3, value=jml); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# Baris Total (terakhir): label di kolom Keterangan, sel Jumlah kuning kosong.
total_row = 30
fill_total = PatternFill("solid", fgColor=CREAM2)
c = ds.cell(row=total_row, column=1, value=None); c.fill = fill_total; c.border = border
c = ds.cell(row=total_row, column=2, value="Total"); c.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
c.fill = fill_total; c.border = border; c.alignment = Alignment(vertical="center", horizontal="left")
c = ds.cell(row=total_row, column=3, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
ds.row_dimensions[total_row].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = "A4:C29"
ds.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)

# ---------- meta.json (satu sumber kebenaran dengan generator) ----------
terurut = sorted(rows, key=lambda x: x[0])
total = sum(jml for _, _, jml in rows)
meta = {
    "format": "xlsx",
    "hadiah_koin": 500,
    "kode_tantangan": "M-14",
    "sheets": ["Instruksi", "Laporan"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-14-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-14",
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-14 Office Quest",
    "type": "spreadsheet",
    "baris_kosong": [{"alamat": f"A{r}:C{r}", "baris": r} for r in BARIS_KOSONG],
    "baris_terurut_harapan": [
        {"jumlah": jml, "keterangan": ket, "tanggal": tgl.isoformat()}
        for tgl, ket, jml in terurut
    ],
    "total_harapan": total,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True)
print(f"Rows: {len(rows)} data, baris kosong {BARIS_KOSONG}, Total baris {total_row}; Total harapan: {total}")
print("Saved:", OUT)
print("Saved:", META)
