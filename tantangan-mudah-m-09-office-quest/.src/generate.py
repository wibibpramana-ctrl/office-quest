#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-09 Office Quest (xlsx)."""
import json
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-09-office-quest.xlsx")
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

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-09 Office Quest"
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
c = ws["A1"]; c.value = "M-09 — Berapa Paket Jio yang Terkirim Hari Ini?"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-09"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Jio"),
    ("Jenis", "Logistik"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Pasangan dari M-03, dengan konteks berbeda."),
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
c = ws.cell(row=r, column=1, value="Jio sudah mengantar paket seharian dan ingin tahu berapa yang berstatus terkirim.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cData Paket\u201d. Di sana ada 30 paket dengan Kode Paket, Tujuan, dan Status.",
    "2.  Di blok Rekap di bawah tabel ada dua sel kuning: \u201cJumlah Terkirim\u201d dan \u201cJumlah Gagal\u201d. Isi keduanya dengan rumus COUNTIF dari kolom Status \u2014 contoh untuk Terkirim: =COUNTIF(D5:D34,\u201cTerkirim\u201d). Boleh juga mengetik hasil hitungannya; pastikan angkanya sama dengan yang terhitung dari tabel.",
    "3.  Perhatikan ejaan statusnya: hanya ada tiga nilai \u2014 \u201cTerkirim\u201d, \u201cGagal\u201d, \u201cDalam Perjalanan\u201d \u2014 tulis persis seperti di tabel, termasuk huruf besarnya.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah dua sel Rekap \u2014 \u201cJumlah Terkirim\u201d harus sama dengan jumlah paket berstatus \u201cTerkirim\u201d dan \u201cJumlah Gagal\u201d sama dengan jumlah paket berstatus \u201cGagal\u201d. Satu angka salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Paket ----------
ds = wb.create_sheet("Data Paket")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [8, 16, 30, 22]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "Data Paket — Pengiriman Jio Hari Ini"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "M-09  •  Berapa Paket Jio yang Terkirim Hari Ini?  •  Pemberi: Jio"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Hitung paket \u201cTerkirim\u201d dan \u201cGagal\u201d dengan COUNTIF, lalu tulis hasilnya di blok Rekap di bawah tabel (sel kuning)."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No", "Kode Paket", "Tujuan", "Status"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

tujuan = [
    "Jakarta", "Bandung", "Surabaya", "Medan", "Semarang",
    "Yogyakarta", "Makassar", "Denpasar", "Balikpapan", "Palembang",
    "Malang", "Bogor", "Bekasi", "Tangerang", "Depok",
    "Solo", "Cirebon", "Pekanbaru", "Batam", "Pontianak",
    "Jakarta", "Surabaya", "Bandung", "Medan", "Yogyakarta",
    "Semarang", "Denpasar", "Malang", "Bogor", "Bekasi",
]
status = (["Terkirim"] * 19) + (["Dalam Perjalanan"] * 6) + (["Gagal"] * 5)
random.Random(9).shuffle(status)
assert len(tujuan) == 30 and len(status) == 30

first, last = 5, 4 + len(tujuan)
for idx, (t, s) in enumerate(zip(tujuan, status), 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    vals = [idx, f"PKG-{idx:02d}", t, s]
    for col, v in enumerate(vals, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col in (1, 2, 4) else "left")
    ds.row_dimensions[rr].height = 16

# Blok Rekap: satu baris kosong pemisah (35), lalu dua baris jawaban.
rekap = [("Jumlah Terkirim", status.count("Terkirim")),
         ("Jumlah Gagal", status.count("Gagal"))]
for i, (label, _) in enumerate(rekap):
    rr = 36 + i
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    a = ds.cell(row=rr, column=1, value=label); a.font = label_font
    a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    for col in (2, 3):
        cc = ds.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    a.border = border
    # Sel jawaban: kosong, kuning — diisi pemain dengan COUNTIF.
    c = ds.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.alignment = center; c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:D{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 500,
    "jumlah_dalam_perjalanan_harapan": status.count("Dalam Perjalanan"),
    "jumlah_gagal_harapan": status.count("Gagal"),
    "jumlah_terkirim_harapan": status.count("Terkirim"),
    "kode_tantangan": "M-09",
    "sheets": ["Instruksi", "Data Paket"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-09-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-09",
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-09 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

wb.save(OUT)
print(f"Rows: {len(tujuan)} paket, baris {first}..{last}; Rekap baris 36..37")
print(f"Harapan: Terkirim={meta['jumlah_terkirim_harapan']}, Gagal={meta['jumlah_gagal_harapan']}, Dalam Perjalanan={meta['jumlah_dalam_perjalanan_harapan']}")
print("Saved:", OUT)
print("Meta:", META)
