#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-22 Office Quest (xlsx).

Menulis file .xlsx dan meta.json dari data yang sama (satu sumber kebenaran).
"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-22-office-quest.xlsx")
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

# Data: (bulan, internet, listrik). Jumlah Internet 2.250.000 (rata-rata 375.000),
# jumlah Listrik 2.880.000 (rata-rata 480.000); November total tertinggi dan
# di atas rata-rata total (855.000) — sesuai cerita "tagihan melonjak".
rows = [
    ("Juni 2026", 350000, 420000),
    ("Juli 2026", 350000, 450000),
    ("Agustus 2026", 380000, 480000),
    ("September 2026", 360000, 460000),
    ("Oktober 2026", 390000, 500000),
    ("November 2026", 420000, 570000),
]
total_per_bulan = [internet + listrik for _, internet, listrik in rows]
rata_internet = sum(r[1] for r in rows) // len(rows)
rata_listrik = sum(r[2] for r in rows) // len(rows)
selisih_internet = rows[-1][1] - rata_internet
selisih_listrik = rows[-1][2] - rata_listrik
tagihan_tertinggi = max(total_per_bulan)
bulan_termahal = rows[total_per_bulan.index(tagihan_tertinggi)][0]

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-22 Office Quest"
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
c = ws["A1"]; c.value = "M-22 — Cek Tagihan Internet dan Listrik Kantor"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-22"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Tono"),
    ("Jenis", "Keuangan & Anggaran"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Membaca tren sederhana dari angka bulanan; AVERAGE, selisih, dan MAX."),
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
c = ws.cell(row=r, column=1, value="Tagihan internet dan listrik kantor bulan ini melonjak. Tono, yang mengurus operasional kantor sehari-hari, minta perbandingan 6 bulan terakhir dihitung rapi sebelum ia melapor ke Pak Bima.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cTagihan 6 Bulan\u201d. Di sana ada tagihan internet dan listrik Juni sampai November 2026 \u2014 November adalah \u201cbulan ini\u201d.",
    "2.  Di kolom \u201cTotal\u201d (sel kuning), isi tiap baris dengan Internet ditambah Listrik \u2014 contoh untuk baris 5: =B5+C5. Salin rumusnya ke baris-baris lain.",
    "3.  Di blok \u201cRekap\u201d di bawah tabel, isi keenam sel kuning: \u201cRata-rata Internet\u201d dengan =AVERAGE(B5:B10), \u201cRata-rata Listrik\u201d dengan =AVERAGE(C5:C10), \u201cSelisih Internet Bulan Ini\u201d dengan =B10-D13, \u201cSelisih Listrik Bulan Ini\u201d dengan =C10-D14, dan \u201cTagihan Tertinggi\u201d dengan =MAX(D5:D10).",
    "4.  Untuk \u201cBulan Termahal\u201d, TULIS nama bulannya sebagai teks (bukan rumus) \u2014 bulan yang Total-nya paling besar. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Total, kedua rata-rata, kedua selisih, Tagihan Tertinggi, dan Bulan Termahal \u2014 tiap nilai harus sama dengan hitungan dari data di tabel. Selisih dihitung sebagai tagihan bulan ini dikurangi rata-rata.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Tagihan 6 Bulan ----------
ds = wb.create_sheet("Tagihan 6 Bulan")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [22, 18, 18, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "Tagihan 6 Bulan — Internet dan Listrik"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "M-22  •  Cek Tagihan Internet dan Listrik Kantor  •  Pemberi: Tono"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Isi kolom \u201cTotal\u201d (kuning) dengan Internet ditambah Listrik. Isi blok \u201cRekap\u201d di bawah dengan AVERAGE, selisih, MAX, dan nama bulan termahal."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Bulan", "Internet (Rp)", "Listrik (Rp)", "Total (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=row[0]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    for col, v in ((2, row[1]), (3, row[2])):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center")
        c.number_format = "#,##0"
    # Kolom Total: kosong, kuning — diisi pemain (Internet ditambah Listrik).
    c = ds.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# Blok Rekap: baris 11 kosong pemisah, baris 12 heading, baris 13-18 jawaban.
ds.merge_cells("A12:D12")
c = ds["A12"]; c.value = "Rekap — Perbandingan 6 Bulan"
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); c.alignment = Alignment(vertical="center")
rekap = [
    "Rata-rata Internet",
    "Rata-rata Listrik",
    "Selisih Internet Bulan Ini",
    "Selisih Listrik Bulan Ini",
    "Tagihan Tertinggi",
    "Bulan Termahal",
]
for i, label in enumerate(rekap):
    rr = 13 + i
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    c = ds.cell(row=rr, column=1, value=label); c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2)
    c.alignment = Alignment(vertical="center")
    c = ds.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    if i < 5:
        c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:D{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 500,
    "kode_tantangan": "M-22",
    "sheets": ["Instruksi", "Tagihan 6 Bulan"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-22-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-22",
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-22 Office Quest",
    "type": "spreadsheet",
    "total_per_bulan": [
        {"bulan": bulan, "total": total} for (bulan, _, _), total in zip(rows, total_per_bulan)
    ],
    "rata_rata_internet": rata_internet,
    "rata_rata_listrik": rata_listrik,
    "selisih_internet_bulan_ini": selisih_internet,
    "selisih_listrik_bulan_ini": selisih_listrik,
    "tagihan_tertinggi": tagihan_tertinggi,
    "bulan_termahal": bulan_termahal,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(rows)} bulan, baris {first}..{last}; Total harapan: {total_per_bulan}")
print(f"Rata-rata Internet {rata_internet}, Listrik {rata_listrik}; "
      f"Selisih {selisih_internet}/{selisih_listrik}; Tertinggi {tagihan_tertinggi} ({bulan_termahal})")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
