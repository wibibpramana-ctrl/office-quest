#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-21 Office Quest (xlsx).

Menulis tantangan-mudah-m-21-office-quest.xlsx + meta.json dari data yang sama
(satu sumber kebenaran, pola M-09/M-13/M-14).
"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-21-office-quest.xlsx")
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

TARIF = 15000
# (nama, hari_hadir, tagihan_warung) — 18 karyawan.
# Tepat 3 selisih: Yoga Pratama (hadir 0, ditagih 45.000),
# Lina Marlina (hadir 3 = 45.000, ditagih 60.000),
# Putri Ayu Lestari (hadir 4 = 60.000, ditagih 75.000).
rows = [
    ("Agus Setiawan", 5, 75000),
    ("Rina Wijaya", 4, 60000),
    ("Budi Hartono", 5, 75000),
    ("Sinta Maharani", 3, 45000),
    ("Dewi Anggraini", 5, 75000),
    ("Rizal Ramadhan", 2, 30000),
    ("Maya Kusuma", 4, 60000),
    ("Yoga Pratama", 0, 45000),
    ("Anisa Rahmawati", 5, 75000),
    ("Lina Marlina", 3, 60000),
    ("Eko Prasetyo", 4, 60000),
    ("Fitri Handayani", 5, 75000),
    ("Bambang Sutrisno", 1, 15000),
    ("Kartika Sari", 2, 30000),
    ("Hendra Saputra", 3, 45000),
    ("Putri Ayu Lestari", 4, 75000),
    ("Dedi Kurniawan", 5, 75000),
    ("Ratna Dewi", 2, 30000),
]

def hitungan(hari):
    return hari * TARIF

def keterangan(warung, hitung):
    return "Sesuai" if warung == hitung else "Selisih"

tagihan_harapan = [
    {"nama": nama, "hari_hadir": hari,
     "tagihan_hitungan": hitungan(hari),
     "keterangan": keterangan(warung, hitungan(hari))}
    for nama, hari, warung in rows
]
total_tagihan = sum(e["tagihan_hitungan"] for e in tagihan_harapan)

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-21 Office Quest"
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
c = ws["A1"]; c.value = "M-21 — Rekap Uang Makan Karyawan Seminggu"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-21"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Keuangan & Anggaran"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Kasus nyata HR harian: perkalian, total, dan satu penandaan selisih."),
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
c = ws.cell(row=r, column=1, value="Warung langganan kantor menagih uang makan seminggu sekaligus. Bu Olla harus mencocokkan tagihan dengan daftar hadir sebelum membayar \u2014 jangan sampai kantor membayar lebih.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cUang Makan\u201d. Di sana ada 18 karyawan dengan Hari Hadir, Tarif per Hari (Rp15.000), dan Tagihan Warung dari warung langganan.",
    '2.  Di kolom \u201cTagihan Hitungan (Rp)\u201d (sel kuning), isi tiap baris dengan Hari Hadir dikali Tarif per Hari \u2014 contoh untuk baris 7: =B7*C7. Salin rumusnya ke baris-baris lain.',
    '3.  Di kolom \u201cKeterangan\u201d (sel kuning), isi tiap baris dengan rumus IF: bila Tagihan Warung sama dengan Tagihan Hitungan tulis \u201cSesuai\u201d, bila berbeda tulis \u201cSelisih\u201d \u2014 contoh untuk baris 7: =IF(D7=E7,"Sesuai","Selisih").',
    '4.  Di blok Rekap di bawah tabel, isi sel \u201cTotal Tagihan (Rp)\u201d (kuning) dengan =SUM dari kolom Tagihan Hitungan \u2014 contoh: =SUM(E7:E24). Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.',
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Tagihan Hitungan (hari hadir dikali tarif), kolom Keterangan (Sesuai bila tagihan warung sama dengan hitungan, Selisih bila berbeda), dan Total Tagihan di blok Rekap. Tiga orang yang tagihannya selisih harus tertandai \u201cSelisih\u201d.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Uang Makan ----------
um = wb.create_sheet("Uang Makan")
um.sheet_properties.pageSetUpPr.fitToPage = True
um.page_setup.orientation = "portrait"; um.page_setup.paperSize = um.PAPERSIZE_A4
um.page_setup.fitToWidth = 1; um.page_setup.fitToHeight = 1
um.print_title_rows = "1:6"
widths = [24, 12, 16, 18, 18, 14]
for i, w in enumerate(widths, 1):
    um.column_dimensions[get_column_letter(i)].width = w

um.merge_cells("A1:F1")
c = um["A1"]; c.value = "Uang Makan — Rekap Seminggu"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
um.row_dimensions[1].height = 30
um.merge_cells("A2:F2")
c = um["A2"]; c.value = "M-21  •  Rekap Uang Makan Karyawan Seminggu  •  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
um.row_dimensions[2].height = 18
um.merge_cells("A3:F3")
c = um["A3"]; c.value = "Isi kolom kuning: Tagihan Hitungan = Hari Hadir \u00d7 Tarif per Hari, lalu tandai Keterangan dengan IF. Total Tagihan ada di blok Rekap."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
um.row_dimensions[3].height = 16

# Baris tarif tetap (pola M-10 Saldo Awal / M-17 Harga per Cangkir).
um.merge_cells("A4:B4")
c = um.cell(row=4, column=1, value="Tarif per Hari (Rp)"); c.font = label_font; c.alignment = Alignment(vertical="center")
c = um.cell(row=4, column=3, value=TARIF); c.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="center")
um.merge_cells("D4:F4")
c = um.cell(row=4, column=4, value="Tarif berlaku sama untuk semua karyawan.")
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
um.row_dimensions[4].height = 18

headers = ["Nama", "Hari Hadir", "Tarif per Hari (Rp)", "Tagihan Warung (Rp)", "Tagihan Hitungan (Rp)", "Keterangan"]
for i, h in enumerate(headers, 1):
    c = um.cell(row=6, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
um.row_dimensions[6].height = 22

first, last = 7, 6 + len(rows)
for idx, (nama, hari, warung) in enumerate(rows, 1):
    rr = 6 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = um.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    c = um.cell(row=rr, column=2, value=hari); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = um.cell(row=rr, column=3, value=TARIF); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    c = um.cell(row=rr, column=4, value=warung); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    # Kolom Tagihan Hitungan + Keterangan: kosong, kuning — diisi pemain.
    for col in (5, 6):
        c = um.cell(row=rr, column=col, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    um.row_dimensions[rr].height = 16

# Blok Rekap (pola M-07/M-09/M-15/M-17): baris kosong pemisah, heading, satu baris jawaban.
rekap_head = last + 2
um.merge_cells(start_row=rekap_head, start_column=1, end_row=rekap_head, end_column=6)
c = um.cell(row=rekap_head, column=1, value="Rekap — Total Tagihan Seminggu")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
rekap_row = rekap_head + 1
um.merge_cells(start_row=rekap_row, start_column=1, end_row=rekap_row, end_column=4)
c = um.cell(row=rekap_row, column=1, value="Total Tagihan (Rp)"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center")
um.merge_cells(start_row=rekap_row, start_column=5, end_row=rekap_row, end_column=6)
c = um.cell(row=rekap_row, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.number_format = "#,##0"
um.row_dimensions[rekap_row].height = 18

um.freeze_panes = "A7"
um.auto_filter.ref = f"A6:F{last}"
um.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 500,
    "kode_tantangan": "M-21",
    "sheets": ["Instruksi", "Uang Makan"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-21-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-21",
    "tagihan_harapan": tagihan_harapan,
    "tarif_per_hari": TARIF,
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-21 Office Quest",
    "total_tagihan": total_tagihan,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True)

print(f"Rows: {len(rows)} karyawan, baris {first}..{last}; Rekap baris {rekap_row}; Total tagihan harapan: {total_tagihan}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
