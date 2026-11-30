#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-13 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-13-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-13 Office Quest"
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
c = ws["A1"]; c.value = "S-13 — Komisi Bertingkat untuk Tim Sales"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-13"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Keuangan & Anggaran / Rumus & Logika"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Mirip S-07, tapi dua tahap: hitung persen dulu, baru komisi."),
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
c = ws.cell(row=r, column=1, value="Komisi sales dihitung bertingkat dari pencapaian target: di bawah 80% tanpa komisi, 80–100% komisi 3%, di atas 100% komisi 7%. Pak Bima minta dihitung untuk 15 orang sales \u2014 persen dulu, baru komisi.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cSales\u201d. Di sana ada 15 sales dengan Target dan Penjualan yang sudah terisi.",
    "2.  Di kolom \u201c% Pencapaian\u201d (sel kuning), isi tiap baris dengan Penjualan dibagi Target \u2014 contoh untuk baris 5: =C5/B5. Sel sudah diformat persen, jadi 0,85 tampil sebagai 85%.",
    "3.  Di kolom \u201cKomisi (Rp)\u201d (sel kuning), isi tiap baris dengan rumus IF bertingkat \u2014 contoh untuk baris 5: =IF(D5>1,C5*7%,IF(D5>=0.8,C5*3%,0)). Bila persen pencapaian di atas 100%, komisi 7% dari Penjualan; bila 80–100%, komisi 3% dari Penjualan; bila di bawah 80%, komisi 0. Perhatikan jebakan batasnya: tepat 80% mendapat komisi 3% (karena rentang 80–100%), dan tepat 100% juga mendapat komisi 3% \u2014 bukan 7% \u2014 karena 7% hanya untuk yang di atas 100%.",
    "4.  Di blok \u201cRekap\u201d di bawah tabel, isi \u201cTotal Komisi\u201d dengan jumlah semua komisi \u2014 contoh: =SUM(E5:E19).",
    "5.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.",
]
for i, s in enumerate(steps):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 42 if i == 2 else 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom % Pencapaian, kolom Komisi, dan Total Komisi \u2014 persen harus sama dengan Penjualan dibagi Target, komisi harus mengikuti aturan bertingkat (di bawah 80% \u2192 0; 80–100% \u2192 3% dari Penjualan; di atas 100% \u2192 7% dari Penjualan), dan total komisi harus sama dengan jumlah semua komisi. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Sales ----------
ds = wb.create_sheet("Sales")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [24, 20, 20, 16, 20]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "Sales — Komisi Bertingkat untuk Tim Sales"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "S-13  •  Komisi Bertingkat untuk Tim Sales  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Isi kolom \u201c% Pencapaian\u201d dan \u201cKomisi (Rp)\u201d (kuning) dengan rumus persen dan IF bertingkat, lalu isi \u201cTotal Komisi\u201d di blok Rekap. Ingat: tepat 80% dan tepat 100% sama-sama mendapat komisi 3%."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Target (Rp)", "Penjualan (Rp)", "% Pencapaian", "Komisi (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# 15 sales. Kelompok: tanpa komisi 4 | komisi 3% 7 | komisi 7% 4.
# Jebakan batas: tepat 80% (Dedi Kurniawan, dapat 3%) dan tepat 100%
# (Maya Kusuma, dapat 3% bukan 7%) masing-masing 1x.
rows = [
    ("Rina Wijaya", 20000000, 13000000),
    ("Dedi Kurniawan", 25000000, 20000000),
    ("Sinta Maharani", 40000000, 36800000),
    ("Agus Setiawan", 30000000, 33000000),
    ("Maya Kusuma", 15000000, 15000000),
    ("Yoga Pratama", 50000000, 37500000),
    ("Lina Marlina", 10000000, 12500000),
    ("Rizal Ramadhan", 35000000, 30800000),
    ("Anisa Rahmawati", 20000000, 19000000),
    ("Budi Santosa", 45000000, 27000000),
    ("Ratna Dewi", 30000000, 31500000),
    ("Fajar Ramadhan", 25000000, 21000000),
    ("Putri Ayu Lestari", 12000000, 8400000),
    ("Andi Pratama", 40000000, 47200000),
    ("Dewi Lestari", 18000000, 16200000),
]
first, last = 5, 4 + len(rows)
harapan = []
for idx, (nama, target, penjualan) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    for col, v in ((2, target), (3, penjualan)):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    # Kolom % Pencapaian: kosong, kuning — diisi pemain (=Penjualan/Target).
    c = ds.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "0%"
    # Kolom Komisi: kosong, kuning — diisi pemain (IF bertingkat).
    c = ds.cell(row=rr, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16
    persen = penjualan / target
    assert abs(persen * 100 - round(persen * 100)) < 1e-9, (nama, persen)
    if persen < 0.8:
        komisi = 0
    elif persen <= 1.0:
        komisi = penjualan * 3 // 100
    else:
        komisi = penjualan * 7 // 100
    harapan.append({"nama": nama, "target": target, "penjualan": penjualan,
                    "persen_pencapaian": persen, "komisi": komisi})

# Blok Rekap: baris 20 kosong pemisah, heading baris 21, jawaban baris 22.
ds.merge_cells("A21:E21")
c = ds["A21"]; c.value = "Rekap — Total Komisi"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.merge_cells("A22:D22")
c = ds.cell(row=22, column=1, value="Total Komisi"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center")
c = ds.cell(row=22, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.number_format = "#,##0"
ds.row_dimensions[22].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:E{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

total_komisi = sum(h["komisi"] for h in harapan)

meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-13",
    "sheets": ["Instruksi", "Sales"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-13-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-13",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-13 Office Quest",
    "sales_harapan": harapan,
    "total_komisi": total_komisi,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(rows)} sales, baris {first}..{last}")
print(f"Kelompok tanpa komisi: {sum(1 for h in harapan if h['komisi'] == 0 and h['persen_pencapaian'] < 0.8)}, 3%: {sum(1 for h in harapan if 0.8 <= h['persen_pencapaian'] <= 1.0)}, 7%: {sum(1 for h in harapan if h['persen_pencapaian'] > 1.0)}")
print(f"Tepat 80%: {sum(1 for h in harapan if h['persen_pencapaian'] == 0.8)}, tepat 100%: {sum(1 for h in harapan if h['persen_pencapaian'] == 1.0)}")
print(f"Total Komisi harapan: {total_komisi}")
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
