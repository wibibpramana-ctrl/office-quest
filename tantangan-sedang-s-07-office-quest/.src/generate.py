#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-07 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-07-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-07 Office Quest"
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
c = ws["A1"]; c.value = "S-07 — Diskon Otomatis Bertingkat"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-07"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Miko"),
    ("Jenis", "Rumus & Logika"),
    ("Hadiah", "2.500 koin + EKS-04 Kacamata Baca Sage  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Ujian utama IF bertingkat di katalog; dua ambang diskon."),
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
c = ws.cell(row=r, column=1, value="Toko memberi diskon bertingkat: belanja di atas Rp200.000 diskon 5%, di atas Rp500.000 diskon 10%, di bawah itu tanpa diskon. Miko lelah menghitung manual \u2014 sekarang aturannya diuji di tabel ini: satu rumus IF bertingkat untuk semua transaksi.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cTransaksi\u201d. Di sana ada 30 transaksi dengan Total Belanja yang sudah terisi.",
    "2.  Di kolom \u201cDiskon (Rp)\u201d (sel kuning), isi tiap baris dengan rumus IF bertingkat \u2014 contoh untuk baris 5: =IF(B5>500000,B5*10%,IF(B5>200000,B5*5%,0)). Cek ambang 500.000 dulu, baru 200.000: bila Total Belanja di atas 500.000, diskonnya 10%; bila di atas 200.000, diskonnya 5%; bila tidak, diskonnya 0. Perhatikan jebakan batasnya: total tepat 500.000 mendapat 5% (karena tidak \u201cdi atas 500.000\u201d), dan total tepat 200.000 tidak mendapat diskon (karena tidak \u201cdi atas 200.000\u201d).",
    "3.  Di kolom \u201cTotal Bayar (Rp)\u201d (sel kuning), isi tiap baris dengan Total Belanja dikurangi Diskon \u2014 contoh untuk baris 5: =B5-C5.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin + EKS-04 Kacamata Baca Sage diberikan sekali.",
]
for i, s in enumerate(steps):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 42 if i == 1 else 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Diskon dan Total Bayar \u2014 tiap baris harus sama dengan aturan diskon bertingkat (di atas 500.000 \u2192 10%, di atas 200.000 \u2192 5%, selain itu 0) dan total bayar = total belanja dikurangi diskon. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Transaksi ----------
ds = wb.create_sheet("Transaksi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [10, 22, 18, 20]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "Transaksi — Diskon Otomatis Bertingkat"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "S-07  •  Diskon Otomatis Bertingkat  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Isi kolom \u201cDiskon (Rp)\u201d dan \u201cTotal Bayar (Rp)\u201d (kuning) dengan rumus IF bertingkat dan pengurangan. Ingat: tepat 500.000 dapat 5%, tepat 200.000 tidak dapat diskon."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No", "Total Belanja (Rp)", "Diskon (Rp)", "Total Bayar (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# 30 transaksi, urutan acak (tidak terurut berdasarkan total).
# Kelompok 0%: 10 | 5%: 10 | 10%: 10.
# Jebakan batas: tepat 500.000 (dapat 5%) dan tepat 200.000 (dapat 0%) masing-masing 1x;
# juga 199.000, 201.000, 499.000, 501.000 (tepat di bawah/di atas ambang).
totals = [
    620000, 55000, 201000, 450000, 199000,
    710000, 320000, 120000, 501000, 75000,
    499000, 580000, 200000, 275000, 690000,
    180000, 500000, 95000, 525000, 210000,
    150000, 640000, 380000, 62000, 555000,
    245000, 88000, 730000, 410000, 750000,
]
first, last = 5, 4 + len(totals)
harapan = []
for idx, total in enumerate(totals, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=idx); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=2, value=total); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    # Kolom Diskon dan Total Bayar: kosong, kuning — diisi pemain.
    for col in (3, 4):
        c = ds.cell(row=rr, column=col, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.row_dimensions[rr].height = 16
    if total > 500000:
        diskon = total * 10 // 100
    elif total > 200000:
        diskon = total * 5 // 100
    else:
        diskon = 0
    harapan.append({"no": idx, "total_belanja": total, "diskon": diskon, "total_bayar": total - diskon})

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:D{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_item_eksklusif": "EKS-04 Kacamata Baca Sage",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-07",
    "sheets": ["Instruksi", "Transaksi"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-07-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-07",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-07 Office Quest",
    "transaksi_harapan": harapan,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(totals)} transaksi, baris {first}..{last}")
print(f"Kelompok 0%: {sum(1 for t in totals if t <= 200000)}, 5%: {sum(1 for t in totals if 200000 < t <= 500000)}, 10%: {sum(1 for t in totals if t > 500000)}")
print(f"Tepat 500.000: {sum(1 for t in totals if t == 500000)}, tepat 200.000: {sum(1 for t in totals if t == 200000)}")
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
