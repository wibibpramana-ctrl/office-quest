#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-15 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-15-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-15 Office Quest"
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
c = ws["A1"]; c.value = "S-15 — Opname: Stok Fisik vs Sistem"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-15"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Miko"),
    ("Jenis", "Audit / Stok & Inventaris"),
    ("Hadiah", "2.500 koin + EKS-05 Syal Rajut Kantor  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Jembatan menuju audit besar di tingkat Sulit."),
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
c = ws.cell(row=r, column=1, value="Opname akhir bulan menemukan stok fisik tidak selalu sama dengan catatan sistem. Miko minta daftar selisihnya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Opname”. Di sana ada 50 barang toko dengan Stok Sistem dan Stok Fisik.",
    "2.  Di kolom “Selisih” (sel kuning), isi tiap baris dengan Stok Fisik dikurangi Stok Sistem — contoh untuk baris 5: =D5-C5. Boleh juga mengetik hasil hitungannya; salin rumusnya ke baris-baris lain bila memakai rumus.",
    "3.  Di kolom “Status” (sel kuning), isi tiap baris dengan rumus IF dari kolom Selisih — contoh untuk baris 5: =IF(E5=0,\"Cocok\",\"Selisih\"). Selisih bisa negatif (fisik kurang dari sistem) — itu tetap “Selisih”, bukan “Cocok”.",
    "4.  Di blok “Rekap” di bawah tabel, isi “Jumlah Barang Selisih” dengan =COUNTIF(F5:F54,\"Selisih\"). Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 2.500 koin + EKS-05 Syal Rajut Kantor diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Selisih dan Status — tiap baris harus sama dengan Stok Fisik dikurangi Stok Sistem, dan Status “Cocok” hanya bila selisih 0; “Jumlah Barang Selisih” harus sama dengan banyaknya barang berstatus “Selisih”. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Opname ----------
ds = wb.create_sheet("Opname")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [14, 34, 14, 14, 14, 16]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:F1")
c = ds["A1"]; c.value = "Opname — Stok Fisik vs Sistem"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:F2")
c = ds["A2"]; c.value = "S-15  •  Opname: Stok Fisik vs Sistem  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:F3")
c = ds["A3"]; c.value = "Isi kolom “Selisih” (kuning) dengan Stok Fisik dikurangi Stok Sistem, lalu kolom “Status” (kuning) dengan IF: selisih 0 → “Cocok”, selain itu “Selisih”."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Kode Barang", "Nama Barang", "Stok Sistem", "Stok Fisik", "Selisih", "Status"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# 50 barang. 15 barang berselisih (7 negatif, 8 positif — semua selisih BERBEDA),
# 35 barang cocok (sistem = fisik). Selisih bukan nol: -12,-5,-2,-9,-7,-3,-1,
# +8,+15,+4,+1,+10,+6,+13,+2.
rows = [
    ("BRG-01", "Permen Mint", 120, 120),
    ("BRG-02", "Permen Jahe", 80, 80),
    ("BRG-03", "Kopi Tubruk", 120, 108),
    ("BRG-04", "Kopi Susu", 90, 90),
    ("BRG-05", "Gula Pasir 1 kg", 60, 60),
    ("BRG-06", "Teh Melati", 75, 83),
    ("BRG-07", "Biskuit Cokelat", 50, 50),
    ("BRG-08", "Permen Stroberi", 110, 110),
    ("BRG-09", "Kopi Hitam Sachet", 85, 80),
    ("BRG-10", "Air Mineral", 40, 40),
    ("BRG-11", "Pensil 2B", 45, 45),
    ("BRG-12", "Pulpen Gel Biru", 32, 47),
    ("BRG-13", "Penghapus Putih", 15, 15),
    ("BRG-14", "Penggaris 30 cm", 22, 22),
    ("BRG-15", "Buku Tulis A5", 18, 16),
    ("BRG-16", "Spidol Papan Tulis", 12, 12),
    ("BRG-17", "Kertas HVS A4 (1 rim)", 22, 22),
    ("BRG-18", "Stapler Kecil", 14, 18),
    ("BRG-19", "Isi Stapler No. 10", 18, 18),
    ("BRG-20", "Klip Kertas", 10, 10),
    ("BRG-21", "Map Plastik", 27, 18),
    ("BRG-22", "Lakban Bening", 3, 3),
    ("BRG-23", "Gunting Kecil", 14, 14),
    ("BRG-24", "Lem Stik", 9, 10),
    ("BRG-25", "Post-it Kuning", 41, 41),
    ("BRG-26", "Amplop Cokelat", 25, 25),
    ("BRG-27", "Tinta Printer Hitam", 19, 12),
    ("BRG-28", "Binder Clip Sedang", 19, 19),
    ("BRG-29", "Kalkulator Saku", 11, 11),
    ("BRG-30", "Sticky Note Warna", 30, 40),
    ("BRG-31", "Permen Kopi", 95, 95),
    ("BRG-32", "Permen Susu", 64, 64),
    ("BRG-33", "Cokelat Batang", 60, 57),
    ("BRG-34", "Kerupuk Singkong", 43, 43),
    ("BRG-35", "Kacang Goreng", 88, 88),
    ("BRG-36", "Teh Hijau Sachet", 55, 61),
    ("BRG-37", "Kopi Gula Aren", 130, 130),
    ("BRG-38", "Susu UHT Cokelat", 65, 65),
    ("BRG-39", "Jus Jeruk Kotak", 65, 64),
    ("BRG-40", "Roti Sobek", 150, 150),
    ("BRG-41", "Buku Catatan Kecil", 70, 70),
    ("BRG-42", "Pulpen Gel Hitam", 70, 83),
    ("BRG-43", "Pensil Warna 12", 55, 55),
    ("BRG-44", "Cutter Kecil", 48, 48),
    ("BRG-45", "Selotip Kecil", 40, 42),
    ("BRG-46", "Map Kertas", 33, 33),
    ("BRG-47", "Amplop Putih", 28, 28),
    ("BRG-48", "Kertas Origami", 36, 36),
    ("BRG-49", "Penghapus Pensil", 17, 17),
    ("BRG-50", "Spidol Hitam", 26, 26),
]
first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate(row, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col != 2 else "left")
        if col in (3, 4):
            c.number_format = "#,##0"
    # Kolom Selisih + Status: kosong, kuning — diisi pemain.
    for col in (5, 6):
        c = ds.cell(row=rr, column=col, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        if col == 5:
            c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# Blok Rekap: baris 55 pemisah, heading 56, jawaban 57.
ds.merge_cells("A56:F56")
c = ds["A56"]; c.value = "Rekap — Barang yang Selisih"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[56].height = 22
ds.merge_cells("A57:E57")
c = ds["A57"]; c.value = "Jumlah Barang Selisih"; c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2)
c.alignment = Alignment(vertical="center")
c = ds.cell(row=57, column=6, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.number_format = "#,##0"
ds.row_dimensions[57].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:F{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

selisih_harapan = [
    {"kode": kode, "nama": nama, "stok_sistem": sistem, "stok_fisik": fisik,
     "selisih": fisik - sistem, "status": "Cocok" if fisik == sistem else "Selisih"}
    for kode, nama, sistem, fisik in rows
]
n_selisih = sum(1 for e in selisih_harapan if e["status"] == "Selisih")
n_neg = sum(1 for e in selisih_harapan if e["selisih"] < 0)
n_pos = sum(1 for e in selisih_harapan if e["selisih"] > 0)
print(f"Rows: {len(rows)} barang, baris {first}..{last}; Selisih: {n_selisih} (negatif {n_neg}, positif {n_pos}), Cocok: {len(rows) - n_selisih}")

meta = {
    "format": "xlsx",
    "hadiah_item_eksklusif": "EKS-05 Syal Rajut Kantor",
    "hadiah_koin": 2500,
    "jumlah_barang_selisih": n_selisih,
    "kode_tantangan": "S-15",
    "selisih_harapan": selisih_harapan,
    "sheets": ["Instruksi", "Opname"],
    "skor_minimum": 80,
    "slug": "tantangan-sedang-s-15-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-15",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-15 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
