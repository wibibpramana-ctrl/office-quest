#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-13 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-13-office-quest.xlsx")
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
wb.properties.title = "Tantangan Mudah M-13 Office Quest"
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
c = ws["A1"]; c.value = "M-13 — Tandai Stok yang Menipis"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-13"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Dito"),
    ("Jenis", "Stok & Inventaris"),
    ("Hadiah", "500 koin + EKS-02 Lencana Inventaris Rapi  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Pengenalan rumus IF pertama di katalog."),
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
c = ws.cell(row=r, column=1, value="Alat tulis di gudang sering habis tanpa ada yang sadar. Dito minta stok yang sudah menipis ditandai supaya bisa dipesan lagi sebelum kehabisan.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cData Stok\u201d. Di sana ada 20 barang alat tulis kantor dengan jumlah Stoknya.",
    "2.  Di kolom \u201cStatus\u201d (sel kuning), isi tiap baris dengan rumus IF dari kolom Stok \u2014 contoh untuk baris 5: =IF(B5<10,\"Pesan lagi\",\"Aman\"). Boleh juga mengetik hasil \u201cPesan lagi\u201d atau \u201cAman\u201d langsung; salin rumusnya ke baris-baris lain bila memakai rumus.",
    "3.  Perhatikan batasnya: stok di bawah 10 berarti \u201cPesan lagi\u201d; stok 10 atau lebih berarti \u201cAman\u201d \u2014 jadi barang dengan stok tepat 10 masih \u201cAman\u201d.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin + EKS-02 Lencana Inventaris Rapi diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Status \u2014 tiap baris harus \u201cPesan lagi\u201d bila Stok di bawah 10 dan \u201cAman\u201d bila Stok 10 atau lebih. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Stok ----------
ds = wb.create_sheet("Data Stok")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [34, 14, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:C1")
c = ds["A1"]; c.value = "Data Stok — Alat Tulis Kantor"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:C2")
c = ds["A2"]; c.value = "M-13  •  Tandai Stok yang Menipis  •  Pemberi: Dito"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:C3")
c = ds["A3"]; c.value = "Isi kolom \u201cStatus\u201d (kuning) dengan rumus IF dari kolom Stok: stok di bawah 10 \u2192 \u201cPesan lagi\u201d, stok 10 ke atas \u2192 \u201cAman\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Barang", "Stok", "Status"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# Status harapan: "Pesan lagi" bila stok < 10, selain itu "Aman".
# Komposisi: satu stok 0 (habis), satu stok tepat 10 (batas, masih "Aman"),
# empat lagi di bawah 10, sisanya di atas 10.
rows = [
    ("Pensil 2B", 45),
    ("Pulpen Gel Biru", 32),
    ("Penghapus Putih", 8),
    ("Penggaris 30 cm", 15),
    ("Buku Tulis A5", 0),
    ("Spidol Papan Tulis", 12),
    ("Kertas HVS A4 (1 rim)", 22),
    ("Stapler Kecil", 5),
    ("Isi Stapler No. 10", 18),
    ("Klip Kertas", 10),
    ("Map Plastik", 27),
    ("Lakban Bening", 3),
    ("Gunting Kecil", 14),
    ("Lem Stik", 9),
    ("Post-it Kuning", 41),
    ("Amplop Cokelat", 25),
    ("Tinta Printer Hitam", 7),
    ("Binder Clip Sedang", 19),
    ("Kalkulator Saku", 11),
    ("Sticky Note Warna", 30),
]
first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate(row, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        if col == 2:
            c.number_format = "#,##0"
    # Kolom Status: kosong, kuning — diisi pemain (rumus IF dari kolom Stok).
    c = ds.cell(row=rr, column=3, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:C{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

status_harapan = [
    {"barang": nama, "stok": stok, "status": "Pesan lagi" if stok < 10 else "Aman"}
    for nama, stok in rows
]
n_pesan = sum(1 for e in status_harapan if e["status"] == "Pesan lagi")
n_aman = len(status_harapan) - n_pesan
print(f"Rows: {len(rows)} barang, baris {first}..{last}; Pesan lagi: {n_pesan}, Aman: {n_aman}")

meta = {
    "format": "xlsx",
    "hadiah_item_eksklusif": "EKS-02 Lencana Inventaris Rapi",
    "hadiah_koin": 500,
    "kode_tantangan": "M-13",
    "sheets": ["Instruksi", "Data Stok"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-13-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-13",
    "status_harapan": status_harapan,
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-13 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
