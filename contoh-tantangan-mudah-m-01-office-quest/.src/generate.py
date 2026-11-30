#!/usr/bin/env python3
"""Generator: Contoh Tantangan Mudah M-01 Office Quest (xlsx)."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "contoh-tantangan-mudah-m-01-office-quest.xlsx")
OUT = os.path.abspath(OUT)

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
money = '#,##0'
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

wb = Workbook()
wb.properties.title = "Contoh Tantangan Mudah M-01 Office Quest"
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
c = ws["A1"]; c.value = "M-01 — Lembur Pertama: Rekap Penjualan Hari Ini"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Contoh Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT — untuk dicek Wibi, belum final"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-01"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Lembur / Rekap & Laporan"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Paling ringan di katalog; cocok sebagai tantangan pertama."),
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
c = ws.cell(row=r, column=1, value="Pak Bima butuh total penjualan hari ini sebelum ia pulang, dan kamu yang masih di kantor diminta merekapnya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cData Penjualan\u201d. Di sana ada daftar penjualan satu hari (20 baris transaksi).",
    "2.  Kolom \u201cTotal (Rp)\u201d per baris sudah terisi rumus Jumlah \u00d7 Harga Satuan — tidak perlu diubah.",
    "3.  Di kotak Rekap di bawah tabel, isi sel kuning \u201cTotal Penjualan Hari Ini (Rp)\u201d dengan rumus SUM yang menjumlahkan seluruh kolom Total, contohnya:  =SUM(F5:F24)",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan contoh: di file contoh ini sel rekap kuning sudah diisi rumus SUM, supaya Wibi bisa langsung melihat bentuk jawaban yang benar. Pada file tantangan untuk pemain, sel kuning itu dikosongkan dan pemainlah yang mengisinya.")
c.font = small_font; c.alignment = wrap
# legend
r += 3
ws.cell(row=r, column=1, value="").fill = PatternFill("solid", fgColor=YELLOW)
ws.cell(row=r, column=1).border = border
ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
c = ws.cell(row=r, column=2, value="Sel kuning = sel jawaban / rekap yang diisi pemain."); c.font = body_font

# ---------- Sheet 2: Data Penjualan ----------
ds = wb.create_sheet("Data Penjualan")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [6, 12, 34, 12, 20, 20]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:F1")
c = ds["A1"]; c.value = "Data Penjualan — Hari Ini"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:F2")
c = ds["A2"]; c.value = "M-01  •  Lembur Pertama: Rekap Penjualan Hari Ini  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:F3")
c = ds["A3"]; c.value = "Isi hanya sel kuning di kotak Rekap di bawah tabel. Jangan mengubah data transaksi."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No", "Waktu", "Nama Barang", "Jumlah", "Harga Satuan (Rp)", "Total (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

rows = [
    ("08:05", "Kopi bubuk 250 gram", 2, 28000),
    ("08:16", "Permen mint (pak)", 4, 10000),
    ("08:41", "Buku catatan A5", 3, 18000),
    ("09:03", "Pulpen gel hitam", 6, 7500),
    ("09:27", "Air mineral 600 ml", 8, 5000),
    ("09:48", "Roti isi cokelat", 5, 12000),
    ("10:12", "Kopi siap minum (botol)", 4, 15000),
    ("10:35", "Snack kacang 100 gram", 3, 13500),
    ("11:02", "Buku catatan A5", 2, 18000),
    ("11:20", "Tisu saku", 7, 6000),
    ("12:15", "Nasi kotak ayam", 4, 25000),
    ("12:40", "Air mineral 600 ml", 6, 5000),
    ("13:08", "Permen mint (pak)", 3, 10000),
    ("13:31", "Kopi siap minum (botol)", 5, 15000),
    ("14:05", "Pulpen gel hitam", 4, 7500),
    ("14:26", "Baterai AA (isi 2)", 2, 22000),
    ("15:10", "Roti isi cokelat", 6, 12000),
    ("15:44", "Snack kacang 100 gram", 4, 13500),
    ("16:15", "Kopi bubuk 250 gram", 1, 28000),
    ("16:50", "Air mineral 600 ml", 5, 5000),
]
first, last = 5, 4 + len(rows)
for idx, (waktu, nama, qty, harga) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    vals = [idx, waktu, nama, qty, harga, f"=D{rr}*E{rr}"]
    for col, v in enumerate(vals, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = center if col in (1, 2, 4) else Alignment(vertical="center")
        if col in (5, 6):
            c.number_format = money; c.alignment = Alignment(horizontal="right", vertical="center")
    ds.row_dimensions[rr].height = 16

# Rekap box
rr = last + 2
ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
c = ds.cell(row=rr, column=1, value="REKAP — diisi pemain"); c.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
c.fill = PatternFill("solid", fgColor=GOLD); c.alignment = Alignment(vertical="center")
ds.row_dimensions[rr].height = 22
rr += 1
ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
c = ds.cell(row=rr, column=1, value="Total Penjualan Hari Ini (Rp)"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
ds.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=6)
ans = ds.cell(row=rr, column=5, value=f"=SUM(F{first}:F{last})")
ans.font = Font(name="Calibri", size=12, bold=True, color=BLACK); ans.number_format = money
ans.fill = PatternFill("solid", fgColor=YELLOW); ans.border = border
ans.alignment = Alignment(horizontal="right", vertical="center")
ds.row_dimensions[rr].height = 24
answer_row = rr
rr += 1
ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
c = ds.cell(row=rr, column=1, value="Rumus di sel kuning (contoh jawaban):  =SUM(F5:F24)   •   Skor \u2265 70 = lulus   •   Hadiah: 500 koin")
c.font = small_font; c.alignment = Alignment(vertical="center")

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:F{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True
print(f"Answer cell: Data Penjualan!E{answer_row} =SUM(F{first}:F{last})")
wb.save(OUT)
print("Saved:", OUT)
