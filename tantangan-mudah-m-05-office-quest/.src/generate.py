#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-05 Office Quest (xlsx)."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "tantangan-mudah-m-05-office-quest.xlsx")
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
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-05 Office Quest"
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
c = ws["A1"]; c.value = "M-05 — Daftar Harga Toko yang Rapi"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-05"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Miko"),
    ("Jenis", "Rapikan Data"),
    ("Hadiah", "500 koin + EKS-01 Lencana Langkah Pertama  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Pekerjaan format dan urutan; tanpa hitungan berat."),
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
c = ws.cell(row=r, column=1, value="Daftar harga untuk ditempel di Toko masih berantakan format angkanya — ada yang pakai titik, ada yang tidak. Miko minta daftarnya dirapikan supaya pelanggan mudah membacanya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cDaftar Harga\u201d. Di sana ada 15 barang dengan harga yang formatnya berantakan: sebagian tertulis sebagai teks bertitik (mis. \u201c15.000\u201d), sebagian sebagai angka biasa (mis. 15000).",
    "2.  Perbaiki dulu kolom Harga supaya semuanya menjadi ANGKA: sel teks diubah menjadi angka (ketik ulang tanpa titik, atau pakai rumus =VALUE(...) lalu salin nilainya). Harga yang sudah angka tidak perlu diubah.",
    "3.  Sesudah semua harga menjadi angka, urutkan tabel dari harga termurah ke termahal (pakai Sort berdasarkan kolom Harga). Pastikan nama barang tetap menempel pada harganya yang benar.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin + EKS-01 Lencana Langkah Pertama diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Harga \u2014 tiap baris harus berupa angka (bukan teks) dan urutan termurah ke termahal harus benar, dengan nama barang yang menempel pada harganya. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Daftar Harga ----------
ds = wb.create_sheet("Daftar Harga")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [34, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:B1")
c = ds["A1"]; c.value = "Daftar Harga — Toko"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:B2")
c = ds["A2"]; c.value = "M-05  •  Daftar Harga Toko yang Rapi  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:B3")
c = ds["A3"]; c.value = "Perbaiki kolom Harga supaya semuanya menjadi ANGKA, lalu urutkan tabel dari harga termurah ke termahal. Nama barang harus tetap menempel pada harganya."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Barang", "Harga"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# Harga berantakan dengan sengaja: sebagian TEKS bertitik ("15.000"),
# sebagian ANGKA biasa (15000). Semua 15 harga bernilai berbeda.
# Urutan baris acak (bukan termurah ke termahal).
rows = [
    ("Kopi Bubuk 250 g", "35.000"),
    ("Pensil 2B", "2.500"),
    ("Susu Kotak", 25000),
    ("Teh Melati", 3000),
    ("Cokelat Batang", 20000),
    ("Permen Kopi", 1000),
    ("Sabun Cuci", "22.500"),
    ("Biskuit Cokelat", 5000),
    ("Pulpen Gel", "12.500"),
    ("Gula 1 kg", 15000),
    ("Penghapus", "4.500"),
    ("Teh Botol", "17.500"),
    ("Kopi Sachet", "7.500"),
    ("Buku Tulis", 10000),
    ("Penggaris 30 cm", "6.500"),
]
first, last = 5, 4 + len(rows)
for idx, (barang, harga) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=barang); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    c = ds.cell(row=rr, column=2, value=harga); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="right")
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:B{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

def nilai(h):
    return int(str(h).replace(".", "")) if isinstance(h, str) else h

harapan = sorted(((b, nilai(h)) for b, h in rows), key=lambda x: x[1])
print(f"Rows: {len(rows)} barang, baris {first}..{last}; teks: {sum(1 for _, h in rows if isinstance(h, str))}, angka: {sum(1 for _, h in rows if isinstance(h, int))}")
print("Harapan termurah ke termahal:", harapan)
wb.save(OUT)
print("Saved:", OUT)
