#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-07 Office Quest (xlsx)."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "tantangan-mudah-m-07-office-quest.xlsx")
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
wb.properties.title = "Tantangan Mudah M-07 Office Quest"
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
c = ws["A1"]; c.value = "M-07 — Total Pengeluaran Kecil per Kategori"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-07"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Keuangan & Anggaran"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Melatih membaca batas kelompok di tabel."),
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
c = ws.cell(row=r, column=1, value="Nota pengeluaran kecil seminggu menumpuk: alat tulis, konsumsi, dan transport. Pak Bima minta total per kelompoknya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cData Pengeluaran\u201d. Di sana ada 25 nota pengeluaran kecil seminggu, sudah dikelompokkan per kategori: Alat Tulis (9 baris), Konsumsi (8 baris), dan Transport (8 baris).",
    "2.  Di blok \u201cRekap\u201d di bawah tabel, tiap kategori punya satu sel \u201cTotal\u201d (kuning). Isi dengan rumus SUM dari baris-baris kelompok itu \u2014 contoh untuk Alat Tulis: =SUM(D5:D13).",
    "3.  Perhatikan batas tiap kelompok: tiap baris sudah berlabel kategorinya, dan ada baris kosong pemisah antar kelompok. Jangan sampai rentang SUM melewati batas kelompok \u2014 total Konsumsi tidak boleh ikut menjumlah baris Alat Tulis.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah tiga sel Total di blok Rekap \u2014 tiap total harus sama dengan jumlah baris kelompoknya; satu total salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Pengeluaran ----------
ds = wb.create_sheet("Data Pengeluaran")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [6, 16, 42, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "Data Pengeluaran — Seminggu"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "M-07  •  Total Pengeluaran Kecil per Kategori  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Jumlahkan tiap kelompok dengan SUM. Tulis totalnya di blok Rekap di bawah (sel kuning)."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No", "Kategori", "Keterangan", "Jumlah (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# 25 baris: Alat Tulis 9, Konsumsi 8, Transport 8.
# Rentang SUM: Alat Tulis D5:D13, Konsumsi D15:D22, Transport D24:D31.
rows = [
    # Alat Tulis (baris 5-13)
    ("Alat Tulis", "Pulpen gel hitam (isi 12)", 24000),
    ("Alat Tulis", "Kertas HVS A4 1 rim", 52000),
    ("Alat Tulis", "Map plastik bening (isi 10)", 18500),
    ("Alat Tulis", "Stabilo 4 warna", 32000),
    ("Alat Tulis", "Amplop cokelat (isi 20)", 15000),
    ("Alat Tulis", "Klip kertas besar (isi 12)", 9500),
    ("Alat Tulis", "Lakban bening 2 inci", 12000),
    ("Alat Tulis", "Buku catatan A5", 21000),
    ("Alat Tulis", "Tinta printer hitam", 85000),
    # Konsumsi (baris 15-22)
    ("Konsumsi", "Kopi sachet (isi 10)", 14500),
    ("Konsumsi", "Gula pasir 1 kg", 17000),
    ("Konsumsi", "Teh celup (isi 25)", 12500),
    ("Konsumsi", "Air mineral 600 ml (isi 12)", 48000),
    ("Konsumsi", "Biskuit kaleng", 38000),
    ("Konsumsi", "Snack rapat (isi 20)", 56000),
    ("Konsumsi", "Susu UHT 1 liter", 19000),
    ("Konsumsi", "Permen mint (isi 5)", 22500),
    # Transport (baris 24-31)
    ("Transport", "Bensin motor", 50000),
    ("Transport", "Parkir harian (5 hari)", 25000),
    ("Transport", "Ojek online antar dokumen", 18000),
    ("Transport", "Tol dalam kota", 32000),
    ("Transport", "Bensin mobil", 120000),
    ("Transport", "Parkir mobil kantor", 15000),
    ("Transport", "Ojek online ambil paket", 22000),
    ("Transport", "Cuci motor", 15000),
]
assert len(rows) == 25, len(rows)

# Baris data 5-13, 15-22, 24-31 (baris 14 dan 23 kosong sebagai pemisah kelompok).
data_rows = list(range(5, 14)) + list(range(15, 23)) + list(range(24, 32))
for no, (kat, ket, jml) in enumerate(rows, 1):
    rr = data_rows[no - 1]
    fill = PatternFill("solid", fgColor=CREAM) if no % 2 == 1 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=no); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=2, value=kat); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    c = ds.cell(row=rr, column=3, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    c = ds.cell(row=rr, column=4, value=jml); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="right")
    c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# Blok Rekap (baris 33 header, 34-36 total).
ds.merge_cells("A33:D33")
c = ds["A33"]; c.value = "Rekap — Total per Kategori"
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[33].height = 20
rekap = [
    (34, "Total Alat Tulis"),
    (35, "Total Konsumsi"),
    (36, "Total Transport"),
]
for rr, label in rekap:
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    c = ds.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
    for col in (2, 3):
        c = ds.cell(row=rr, column=col); c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
    # Sel Total: kosong, kuning — diisi pemain dengan SUM kelompoknya.
    c = ds.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = "A4:D31"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# Total harapan (dihitung dari data, bukan ditulis tangan).
totals = {}
for kat, ket, jml in rows:
    totals[kat] = totals.get(kat, 0) + jml
print(f"Rows: {len(rows)} nota; Alat Tulis {totals['Alat Tulis']}, Konsumsi {totals['Konsumsi']}, Transport {totals['Transport']}")
wb.save(OUT)
print("Saved:", OUT)
