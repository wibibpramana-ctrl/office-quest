#!/usr/bin/env python3
"""Generator: S-01 — Rekap Penjualan Bulanan per Cabang (Office Quest)"""
import random
import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = Path(__file__).resolve().parent.parent / "contoh-tantangan-sedang-s-01-office-quest.xlsx"

# Forest Cream palette
DARK_GREEN = "2F5233"   # header dark green
DARK_BROWN = "5C4033"
CREAM = "FFF8E7"
CREAM_DARK = "F5EAD6"
GOLD = "C9A227"
LIGHT_GREEN = "DDE8D5"
GREY_TEXT = "5A5A5A"
WHITE = "FFFFFF"

header_fill = PatternFill("solid", fgColor=DARK_GREEN)
header_font = Font(name="Calibri", size=11, bold=True, color=CREAM)
title_font = Font(name="Calibri", size=16, bold=True, color=DARK_GREEN)
subtitle_font = Font(name="Calibri", size=11, bold=True, color=DARK_BROWN)
body_font = Font(name="Calibri", size=11, color="222222")
small_font = Font(name="Calibri", size=10, color=GREY_TEXT)
bold_font = Font(name="Calibri", size=11, bold=True, color="222222")
hint_font = Font(name="Calibri", size=10, italic=True, color="7A6A00")
thin = Side(style="thin", color="B8A88A")
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
rp_fmt = '#,##0'
date_fmt = 'DD/MM/YYYY'

wb = Workbook()
wb.properties.title = "S-01 — Rekap Penjualan Bulanan per Cabang"
wb.properties.creator = "Office Quest"
wb.properties.description = "Contoh template tantangan Sedang S-01: rekap penjualan bulanan per cabang dengan SUMIF."

# ---------------- Sheet 1: Instruksi ----------------
ws = wb.active
ws.title = "Instruksi"
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 1
ws.page_setup.orientation = "portrait"
ws.sheet_properties.pageSetUpPr.paperSize = 9  # A4
ws.print_title_rows = "1:1"

widths_ins = {"A": 22, "B": 95}
for col, w in widths_ins.items():
    ws.column_dimensions[col].width = w

# Title block
ws.merge_cells("A1:B1")
c = ws["A1"]
c.value = "S-01 — Lembur Besar: Rekap Penjualan Bulanan per Cabang"
c.font = title_font
c.alignment = Alignment(wrap_text=True, vertical="center")
ws.row_dimensions[1].height = 28

ws.merge_cells("A2:B2")
c = ws["A2"]
c.value = "Tantangan Sedang  •  Pemberi: Pak Bima  •  Jenis: Lembur / Rekap & Laporan  •  Hadiah: 2.500 koin  •  Syarat lulus: Skor ≥ 70"
c.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
c.fill = PatternFill("solid", fgColor=DARK_BROWN)
c.alignment = Alignment(wrap_text=True, vertical="center")
ws.row_dimensions[2].height = 22

rows = [
    ("Cerita", "Akhir bulan. Penjualan tiga cabang — Jakarta, Bandung, dan Surabaya — masih tercampur dalam satu tabel panjang di sheet 'Data Penjualan', dan Pak Bima butuh rekap per cabang malam ini juga."),
    ("Tujuan", "Hitung total penjualan untuk masing-masing cabang dengan rumus SUMIF, lalu lengkapi total keseluruhan sebagai cek silang. Jumlah ketiga cabang harus sama dengan total keseluruhan."),
    ("", ""),
    ("Langkah 1", "Buka sheet 'Data Penjualan'. Perhatikan strukturnya: 120 baris transaksi bulan November 2026 dengan kolom Tanggal, Cabang, Produk, Harga Satuan, Jumlah, dan Total. Kolom Total sudah terisi rumus Jumlah × Harga Satuan — jangan diubah."),
    ("Langkah 2", "Pindah ke sheet 'Rekap'. Di sana sudah ada tabel berisi tiga cabang: Jakarta, Bandung, dan Surabaya. Kolom 'Total Penjualan' masih kosong — itu yang harus kamu isi."),
    ("Langkah 3", "Isi Total Penjualan tiap cabang dengan SUMIF. Pola rumusnya:  =SUMIF(rentang_cabang_di_Data; \"Nama Cabang\"; rentang_Total_di_Data).  Rentang Cabang adalah kolom Cabang di sheet 'Data Penjualan', dan rentang Total adalah kolom Total di sheet yang sama. Tulis satu rumus untuk tiap cabang (ganti nama cabangnya saja)."),
    ("Langkah 4", "Isi baris 'Total Keseluruhan' di sheet 'Rekap' dengan menjumlahkan ketiga total cabang di atasnya (pakai SUM). Ini angka cek silang kamu."),
    ("Langkah 5", "Isi baris 'Selisih Cek (harus 0)': Total Keseluruhan di Rekap dikurangi total keseluruhan di sheet 'Data Penjualan' (baris TOTAL di bawah data). Hasilnya HARUS 0. Kalau belum 0, berarti ada cabang yang terlewat atau rentang SUMIF-mu belum tepat — periksa lagi sebelum mengumpulkan."),
    ("", ""),
    ("Yang dinilai", "Ketiga total per cabang di sheet 'Rekap' (harus berupa rumus SUMIF, bukan angka ketik manual), Total Keseluruhan, dan Selisih Cek = 0."),
    ("Hadiah", "2.500 koin bila skor pemeriksaan ≥ 70. Tantangan tidak memberi XP — XP hanya dari tugas harian."),
    ("Catatan", "Jangan mengubah, mengurutkan ulang, menambah, atau menghapus baris di sheet 'Data Penjualan'. Kerjakan hanya di sheet 'Rekap', pada sel-sel yang kosong."),
]

r = 4
for label, text in rows:
    if label == "" and text == "":
        ws.row_dimensions[r].height = 8
        r += 1
        continue
    a = ws.cell(row=r, column=1, value=label)
    a.font = subtitle_font
    a.alignment = Alignment(wrap_text=True, vertical="top")
    b = ws.cell(row=r, column=2, value=text)
    b.font = body_font
    b.alignment = Alignment(wrap_text=True, vertical="top")
    # estimate height by length
    ws.row_dimensions[r].height = 30 if len(text) < 160 else (45 if len(text) < 280 else 60)
    r += 1

ws.sheet_properties.pageSetUpPr.fitToPage = True

# ---------------- Sheet 2: Data Penjualan ----------------
ws2 = wb.create_sheet("Data Penjualan")
headers = ["Tanggal", "Cabang", "Produk", "Harga Satuan", "Jumlah", "Total"]
widths2 = [14, 16, 18, 16, 10, 18]
for i, w in enumerate(widths2, start=1):
    ws2.column_dimensions[get_column_letter(i)].width = w

for col, h in enumerate(headers, start=1):
    c = ws2.cell(row=1, column=col, value=h)
    c.font = header_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = border_all
ws2.row_dimensions[1].height = 22

# Deterministic data, seed 42
random.seed(42)
branches = ["Jakarta", "Bandung", "Surabaya"]
products = {
    "Kopi": 15000,
    "Permen": 5000,
    "Buku Catatan": 25000,
    "Alat Tulis": 12000,
    "Snack": 8000,
}
product_names = list(products.keys())

records = []
for _ in range(120):
    day = random.randint(1, 30)
    tanggal = datetime.date(2026, 11, day)
    cabang = random.choice(branches)
    produk = random.choice(product_names)
    harga = products[produk]
    jumlah = random.randint(1, 20)
    records.append((tanggal, cabang, produk, harga, jumlah))

# Sort by date for readability (still deterministic)
records.sort(key=lambda x: (x[0], x[1], x[2]))

alt_fill = PatternFill("solid", fgColor=CREAM_DARK)
for idx, (tanggal, cabang, produk, harga, jumlah) in enumerate(records):
    row = idx + 2  # rows 2..121
    # Tanggal
    c = ws2.cell(row=row, column=1, value=tanggal)
    c.number_format = date_fmt
    c.font = body_font
    c.alignment = Alignment(horizontal="center")
    c.border = border_all
    # Cabang
    c = ws2.cell(row=row, column=2, value=cabang)
    c.font = body_font
    c.border = border_all
    # Produk
    c = ws2.cell(row=row, column=3, value=produk)
    c.font = body_font
    c.border = border_all
    # Harga Satuan
    c = ws2.cell(row=row, column=4, value=harga)
    c.number_format = rp_fmt
    c.font = body_font
    c.alignment = Alignment(horizontal="right")
    c.border = border_all
    # Jumlah
    c = ws2.cell(row=row, column=5, value=jumlah)
    c.number_format = '0'
    c.font = body_font
    c.alignment = Alignment(horizontal="center")
    c.border = border_all
    # Total = Jumlah x Harga Satuan (formula)
    c = ws2.cell(row=row, column=6)
    c.value = f"=E{row}*D{row}"
    c.number_format = rp_fmt
    c.font = body_font
    c.alignment = Alignment(horizontal="right")
    c.border = border_all
    if idx % 2 == 1:
        for col in range(1, 7):
            ws2.cell(row=row, column=col).fill = alt_fill

# Total row: row 122 (immediately after 120 data rows 2..121)
total_row = 122
ws2.cell(row=total_row, column=1, value="").border = border_all
ws2.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=5)
label_cell = ws2.cell(row=total_row, column=1, value="TOTAL KESELURUHAN (referensi untuk cek silang)")
label_cell.font = Font(name="Calibri", size=11, bold=True, color=CREAM)
label_cell.fill = PatternFill("solid", fgColor=DARK_BROWN)
label_cell.alignment = Alignment(horizontal="right", vertical="center")
for col in range(2, 6):
    cc = ws2.cell(row=total_row, column=col)
    cc.fill = PatternFill("solid", fgColor=DARK_BROWN)
    cc.border = border_all
ws2.cell(row=total_row, column=1).border = border_all
tc = ws2.cell(row=total_row, column=6)
tc.value = "=SUM(F2:F121)"
tc.number_format = rp_fmt
tc.font = Font(name="Calibri", size=11, bold=True, color=CREAM)
tc.fill = PatternFill("solid", fgColor=DARK_BROWN)
tc.alignment = Alignment(horizontal="right")
tc.border = border_all
ws2.row_dimensions[total_row].height = 22

# Note below total
note_row = total_row + 2
ws2.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=6)
nc = ws2.cell(row=note_row, column=1,
              value="Catatan: Baris TOTAL di atas adalah referensi. Di sheet 'Rekap', Selisih Cek = Total Keseluruhan (Rekap) − TOTAL di sini, dan harus 0.")
nc.font = small_font
nc.alignment = Alignment(wrap_text=True, vertical="top")
ws2.row_dimensions[note_row].height = 28

ws2.freeze_panes = "A2"
ws2.auto_filter.ref = f"A1:F121"
ws2.sheet_properties.pageSetUpPr.fitToPage = True
ws2.page_setup.fitToWidth = 1
ws2.page_setup.fitToHeight = 0
ws2.page_setup.orientation = "portrait"
ws2.page_setup.paperSize = ws2.PAPERSIZE_A4
ws2.print_title_rows = "1:1"

# ---------------- Sheet 3: Rekap ----------------
ws3 = wb.create_sheet("Rekap")
ws3.sheet_properties.pageSetUpPr.fitToPage = True
ws3.page_setup.fitToWidth = 1
ws3.page_setup.fitToHeight = 1
ws3.page_setup.orientation = "portrait"
ws3.page_setup.paperSize = ws3.PAPERSIZE_A4

ws3.column_dimensions["A"].width = 34
ws3.column_dimensions["B"].width = 26
ws3.column_dimensions["C"].width = 52

ws3.merge_cells("A1:C1")
c = ws3["A1"]
c.value = "Rekap Penjualan Bulanan per Cabang — November 2026"
c.font = Font(name="Calibri", size=14, bold=True, color=DARK_GREEN)
c.alignment = Alignment(wrap_text=True, vertical="center")
ws3.row_dimensions[1].height = 26

ws3.merge_cells("A2:C2")
c = ws3["A2"]
c.value = "Isi kolom Total Penjualan dengan rumus SUMIF dari sheet 'Data Penjualan'. Jangan mengetik angka manual."
c.font = hint_font
c.alignment = Alignment(wrap_text=True, vertical="center")
ws3.row_dimensions[2].height = 20

# Header row 4
for col, h in enumerate(["Cabang", "Total Penjualan", "Petunjuk"], start=1):
    c = ws3.cell(row=4, column=col, value=h)
    c.font = header_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = border_all
ws3.row_dimensions[4].height = 22

rekap_branches = ["Jakarta", "Bandung", "Surabaya"]
empty_fill = PatternFill("solid", fgColor="FFF3CD")  # pale yellow = to fill
for i, br in enumerate(rekap_branches):
    row = 5 + i
    a = ws3.cell(row=row, column=1, value=br)
    a.font = body_font
    a.border = border_all
    # B: intentionally EMPTY for player (SUMIF)
    b = ws3.cell(row=row, column=2, value=None)
    b.number_format = rp_fmt
    b.fill = empty_fill
    b.border = border_all
    b.alignment = Alignment(horizontal="right")
    # C: hint
    cc = ws3.cell(row=row, column=3,
                  value="← ISI DENGAN SUMIF: totalkan kolom Total di 'Data Penjualan' untuk cabang ini saja")
    cc.font = hint_font
    cc.alignment = Alignment(wrap_text=True, vertical="center")
    cc.border = border_all
    ws3.row_dimensions[row].height = 28

# Total Keseluruhan row 8
row = 8
a = ws3.cell(row=row, column=1, value="Total Keseluruhan")
a.font = Font(name="Calibri", size=11, bold=True, color=CREAM)
a.fill = PatternFill("solid", fgColor=DARK_BROWN)
a.border = border_all
a.alignment = Alignment(vertical="center")
b = ws3.cell(row=row, column=2, value=None)
b.number_format = rp_fmt
b.fill = empty_fill
b.border = border_all
b.font = bold_font
cc = ws3.cell(row=row, column=3, value="← ISI DENGAN SUM: jumlahkan ketiga total cabang di atas")
cc.font = hint_font
cc.border = border_all
cc.alignment = Alignment(wrap_text=True, vertical="center")
# fill brown for label area cols? keep C as hint cell with border only
ws3.row_dimensions[row].height = 28

# Selisih Cek row 9
row = 9
a = ws3.cell(row=row, column=1, value="Selisih Cek (harus 0)")
a.font = bold_font
a.border = border_all
a.fill = PatternFill("solid", fgColor=LIGHT_GREEN)
a.alignment = Alignment(vertical="center")
b = ws3.cell(row=row, column=2, value=None)
b.number_format = rp_fmt
b.fill = empty_fill
b.border = border_all
b.font = bold_font
cc = ws3.cell(row=row, column=3,
              value="← ISI: Total Keseluruhan di atas − TOTAL KESELURUHAN di sheet 'Data Penjualan'. Hasilnya harus 0.")
cc.font = hint_font
cc.border = border_all
cc.alignment = Alignment(wrap_text=True, vertical="center")
ws3.row_dimensions[row].height = 32

# Legend / footer notes
ws3.merge_cells("A11:C11")
c = ws3.cell(row=11, column=1, value="Keterangan: Sel berwarna kuning pucat = sel yang harus kamu isi. Selisih Cek harus 0 sebelum file dikumpulkan.")
c.font = small_font
c.alignment = Alignment(wrap_text=True, vertical="top")
ws3.row_dimensions[11].height = 28

ws3.merge_cells("A12:C12")
c = ws3.cell(row=12, column=1, value="Contoh pola SUMIF (sesuaikan rentangnya dengan sheet 'Data Penjualan'):  =SUMIF('Data Penjualan'!B:B; \"Jakarta\"; 'Data Penjualan'!F:F)")
c.font = small_font
c.alignment = Alignment(wrap_text=True, vertical="top")
ws3.row_dimensions[12].height = 28

ws3.freeze_panes = "A5"
ws3.print_title_rows = "1:4"

# Set active sheet to Instruksi first
wb.active = wb["Instruksi"]

wb.save(OUT)
print(f"Saved: {OUT}")
print(f"Data rows: 120 (rows 2-121), total row: 122")
