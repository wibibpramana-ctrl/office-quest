#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-03 Office Quest (xlsx).

Tiga sheet: "Instruksi", "Nota Pembelian" (40 baris nota, kolom Harga Satuan
dan Total kosong + kuning), dan "Daftar Induk" (20 barang BRG-01..BRG-20).
Generator juga menulis meta.json dari data yang sama (satu sumber kebenaran).
"""
import json
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-03-office-quest.xlsx")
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
money_fmt = "#,##0"

# (kode, nama, harga satuan) — Daftar Induk, BRG-01..BRG-20 berurutan.
# Harga kelipatan 500, rentang 2.500–50.000.
induk = [
    ("BRG-01", "Kopi Tubruk 250 g", 12500),
    ("BRG-02", "Gula Pasir 1 kg", 17500),
    ("BRG-03", "Teh Melati 100 g", 9000),
    ("BRG-04", "Biskuit Cokelat 200 g", 15000),
    ("BRG-05", "Permen Mint 1 pak", 5000),
    ("BRG-06", "Air Mineral 600 ml", 4000),
    ("BRG-07", "Kopi Susu Sachet", 2500),
    ("BRG-08", "Mie Instan 1 dus", 48000),
    ("BRG-09", "Sabun Cuci Piring 800 ml", 22000),
    ("BRG-10", "Tisu Wajah 250 lembar", 18500),
    ("BRG-11", "Susu UHT 1 liter", 19000),
    ("BRG-12", "Roti Tawar 1 bungkus", 16000),
    ("BRG-13", "Telur Ayam 1 kg", 28000),
    ("BRG-14", "Minyak Goreng 2 liter", 42000),
    ("BRG-15", "Beras 5 kg", 50000),
    ("BRG-16", "Kecap Manis 620 ml", 24500),
    ("BRG-17", "Saus Sambal 340 ml", 13500),
    ("BRG-18", "Cokelat Batang 100 g", 21000),
    ("BRG-19", "Kerupuk Singkong 250 g", 7500),
    ("BRG-20", "Sarden Kaleng 155 g", 11000),
]
harga = {kode: h for kode, _, h in induk}

# Nota: tiap kode muncul tepat 2x (40 baris), urutan diacak (Random(11));
# Jumlah 1–20 (Random(23)).
kode_nota = [kode for kode, _, _ in induk] * 2
random.Random(11).shuffle(kode_nota)
jumlah_nota = [random.Random(23).randint(1, 20) for _ in range(40)]
assert len(kode_nota) == 40 and len(jumlah_nota) == 40

wb = Workbook()
wb.properties.title = "Tantangan Sedang S-03 Office Quest"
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
c = ws["A1"]; c.value = "S-03 — Ambil Harga dari Daftar Induk"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-03"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Miko"),
    ("Jenis", "Stok & Inventaris / Rumus & Logika"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "VLOOKUP pertama di katalog; kode barang sengaja tidak berurutan."),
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
c = ws.cell(row=r, column=1, value="Nota pembelian Toko hanya berisi kode barang dan jumlah. Harganya ada di daftar induk di sheet lain — Miko minta harga satuan dan total per baris diisi supaya nota bisa ditagih.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cNota Pembelian\u201d. Di sana ada 40 baris nota (No, Kode Barang, Jumlah); kolom Harga Satuan dan Total masih kosong (sel kuning).",
    "2.  Isi kolom Harga Satuan dengan VLOOKUP dari sheet \u201cDaftar Induk\u201d berdasarkan Kode Barang — contoh untuk baris pertama: =VLOOKUP(B5,'Daftar Induk'!$A$5:$C$24,3,FALSE). Pakai FALSE supaya cocok persis. Kode di Nota sengaja tidak berurutan, jadi jangan menebak harga dari urutan — pakai VLOOKUP.",
    "3.  Isi kolom Total dengan Jumlah \u00d7 Harga Satuan — contoh untuk baris pertama: =C5*D5.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah Harga Satuan (harus sama dengan harga barang itu di Daftar Induk) dan Total (Jumlah \u00d7 Harga Satuan) di ke-40 baris. Satu harga salah atau satu total salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Nota Pembelian ----------
nt = wb.create_sheet("Nota Pembelian")
nt.sheet_properties.pageSetUpPr.fitToPage = True
nt.page_setup.orientation = "portrait"; nt.page_setup.paperSize = nt.PAPERSIZE_A4
nt.page_setup.fitToWidth = 1; nt.page_setup.fitToHeight = 1
nt.print_title_rows = "1:4"
widths = [8, 16, 12, 20, 20]
for i, w in enumerate(widths, 1):
    nt.column_dimensions[get_column_letter(i)].width = w

nt.merge_cells("A1:E1")
c = nt["A1"]; c.value = "Nota Pembelian — Toko Kelontong"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
nt.row_dimensions[1].height = 30
nt.merge_cells("A2:E2")
c = nt["A2"]; c.value = "S-03  •  Ambil Harga dari Daftar Induk  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
nt.row_dimensions[2].height = 18
nt.merge_cells("A3:E3")
c = nt["A3"]; c.value = "Isi sel kuning: Harga Satuan dengan VLOOKUP dari sheet \u201cDaftar Induk\u201d, Total dengan Jumlah \u00d7 Harga Satuan."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
nt.row_dimensions[3].height = 16

headers = ["No", "Kode Barang", "Jumlah", "Harga Satuan (Rp)", "Total (Rp)"]
for i, h in enumerate(headers, 1):
    c = nt.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
nt.row_dimensions[4].height = 22

first, last = 5, 4 + len(kode_nota)
for idx, (kode, jml) in enumerate(zip(kode_nota, jumlah_nota), 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = nt.cell(row=rr, column=1, value=idx); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = nt.cell(row=rr, column=2, value=kode); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = nt.cell(row=rr, column=3, value=jml); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    # Kolom jawaban: kosong + kuning, format angka ribuan.
    for col in (4, 5):
        c = nt.cell(row=rr, column=col)
        c.value = None
        c.fill = PatternFill("solid", fgColor=YELLOW)
        c.border = border
        c.number_format = money_fmt
        c.alignment = Alignment(vertical="center", horizontal="right")
    nt.row_dimensions[rr].height = 16

nt.freeze_panes = "A5"
nt.auto_filter.ref = f"A4:E{last}"
nt.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Daftar Induk ----------
di = wb.create_sheet("Daftar Induk")
di.sheet_properties.pageSetUpPr.fitToPage = True
di.page_setup.orientation = "portrait"; di.page_setup.paperSize = di.PAPERSIZE_A4
di.page_setup.fitToWidth = 1; di.page_setup.fitToHeight = 1
di.print_title_rows = "1:4"
for i, w in enumerate([16, 34, 20], 1):
    di.column_dimensions[get_column_letter(i)].width = w

di.merge_cells("A1:C1")
c = di["A1"]; c.value = "Daftar Induk — Harga Barang Toko"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
di.row_dimensions[1].height = 30
di.merge_cells("A2:C2")
c = di["A2"]; c.value = "S-03  •  Daftar lengkap 20 barang  •  Sumber: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
di.row_dimensions[2].height = 18
di.merge_cells("A3:C3")
c = di["A3"]; c.value = "Daftar ini lengkap dan benar. Ambil harga dari sini dengan VLOOKUP berdasarkan Kode Barang."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
di.row_dimensions[3].height = 16

for i, h in enumerate(["Kode Barang", "Nama Barang", "Harga Satuan (Rp)"], 1):
    c = di.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
di.row_dimensions[4].height = 22

for idx, (kode, nama, hrg) in enumerate(induk, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = di.cell(row=rr, column=1, value=kode); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = di.cell(row=rr, column=2, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = di.cell(row=rr, column=3, value=hrg); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt
    c.alignment = Alignment(vertical="center", horizontal="right")
    di.row_dimensions[rr].height = 16

di.freeze_panes = "A5"
di.auto_filter.ref = f"A4:C{4 + len(induk)}"
di.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "baris_harapan": [
        {
            "no": idx,
            "kode_barang": kode,
            "jumlah": jml,
            "harga_satuan": harga[kode],
            "total": jml * harga[kode],
        }
        for idx, (kode, jml) in enumerate(zip(kode_nota, jumlah_nota), 1)
    ],
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-03",
    "sheets": ["Instruksi", "Nota Pembelian", "Daftar Induk"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-03-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-03",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-03 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(kode_nota)} baris nota, baris {first}..{last}; induk {len(induk)} barang")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
