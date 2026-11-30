#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-11 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-11-office-quest.xlsx")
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
wb.properties.title = "Tantangan Mudah M-11 Office Quest"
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
c = ws["A1"]; c.value = "M-11 — Daftar Tamu dengan Huruf yang Benar"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-11"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Rina"),
    ("Jenis", "Rapikan Data"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Pengenalan rumus teks pertama di katalog."),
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
c = ws.cell(row=r, column=1, value="Buku tamu diketik terburu-buru — ada nama yang semua huruf kecil, ada yang huruf besar semua.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cBuku Tamu\u201d. Di sana ada 20 nama tamu \u2014 setengah tertulis semua huruf kecil, setengah semua HURUF BESAR \u2014 plus kolom Perusahaan yang sudah benar.",
    "2.  Di kolom \u201cNama Rapi\u201d (sel kuning), isi tiap baris dengan rumus PROPER dari nama di kolom Nama \u2014 contoh untuk baris 5: =PROPER(A5). Salin rumusnya ke baris-baris lain.",
    "3.  Periksa hasilnya: tiap kata harus berhuruf kapital di awal, sisanya huruf kecil \u2014 contoh: \u201cagus setiawan\u201d menjadi \u201cAgus Setiawan\u201d.",
    "4.  JANGAN mengubah kolom Perusahaan sama sekali \u2014 kolom itu sudah benar dan tidak boleh berubah.",
    "5.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Nama Rapi \u2014 tiap baris harus sama dengan nama yang dirapikan PROPER (huruf kapital di awal tiap kata, sisanya huruf kecil); kolom Perusahaan tidak boleh berubah. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Buku Tamu ----------
# 10 nama semua huruf kecil + 10 nama semua HURUF BESAR, urutan baris diacak.
# Nama rapi harapan: " ".join(kata.capitalize()) — sama dengan PROPER Excel
# untuk nama yang hanya berisi huruf dan spasi (tanpa apostrof/tanda hubung).
rows = [
    ("RINA WIJAYA", "PT Cahaya Timur"),
    ("agus setiawan", "PT Maju Bersama"),
    ("HENDRA SAPUTRA", "CV Berkah Jaya"),
    ("putri ayu lestari", "PT Nusantara Food"),
    ("EKO PRASETYO", "Toko Kelontong Jaya"),
    ("siti rahmawati", "CV Sinar Abadi"),
    ("BAMBANG SUTRISNO", "PT Digital Kreasi"),
    ("maya kusuma", "Koperasi Sejahtera"),
    ("FAJAR NUGROHO", "PT Samudra Biru"),
    ("citra lestari", "Toko Buku Pelita"),
    ("SLAMET RIYADI", "PT Griya Asri"),
    ("ratna dewi", "CV Purnama Indah"),
    ("JOKO SUSILO", "PT Langit Ceria"),
    ("dian puspita", "CV Tunas Harapan"),
    ("LUKMAN HAKIM", "PT Bintang Timur"),
    ("anisa rahmawati", "Toko Elektronik Sinar"),
    ("DEWI ANGGRAINI", "PT Padi Makmur"),
    ("hana wijayanti", "CV Citra Mandiri"),
    ("ANDI PRATAMA", "PT Air Bersih"),
    ("budi santoso", "Warung Kopi Senja"),
]

def nama_rapi(nama):
    return " ".join(kata.capitalize() for kata in nama.lower().split(" "))

harapan = [
    {"nama": nama, "nama_rapi": nama_rapi(nama), "perusahaan": perusahaan}
    for nama, perusahaan in rows
]

ds = wb.create_sheet("Buku Tamu")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [26, 30, 26]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:C1")
c = ds["A1"]; c.value = "Buku Tamu — Daftar Nama Tamu"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:C2")
c = ds["A2"]; c.value = "M-11  •  Daftar Tamu dengan Huruf yang Benar  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:C3")
c = ds["A3"]; c.value = "Isi kolom \u201cNama Rapi\u201d (kuning) dengan rumus PROPER dari nama di kolom Nama. Jangan ubah kolom Perusahaan."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Perusahaan", "Nama Rapi"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(rows)
for idx, (nama, perusahaan) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    c = ds.cell(row=rr, column=2, value=perusahaan); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    # Kolom Nama Rapi: kosong, kuning — diisi pemain dengan rumus PROPER.
    c = ds.cell(row=rr, column=3, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:C{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 500,
    "kode_tantangan": "M-11",
    "nama_rapi_harapan": harapan,
    "sheets": ["Instruksi", "Buku Tamu"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-11-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-11",
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-11 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

n_kecil = sum(1 for nama, _ in rows if nama == nama.lower())
n_besar = sum(1 for nama, _ in rows if nama == nama.upper())
print(f"Rows: {len(rows)} tamu, baris {first}..{last}; huruf kecil: {n_kecil}, HURUF BESAR: {n_besar}")
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
