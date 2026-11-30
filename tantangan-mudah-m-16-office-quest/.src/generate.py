#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-16 Office Quest (xlsx).

Tiga sheet: "Instruksi", "Kontak Darurat" (tabel utama, 8 nomor kosong),
dan "Daftar Sumber" (daftar lengkap 15 karyawan + nomor, urutan diacak).
Generator juga menulis meta.json dari data yang sama (satu sumber kebenaran).
"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-16-office-quest.xlsx")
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

# (nama, jabatan, nomor darurat) — urutan tabel utama, baris 5..19.
karyawan = [
    ("Agus Setiawan", "Staff Administrasi", "0812-3456-7890"),
    ("Rina Wijaya", "Staff HR", "0813-9876-5432"),
    ("Budi Hartono", "Staff Gudang", "0852-1234-5678"),
    ("Dewi Anggraini", "Supervisor", "0815-6789-0123"),
    ("Fajar Nugroho", "Staff IT", "0821-2345-6789"),
    ("Maya Kusuma", "Staff Marketing", "0819-8765-4321"),
    ("Eko Prasetyo", "Staff Produksi", "0857-3456-7890"),
    ("Sinta Maharani", "Staff Keuangan", "0812-5678-9012"),
    ("Hendra Saputra", "Manager", "0822-4567-8901"),
    ("Lina Marlina", "Staff Administrasi", "0813-2345-6789"),
    ("Yoga Pratama", "Magang", "0856-7890-1234"),
    ("Putri Ayu Lestari", "Staff HR", "0818-3456-7890"),
    ("Bambang Sutrisno", "Supervisor", "0811-2345-6789"),
    ("Rizal Ramadhan", "Staff IT", "0853-6789-0123"),
    ("Ratna Dewi", "Manager", "0821-9876-5432"),
]
# Indeks (0-based) yang nomornya dikosongkan di tabel utama: 8 sel kuning.
KOSONG = {1, 3, 5, 7, 9, 11, 13, 14}
# Urutan Daftar Sumber (indeks ke karyawan) — sengaja berbeda dari tabel utama.
SUMBER = [7, 12, 1, 10, 14, 4, 9, 0, 13, 3, 8, 11, 6, 5, 2]

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-16 Office Quest"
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
c = ws["A1"]; c.value = "M-16 — Lengkapi Tabel Kontak Darurat"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-16"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Rapikan Data"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Pertama kali pemain bekerja dengan dua sheet."),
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
c = ws.cell(row=r, column=1, value="Tabel kontak darurat karyawan banyak nomor teleponnya yang kosong. Bu Olla sudah menyiapkan daftar sumbernya di sheet kedua \u2014 tinggal disalin berdasarkan nama.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cKontak Darurat\u201d. Di sana ada 15 karyawan (Nama dan Jabatan); 8 nomor teleponnya masih kosong (sel kuning), 7 sudah terisi.",
    "2.  Buka sheet \u201cDaftar Sumber\u201d. Di sana ada daftar lengkap ke-15 karyawan beserta nomor telepon daruratnya \u2014 tapi urutannya berbeda dari tabel utama.",
    "3.  Untuk tiap sel kuning di Kontak Darurat, cari nama yang sama di Daftar Sumber, lalu salin nomornya \u2014 boleh diketik manual, boleh juga dengan rumus. Jangan mengubah nomor yang sudah terisi.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah nomor telepon di 8 sel yang tadinya kosong \u2014 tiap nomor harus sama persis dengan nomor karyawan itu di Daftar Sumber, termasuk angka 0 di depan. Satu nomor salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Kontak Darurat ----------
ds = wb.create_sheet("Kontak Darurat")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [34, 24, 22]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:C1")
c = ds["A1"]; c.value = "Kontak Darurat — Karyawan Kantor"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:C2")
c = ds["A2"]; c.value = "M-16  •  Lengkapi Tabel Kontak Darurat  •  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:C3")
c = ds["A3"]; c.value = "Isi sel kuning (Nomor Darurat yang kosong) dengan menyalin nomor dari sheet \u201cDaftar Sumber\u201d berdasarkan nama. Jangan ubah nomor yang sudah terisi."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Jabatan", "Nomor Darurat"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(karyawan)
for idx, (nama, jabatan, nomor) in enumerate(karyawan, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate((nama, jabatan), 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center")
    # Kolom Nomor Darurat: terisi, atau kosong + kuning bila masuk KOSONG.
    c = ds.cell(row=rr, column=3)
    c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    if (idx - 1) in KOSONG:
        c.value = None
        c.fill = PatternFill("solid", fgColor=YELLOW)
    else:
        c.value = nomor
        c.number_format = "@"
        c.font = body_font
        c.fill = fill
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:C{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Daftar Sumber ----------
sb = wb.create_sheet("Daftar Sumber")
sb.sheet_properties.pageSetUpPr.fitToPage = True
sb.page_setup.orientation = "portrait"; sb.page_setup.paperSize = sb.PAPERSIZE_A4
sb.page_setup.fitToWidth = 1; sb.page_setup.fitToHeight = 1
sb.print_title_rows = "1:4"
for i, w in enumerate([34, 22], 1):
    sb.column_dimensions[get_column_letter(i)].width = w

sb.merge_cells("A1:B1")
c = sb["A1"]; c.value = "Daftar Sumber — Nomor Telepon Darurat"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
sb.row_dimensions[1].height = 30
sb.merge_cells("A2:B2")
c = sb["A2"]; c.value = "M-16  •  Daftar lengkap 15 karyawan  •  Sumber: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
sb.row_dimensions[2].height = 18
sb.merge_cells("A3:B3")
c = sb["A3"]; c.value = "Daftar ini lengkap dan benar. Urutannya sengaja berbeda dari tabel utama \u2014 cocokkan berdasarkan nama, bukan posisi baris."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
sb.row_dimensions[3].height = 16

for i, h in enumerate(["Nama", "Nomor Darurat"], 1):
    c = sb.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
sb.row_dimensions[4].height = 22

for idx, kidx in enumerate(SUMBER, 1):
    rr = 4 + idx
    nama, _, nomor = karyawan[kidx]
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = sb.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = sb.cell(row=rr, column=2, value=nomor); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "@"; c.alignment = Alignment(vertical="center", horizontal="center")
    sb.row_dimensions[rr].height = 16

sb.freeze_panes = "A5"
sb.auto_filter.ref = f"A4:B{4 + len(karyawan)}"
sb.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 500,
    "kode_tantangan": "M-16",
    "nomor_harapan": [
        {"jabatan": jabatan, "nama": nama, "nomor": nomor}
        for nama, jabatan, nomor in karyawan
    ],
    "sheets": ["Instruksi", "Kontak Darurat", "Daftar Sumber"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-16-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-16",
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-16 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(karyawan)} karyawan, baris {first}..{last}; nomor kosong: {len(KOSONG)} ({sorted(KOSONG)}), terisi: {len(karyawan) - len(KOSONG)}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
