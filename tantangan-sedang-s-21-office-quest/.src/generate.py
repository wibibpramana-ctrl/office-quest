#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-21 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-21-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-21 Office Quest"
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
c = ws["A1"]; c.value = "S-21 — THR Prorata Karyawan Baru"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-21"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Absensi & HR — studi kasus payroll"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Aturan prorata ditulis lengkap di brief tantangan; yang diuji ketelitian hitungnya."),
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
c = ws.cell(row=r, column=1, value="Menjelang hari raya, seorang karyawan yang baru bekerja 4 bulan bertanya kenapa THR-nya tidak penuh. Bu Olla harus menghitung THR semua karyawan sesuai aturan prorata masa kerja — yang sudah bekerja 12 bulan atau lebih mendapat THR penuh 1× gaji, yang di bawah itu mendapat THR prorata.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cTHR\u201d. Di sana ada 20 karyawan dengan Masa Kerja (bulan) dan Gaji Pokok yang sudah terisi.",
    "2.  Di kolom \u201cTHR (Rp)\u201d (sel kuning), isi tiap baris dengan rumus IF \u2014 contoh untuk baris 5: =IF(B5>=12,C5,B5/12*C5). Aturannya: masa kerja 12 bulan atau lebih \u2192 THR = 1\u00d7 Gaji Pokok; masa kerja di bawah 12 bulan \u2192 THR = Masa Kerja \u00f7 12 \u00d7 Gaji Pokok. Perhatikan jebakan batasnya: tepat 12 bulan mendapat THR penuh 1\u00d7 gaji \u2014 karena aturannya \u201c\u2265 12 bulan\u201d.",
    "3.  Di blok \u201cRekap\u201d di bawah tabel, isi \u201cTotal THR yang Harus Disiapkan\u201d dengan jumlah semua THR \u2014 contoh: =SUM(D5:D24).",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.",
]
for i, s in enumerate(steps):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 42 if i == 1 else 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom THR dan Total THR \u2014 THR harus mengikuti aturan prorata (\u2265 12 bulan \u2192 1\u00d7 gaji; < 12 bulan \u2192 masa kerja \u00f7 12 \u00d7 gaji), dan total THR harus sama dengan jumlah semua THR. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: THR ----------
ds = wb.create_sheet("THR")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [24, 18, 20, 20]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "THR — THR Prorata Karyawan Baru"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "S-21  •  THR Prorata Karyawan Baru  •  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Isi kolom \u201cTHR (Rp)\u201d (kuning) dengan rumus IF prorata, lalu isi \u201cTotal THR yang Harus Disiapkan\u201d di blok Rekap. Ingat: tepat 12 bulan mendapat THR penuh."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Masa Kerja (bulan)", "Gaji Pokok (Rp)", "THR (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# 20 karyawan, kelompok bercampur (bukan dikelompokkan).
# Di bawah 12 bulan 10 | 12 bulan atau lebih 10.
# Jebakan batas: tepat 12 bulan (Fajar Ramadhan, THR penuh) tepat 1x.
# Karyawan di bawah 12 bulan memakai Gaji Pokok kelipatan 1.200.000
# supaya THR = masa/12 x gaji selalu bilangan bulat rupiah.
rows = [
    ("Andi Pratama", 4, 3600000),
    ("Fajar Ramadhan", 12, 5500000),
    ("Sinta Maharani", 7, 4800000),
    ("Dewi Lestari", 24, 10000000),
    ("Rizal Ramadhan", 3, 6000000),
    ("Agus Setiawan", 18, 7500000),
    ("Maya Kusuma", 9, 7200000),
    ("Putri Ayu Lestari", 15, 4200000),
    ("Yoga Pratama", 2, 8400000),
    ("Eko Prasetyo", 20, 9000000),
    ("Lina Marlina", 11, 9600000),
    ("Fitri Handayani", 13, 3300000),
    ("Budi Santosa", 6, 4800000),
    ("Hendra Saputra", 22, 6700000),
    ("Ratna Dewi", 5, 6000000),
    ("Citra Lestari", 16, 8100000),
    ("Dedi Kurniawan", 8, 7200000),
    ("Bambang Sutrisno", 19, 3800000),
    ("Anisa Rahmawati", 1, 9600000),
    ("Nadia Putri", 14, 6100000),
]
first, last = 5, 4 + len(rows)
harapan = []
for idx, (nama, masa, gaji) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    c = ds.cell(row=rr, column=2, value=masa); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=3, value=gaji); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    # Kolom THR: kosong, kuning — diisi pemain (IF prorata).
    c = ds.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16
    # Desain: masa kerja bulat 1-24; gaji kelipatan 100.000; gaji karyawan
    # di bawah 12 bulan kelipatan 1.200.000 supaya THR bulat.
    assert isinstance(masa, int) and 1 <= masa <= 24, (nama, masa)
    assert isinstance(gaji, int) and 3000000 <= gaji <= 10000000 and gaji % 100000 == 0, (nama, gaji)
    if masa < 12:
        assert gaji % 1200000 == 0, (nama, gaji)
        thr = masa * gaji // 12
        assert masa * gaji % 12 == 0, (nama, masa, gaji)
    else:
        thr = gaji
    harapan.append({"nama": nama, "masa_kerja_bulan": masa, "gaji_pokok": gaji, "thr": thr})

# Semua THR harus berbeda (supaya tiap jawaban bisa dikenali).
assert len({h["thr"] for h in harapan}) == len(harapan), "THR duplikat!"
# Kedua kelompok harus ada; tepat satu karyawan masa kerja 12 bulan.
assert any(h["masa_kerja_bulan"] < 12 for h in harapan)
assert any(h["masa_kerja_bulan"] >= 12 for h in harapan)
assert sum(1 for h in harapan if h["masa_kerja_bulan"] == 12) == 1, "tepat 12 bulan harus 1x"

# Blok Rekap: baris 25 kosong pemisah, heading baris 26, jawaban baris 27.
ds.merge_cells("A26:D26")
c = ds["A26"]; c.value = "Rekap — Total THR"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.merge_cells("A27:C27")
c = ds.cell(row=27, column=1, value="Total THR yang Harus Disiapkan"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center")
c = ds.cell(row=27, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.number_format = "#,##0"
ds.row_dimensions[27].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:D{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

total_thr = sum(h["thr"] for h in harapan)

meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-21",
    "sheets": ["Instruksi", "THR"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-21-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-21",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-21 Office Quest",
    "thr_harapan": harapan,
    "total_thr": total_thr,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(rows)} karyawan, baris {first}..{last}")
print(f"Di bawah 12 bulan: {sum(1 for h in harapan if h['masa_kerja_bulan'] < 12)}, 12 bulan atau lebih: {sum(1 for h in harapan if h['masa_kerja_bulan'] >= 12)}")
print(f"Tepat 12 bulan: {sum(1 for h in harapan if h['masa_kerja_bulan'] == 12)}")
print(f"THR semua berbeda: {len({h['thr'] for h in harapan}) == len(harapan)}")
print(f"Total THR harapan: {total_thr}")
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
