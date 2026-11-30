#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-14 Office Quest (xlsx).

Enam sheet: "Instruksi", "Minggu 1".."Minggu 4" (penjualan per cabang,
urutan cabang diacak per sheet), dan "Rekap Bulanan" (total bulanan per
cabang + total bulanan keseluruhan, sel jawaban kuning kosong).
Generator juga menulis meta.json dari data yang sama (satu sumber kebenaran).
"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-14-office-quest.xlsx")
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

wb = Workbook()
wb.properties.title = "Tantangan Sedang S-14 Office Quest"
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
c = ws["A1"]; c.value = "S-14 — Lembur Akhir Bulan: Empat Minggu Jadi Satu"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-14"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Lembur / Rekap & Laporan"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Penutup tema lembur di tingkat Sedang; pekerjaan lintas sheet pertama yang serius."),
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
c = ws.cell(row=r, column=1, value="Rekap penjualan mingguan bulan ini ada di empat sheet terpisah — satu sheet per minggu. Untuk laporan bulanan, Pak Bima minta semuanya jadi satu angka per cabang.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cRekap Bulanan\u201d. Isi kolom \u201cTotal Bulanan (Rp)\u201d untuk tiap cabang dengan menjumlahkan penjualan cabang itu dari keempat sheet mingguan (\u201cMinggu 1\u201d s.d. \u201cMinggu 4\u201d). Karena urutan cabang BERBEDA di tiap sheet mingguan, jangan menjumlahkan baris per baris — pakai SUMIF per sheet, contoh untuk baris 5 (Bandung): =SUMIF('Minggu 1'!$A$5:$A$9,$A5,'Minggu 1'!$B$5:$B$9)+SUMIF('Minggu 2'!$A$5:$A$9,$A5,'Minggu 2'!$B$5:$B$9)+SUMIF('Minggu 3'!$A$5:$A$9,$A5,'Minggu 3'!$B$5:$B$9)+SUMIF('Minggu 4'!$A$5:$A$9,$A5,'Minggu 4'!$B$5:$B$9). Salin rumus ke bawah untuk cabang lain.",
    "2.  Isi \u201cTotal Bulanan Keseluruhan\u201d di bawah tabel dengan =SUM(B5:B9).",
    "3.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.",
]
heights = [64, 28, 28]
for s, h in zip(steps, heights):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah Total Bulanan tiap cabang dan Total Bulanan Keseluruhan. Satu cabang salah jumlah atau satu sheet mingguan terlewat mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Data mingguan (urutan cabang diacak per sheet) ----------
# Penjualan dalam rupiah; tiap cabang muncul di keempat minggu.
mingguan = [
    ("Minggu 1", [
        ("Jakarta Pusat", 2450000),
        ("Bandung", 1820000),
        ("Surabaya", 3150000),
        ("Medan", 980000),
        ("Jakarta Selatan", 2070000),
    ]),
    ("Minggu 2", [
        ("Bandung", 2130000),
        ("Medan", 1250000),
        ("Jakarta Selatan", 1890000),
        ("Jakarta Pusat", 2680000),
        ("Surabaya", 2940000),
    ]),
    ("Minggu 3", [
        ("Surabaya", 3420000),
        ("Jakarta Selatan", 2210000),
        ("Medan", 1470000),
        ("Bandung", 1650000),
        ("Jakarta Pusat", 2910000),
    ]),
    ("Minggu 4", [
        ("Medan", 1680000),
        ("Jakarta Pusat", 2370000),
        ("Jakarta Selatan", 2480000),
        ("Surabaya", 3060000),
        ("Bandung", 1940000),
    ]),
]

def buat_sheet_data(nama_sheet, judul, subjudul, petunjuk, headers, lebar):
    ds = wb.create_sheet(nama_sheet)
    ds.sheet_properties.pageSetUpPr.fitToPage = True
    ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
    ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
    ds.print_title_rows = "1:4"
    for i, w in enumerate(lebar, 1):
        ds.column_dimensions[get_column_letter(i)].width = w
    ds.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    c = ds.cell(row=1, column=1, value=judul); c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    ds.row_dimensions[1].height = 30
    ds.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    c = ds.cell(row=2, column=1, value=subjudul)
    c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ds.row_dimensions[2].height = 18
    ds.merge_cells(start_row=3, start_column=1, end_row=3, end_column=len(headers))
    c = ds.cell(row=3, column=1, value=petunjuk)
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
    ds.row_dimensions[3].height = 16
    for i, h in enumerate(headers, 1):
        c = ds.cell(row=4, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ds.row_dimensions[4].height = 22
    return ds

for idx, (nama_minggu, baris) in enumerate(mingguan, 1):
    ds = buat_sheet_data(
        nama_minggu,
        f"Penjualan — {nama_minggu}",
        f"S-14  \u2022  Penjualan per cabang — {nama_minggu}, November 2026  \u2022  Pemberi: Pak Bima",
        "Penjualan tiap cabang minggu ini. Urutan cabang di tiap sheet mingguan berbeda — cocokkan berdasarkan nama cabang, jangan menjumlahkan baris per baris.",
        ["Cabang", "Penjualan (Rp)"],
        [22, 22],
    )
    for i, (cabang, nilai) in enumerate(baris, 1):
        rr = 4 + i
        fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 1 else PatternFill("solid", fgColor=WHITE)
        c = ds.cell(row=rr, column=1, value=cabang); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center")
        c = ds.cell(row=rr, column=2, value=nilai); c.font = body_font; c.fill = fill; c.border = border
        c.number_format = money_fmt
        c.alignment = Alignment(vertical="center", horizontal="right")
        ds.row_dimensions[rr].height = 16
    ds.freeze_panes = "A5"
    ds.auto_filter.ref = f"A4:B{4 + len(baris)}"

# ---------- Sheet 6: Rekap Bulanan ----------
# Urutan abjad: Bandung, Jakarta Pusat, Jakarta Selatan, Medan, Surabaya.
rekap = buat_sheet_data(
    "Rekap Bulanan",
    "Rekap Bulanan — Penjualan per Cabang",
    "S-14  \u2022  Total penjualan bulan November 2026 per cabang  \u2022  Pemberi: Pak Bima",
    "Isi kolom Total Bulanan (Rp) dengan menjumlahkan penjualan cabang itu dari keempat sheet mingguan (pakai SUMIF per sheet).",
    ["Cabang", "Total Bulanan (Rp)"],
    [22, 22],
)
urutan_rekap = ["Bandung", "Jakarta Pusat", "Jakarta Selatan", "Medan", "Surabaya"]
for i, cabang in enumerate(urutan_rekap, 1):
    rr = 4 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 1 else PatternFill("solid", fgColor=WHITE)
    c = rekap.cell(row=rr, column=1, value=cabang); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    # Sel jawaban: kosong, kuning — diisi pemain dengan SUMIF lintas sheet.
    c = rekap.cell(row=rr, column=2, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = money_fmt
    rekap.row_dimensions[rr].height = 16

# Baris 10 pemisah, baris 11 heading, baris 12 total keseluruhan.
rekap.merge_cells(start_row=11, start_column=1, end_row=11, end_column=2)
c = rekap.cell(row=11, column=1, value="Rekap — Total Bulanan")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
rekap.row_dimensions[11].height = 20
c = rekap.cell(row=12, column=1, value="Total Bulanan Keseluruhan"); c.font = body_font
c.fill = PatternFill("solid", fgColor=CREAM); c.border = border; c.alignment = Alignment(vertical="center")
c = rekap.cell(row=12, column=2, value=None)
c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.number_format = money_fmt
rekap.row_dimensions[12].height = 16
rekap.freeze_panes = "A5"
rekap.auto_filter.ref = "A4:B9"

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
total_per_cabang = {}
for _, baris in mingguan:
    for cabang, nilai in baris:
        total_per_cabang[cabang] = total_per_cabang.get(cabang, 0) + nilai
meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-14",
    "sheets": ["Instruksi", "Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4", "Rekap Bulanan"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-14-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-14",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-14 Office Quest",
    "total_bulanan_harapan": [
        {"cabang": cabang, "total_bulanan": total_per_cabang[cabang]}
        for cabang in urutan_rekap
    ],
    "total_bulanan_keseluruhan": sum(total_per_cabang.values()),
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Mingguan: 4 sheet x 5 baris; rekap {len(urutan_rekap)} cabang; total keseluruhan {sum(total_per_cabang.values())}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
