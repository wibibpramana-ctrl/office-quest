#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-04 Office Quest (xlsx).

Lima sheet: "Instruksi", "Penjualan" (40 baris), "Biaya" (30 baris),
"Daftar Cabang" (5 cabang), "Laporan Direktur" (5 baris, urut abjad;
pemain yang mengurutkan ulang dari Laba terbesar sesudah mengisi).
Generator juga menulis meta.json dari data yang sama (satu sumber kebenaran).
"""
import datetime
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-04-office-quest.xlsx")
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
date_fmt = "dd/mm/yyyy"

# ---------- Data ----------
# Cabang urut abjad (urutan awal di Laporan Direktur; pemain mengurutkan
# ulang dari Laba terbesar sesudah semua terisi).
CABANG = ["Bandung", "Jakarta Pusat", "Jakarta Selatan", "Medan", "Surabaya"]
MANAJER = {
    "Bandung": "Dewi Lestari",
    "Jakarta Pusat": "Andi Kurniawan",
    "Jakarta Selatan": "Sari Handayani",
    "Medan": "Budi Santosa",
    "Surabaya": "Maya Putri",
}
KOTA = {
    "Bandung": "Bandung",
    "Jakarta Pusat": "Jakarta",
    "Jakarta Selatan": "Jakarta",
    "Medan": "Medan",
    "Surabaya": "Surabaya",
}

# (tanggal November 2026, nilai Rp) per cabang — 8 baris penjualan,
# 6 baris biaya per cabang. Nilai kelipatan 10.000.
PENJUALAN = {
    "Bandung": [(2, 4000000), (5, 5000000), (8, 3000000), (11, 6000000),
                (14, 4500000), (17, 5500000), (20, 5000000), (23, 5000000)],
    "Jakarta Pusat": [(3, 5000000), (6, 6000000), (9, 4000000), (12, 7000000),
                      (15, 5500000), (18, 6500000), (21, 5000000), (24, 6000000)],
    "Jakarta Selatan": [(4, 3000000), (7, 4000000), (10, 2000000), (13, 5000000),
                        (16, 3500000), (19, 4500000), (22, 4000000), (25, 4000000)],
    "Medan": [(5, 2000000), (8, 3000000), (11, 1000000), (14, 4000000),
              (17, 2500000), (20, 3500000), (23, 4000000), (26, 5000000)],
    "Surabaya": [(6, 6000000), (9, 7000000), (12, 5000000), (15, 8000000),
                 (18, 6500000), (21, 7500000), (24, 6000000), (27, 6000000)],
}
BIAYA = {
    "Bandung": [(3, 3000000), (8, 4000000), (13, 5000000),
                (18, 4500000), (23, 3500000), (28, 5000000)],
    "Jakarta Pusat": [(4, 4000000), (9, 5000000), (14, 3000000),
                      (19, 6000000), (24, 4500000), (29, 5500000)],
    "Jakarta Selatan": [(5, 6000000), (10, 5000000), (15, 4000000),
                        (20, 7000000), (25, 5500000), (30, 5500000)],
    "Medan": [(6, 2000000), (11, 3000000), (16, 4000000),
              (21, 2500000), (26, 3500000), (28, 3000000)],
    "Surabaya": [(7, 5000000), (12, 4000000), (17, 6000000),
                 (22, 5500000), (27, 4500000), (29, 5000000)],
}

# Total per cabang (dihitung dari data di atas, bukan angka ketikan).
total_jual = {c: sum(v for _, v in PENJUALAN[c]) for c in CABANG}
total_biaya = {c: sum(v for _, v in BIAYA[c]) for c in CABANG}
laba = {c: total_jual[c] - total_biaya[c] for c in CABANG}

# Syarat desain (ditegaskan di sini supaya generator gagal bila dilanggar):
# - tiap cabang minimal 5 baris penjualan dan 4 baris biaya
# - semua Laba berbeda; Laba terbesar unggul minimal 1.000.000
# - minimal 1 cabang Laba negatif (rugi)
assert all(len(PENJUALAN[c]) >= 5 for c in CABANG)
assert all(len(BIAYA[c]) >= 4 for c in CABANG)
assert all(1000000 <= v <= 10000000 and v % 10000 == 0
           for c in CABANG for _, v in PENJUALAN[c])
assert all(500000 <= v <= 8000000 and v % 10000 == 0
           for c in CABANG for _, v in BIAYA[c])
assert len(set(laba.values())) == 5, "Laba harus semua berbeda"
terurut = sorted(CABANG, key=lambda c: laba[c], reverse=True)
assert laba[terurut[0]] - laba[terurut[1]] >= 1000000, "Laba terbesar harus unggul >= 1.000.000"
assert any(v < 0 for v in laba.values()), "Minimal 1 cabang harus rugi"

# Baris transaksi diurutkan kronologis (tanggal, lalu nama cabang).
baris_jual = sorted(
    [(datetime.date(2026, 11, d), c, v) for c in CABANG for d, v in PENJUALAN[c]],
    key=lambda t: (t[0], t[1]),
)
baris_biaya = sorted(
    [(datetime.date(2026, 11, d), c, v) for c in CABANG for d, v in BIAYA[c]],
    key=lambda t: (t[0], t[1]),
)

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-04 Office Quest"
wb.properties.creator = "Office Quest"


def judul_sheet(ws, judul, sub, petunjuk, ncols):
    """Baris 1-3 standar tiap sheet data (pola M-02–M-04/S-03)."""
    last = get_column_letter(ncols)
    ws.merge_cells(f"A1:{last}1")
    c = ws[f"A1"]; c.value = judul; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{last}2")
    c = ws[f"A2"]; c.value = sub
    c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 18
    ws.merge_cells(f"A3:{last}3")
    c = ws[f"A3"]; c.value = petunjuk
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[3].height = 16


def header_tabel(ws, headers, row=4):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 22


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
c = ws["A1"]; c.value = "U-04 — Satu Laporan Direktur dari Tiga Sheet"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-04"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Rekap & Laporan"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Ujian gabungan rumus pencarian dan rekap."),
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
c = ws.cell(row=r, column=1, value="Direktur minta satu laporan gabungan, sementara datanya tersebar: penjualan, biaya, dan daftar cabang ada di tiga sheet berbeda.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cLaporan Direktur\u201d. Di sana ada 5 baris cabang (urut abjad); kolom Manajer, Total Penjualan, Total Biaya, dan Laba masih kosong (sel kuning).",
    "2.  Isi kolom Manajer dengan VLOOKUP dari sheet \u201cDaftar Cabang\u201d berdasarkan Cabang \u2014 contoh untuk baris pertama: =VLOOKUP(A5,'Daftar Cabang'!$A$5:$B$9,2,FALSE). Pakai FALSE supaya cocok persis.",
    "3.  Isi kolom Total Penjualan dengan SUMIF dari sheet \u201cPenjualan\u201d \u2014 contoh untuk baris pertama: =SUMIF(Penjualan!$B$5:$B$44,A5,Penjualan!$C$5:$C$44).",
    "4.  Isi kolom Total Biaya dengan SUMIF dari sheet \u201cBiaya\u201d \u2014 contoh untuk baris pertama: =SUMIF(Biaya!$B$5:$B$34,A5,Biaya!$C$5:$C$34).",
    "5.  Isi kolom Laba = Total Penjualan \u2212 Total Biaya \u2014 contoh untuk baris pertama: =C5-D5. Laba bisa negatif (rugi) \u2014 itu jawaban yang sah, jangan dipaksakan jadi positif.",
    "6.  Sesudah semua terisi, urutkan kelima baris laporan dari Laba terbesar ke terkecil \u2014 pakai Sort di Excel (Data \u2192 Sort, urutkan menurut Laba, Largest to Smallest). Pastikan seluruh baris ikut tersortir supaya cabang, manajer, dan ketiga angka tetap menempel pada cabang yang benar.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok Laporan Direktur \u2014 tiap Manajer harus sama dengan manajer cabang itu di Daftar Cabang dan ditulis sebagai rumus VLOOKUP, tiap Total Penjualan harus sama dengan jumlah Penjualan cabang itu di sheet Penjualan dan ditulis sebagai rumus SUMIF, tiap Total Biaya harus sama dengan jumlah Biaya cabang itu di sheet Biaya dan ditulis sebagai rumus SUMIF, Laba harus Total Penjualan \u2212 Total Biaya, dan urutan kelima baris harus dari Laba terbesar ke terkecil. Satu sel salah atau satu baris salah tempat mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Penjualan ----------
pj = wb.create_sheet("Penjualan")
pj.sheet_properties.pageSetUpPr.fitToPage = True
pj.page_setup.orientation = "portrait"; pj.page_setup.paperSize = pj.PAPERSIZE_A4
pj.page_setup.fitToWidth = 1; pj.page_setup.fitToHeight = 1
pj.print_title_rows = "1:4"
for i, w in enumerate([16, 20, 22], 1):
    pj.column_dimensions[get_column_letter(i)].width = w
judul_sheet(pj, "Penjualan — November 2026",
            "U-04  •  Satu Laporan Direktur dari Tiga Sheet  •  Pemberi: Pak Bima",
            "Tabel ini sumber angka Total Penjualan. Jangan ubah isinya \u2014 hitung dari sini dengan SUMIF di sheet \u201cLaporan Direktur\u201d.", 3)
header_tabel(pj, ["Tanggal", "Cabang", "Penjualan (Rp)"])
for idx, (tgl, cab, nil) in enumerate(baris_jual, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = pj.cell(row=rr, column=1, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = date_fmt; c.alignment = Alignment(vertical="center", horizontal="center")
    c = pj.cell(row=rr, column=2, value=cab); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = pj.cell(row=rr, column=3, value=nil); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    pj.row_dimensions[rr].height = 16
pj.freeze_panes = "A5"
pj.auto_filter.ref = f"A4:C{4 + len(baris_jual)}"
pj.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Biaya ----------
by = wb.create_sheet("Biaya")
by.sheet_properties.pageSetUpPr.fitToPage = True
by.page_setup.orientation = "portrait"; by.page_setup.paperSize = by.PAPERSIZE_A4
by.page_setup.fitToWidth = 1; by.page_setup.fitToHeight = 1
by.print_title_rows = "1:4"
for i, w in enumerate([16, 20, 22], 1):
    by.column_dimensions[get_column_letter(i)].width = w
judul_sheet(by, "Biaya — November 2026",
            "U-04  •  Satu Laporan Direktur dari Tiga Sheet  •  Pemberi: Pak Bima",
            "Tabel ini sumber angka Total Biaya. Jangan ubah isinya \u2014 hitung dari sini dengan SUMIF di sheet \u201cLaporan Direktur\u201d.", 3)
header_tabel(by, ["Tanggal", "Cabang", "Biaya (Rp)"])
for idx, (tgl, cab, nil) in enumerate(baris_biaya, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = by.cell(row=rr, column=1, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = date_fmt; c.alignment = Alignment(vertical="center", horizontal="center")
    c = by.cell(row=rr, column=2, value=cab); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = by.cell(row=rr, column=3, value=nil); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    by.row_dimensions[rr].height = 16
by.freeze_panes = "A5"
by.auto_filter.ref = f"A4:C{4 + len(baris_biaya)}"
by.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 4: Daftar Cabang ----------
dc = wb.create_sheet("Daftar Cabang")
dc.sheet_properties.pageSetUpPr.fitToPage = True
dc.page_setup.orientation = "portrait"; dc.page_setup.paperSize = dc.PAPERSIZE_A4
dc.page_setup.fitToWidth = 1; dc.page_setup.fitToHeight = 1
dc.print_title_rows = "1:4"
for i, w in enumerate([20, 24, 16], 1):
    dc.column_dimensions[get_column_letter(i)].width = w
judul_sheet(dc, "Daftar Cabang — Manajer dan Kota",
            "U-04  •  Satu Laporan Direktur dari Tiga Sheet  •  Pemberi: Pak Bima",
            "Tabel ini sumber nama manajer. Jangan ubah isinya \u2014 ambil manajer dari sini dengan VLOOKUP di sheet \u201cLaporan Direktur\u201d.", 3)
header_tabel(dc, ["Cabang", "Manajer", "Kota"])
for idx, cab in enumerate(CABANG, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = dc.cell(row=rr, column=1, value=cab); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = dc.cell(row=rr, column=2, value=MANAJER[cab]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = dc.cell(row=rr, column=3, value=KOTA[cab]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    dc.row_dimensions[rr].height = 16
dc.freeze_panes = "A5"
dc.auto_filter.ref = f"A4:C{4 + len(CABANG)}"
dc.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 5: Laporan Direktur ----------
lp = wb.create_sheet("Laporan Direktur")
lp.sheet_properties.pageSetUpPr.fitToPage = True
lp.page_setup.orientation = "portrait"; lp.page_setup.paperSize = lp.PAPERSIZE_A4
lp.page_setup.fitToWidth = 1; lp.page_setup.fitToHeight = 1
lp.print_title_rows = "1:4"
for i, w in enumerate([20, 24, 22, 22, 22], 1):
    lp.column_dimensions[get_column_letter(i)].width = w
judul_sheet(lp, "Laporan Direktur — Laba per Cabang",
            "U-04  •  Satu Laporan Direktur dari Tiga Sheet  •  Pemberi: Pak Bima",
            "Isi sel kuning: Manajer dengan VLOOKUP dari sheet \u201cDaftar Cabang\u201d, Total Penjualan dan Total Biaya dengan SUMIF dari sheet \u201cPenjualan\u201d dan \u201cBiaya\u201d, Laba dengan Total Penjualan \u2212 Total Biaya. Sesudah semua terisi, urutkan kelima baris dari Laba terbesar ke terkecil.", 5)
header_tabel(lp, ["Cabang", "Manajer", "Total Penjualan (Rp)", "Total Biaya (Rp)", "Laba (Rp)"])
for idx, cab in enumerate(CABANG, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = lp.cell(row=rr, column=1, value=cab); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    # Kolom jawaban: kosong + kuning, diisi pemain.
    for col in (2, 3, 4, 5):
        c = lp.cell(row=rr, column=col)
        c.value = None
        c.fill = PatternFill("solid", fgColor=YELLOW)
        c.border = border
        if col >= 3:
            c.number_format = money_fmt
            c.alignment = Alignment(vertical="center", horizontal="right")
        else:
            c.alignment = Alignment(vertical="center")
    lp.row_dimensions[rr].height = 16
lp.freeze_panes = "A5"
lp.auto_filter.ref = f"A4:E{4 + len(CABANG)}"
lp.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-04",
    "laporan_harapan": [
        {
            "cabang": c,
            "laba": laba[c],
            "manajer": MANAJER[c],
            "total_biaya": total_biaya[c],
            "total_penjualan": total_jual[c],
        }
        for c in CABANG
    ],
    "sheets": ["Instruksi", "Penjualan", "Biaya", "Daftar Cabang", "Laporan Direktur"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-04-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-04",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-04 Office Quest",
    "type": "spreadsheet",
    "urutan_harapan": terurut,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Penjualan: {len(baris_jual)} baris; Biaya: {len(baris_biaya)} baris; Cabang: {len(CABANG)}")
print("Laba per cabang:", {c: laba[c] for c in CABANG})
print("Urutan harapan (laba menurun):", terurut)
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
