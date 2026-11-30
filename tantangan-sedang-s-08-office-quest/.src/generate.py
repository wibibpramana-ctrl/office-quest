#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-08 Office Quest (xlsx)."""
import datetime
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-08-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-08 Office Quest"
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
c = ws["A1"]; c.value = "S-08 — Rekap Jam Shift yang Adil"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-08"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Absensi & HR"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Dua rekap dari satu tabel yang sama."),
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
c = ws.cell(row=r, column=1, value="Ada keluhan shift malam selalu jatuh ke orang yang sama. Bu Olla minta rekap jam per orang untuk memeriksa keadilannya — berapa total jam tiap karyawan selama sebulan, dan berapa jam malam yang ditanggung masing-masing.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet “Jadwal Shift”. Di sana ada jadwal sebulan (November 2026) untuk 6 karyawan — 120 baris (Nama, Tanggal, Shift “Pagi”/“Malam”, Jam) — plus blok “Rekap” di bawah tabel yang masih kosong.", 42),
    ("2.  Di blok “Rekap”, isi kolom “Total Jam” tiap karyawan dengan rumus SUMIF yang menjumlahkan Jam untuk nama itu — contoh untuk baris pertama Rekap (nama di A128): =SUMIF($A$5:$A$124,$A128,$D$5:$D$124).", 42),
    ("3.  Isi kolom “Total Jam Malam” dengan rumus SUMIFS yang menjumlahkan Jam hanya untuk shift “Malam” karyawan itu — contoh: =SUMIFS($D$5:$D$124,$A$5:$A$124,$A128,$C$5:$C$124,\"Malam\").", 42),
    ("4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 70 = lulus, hadiah 2.500 koin diberikan sekali.", 28),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok Rekap — tiap Total Jam harus sama dengan jumlah Jam karyawan itu, dan tiap Total Jam Malam harus sama dengan jumlah Jam shift “Malam”-nya; keduanya ditulis sebagai rumus SUMIF/SUMIFS (bukan angka ketikan). Satu baris salah mengurangi skor; syarat lulus skor ≥ 70.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Jadwal Shift ----------
ds = wb.create_sheet("Jadwal Shift")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
widths = [24, 14, 12, 10]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "Jadwal Shift — November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "S-08  •  Rekap Jam Shift yang Adil  •  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Hitung total jam dan total jam malam per karyawan dengan SUMIF/SUMIFS, lalu isi blok “Rekap” di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Tanggal", "Shift", "Jam"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# 20 hari kerja November 2026 (Senin-Jumat, 2-27 Nov).
TANGGAL = [datetime.date(2026, 11, d) for d in
           (2, 3, 4, 5, 6, 9, 10, 11, 12, 13, 16, 17, 18, 19, 20, 23, 24, 25, 26, 27)]
assert len(TANGGAL) == 20 and all(t.weekday() < 5 for t in TANGGAL)

# Rencana per karyawan: pola 20 karakter (M = Malam, P = Pagi) + jam per baris.
# Total jam semua berbeda (152, 147, 145, 143, 141, 140); total jam malam semua
# berbeda (96, 56, 40, 24, 8, 0); Dewi unggul 40 jam malam dari peringkat kedua;
# Fajar tidak pernah shift malam (0 jam malam).
PLAN = [
    ("Dewi Lestari",
     "MMPMPMMPMMPMMPMMPMPP",
     [7.5, 8, 6, 8, 7, 8, 8, 7, 8, 8, 7, 8, 8, 7, 8, 8, 7, 8.5, 7, 8]),
    ("Andi Kurniawan",
     "MPPMPPMPPMPPMPPMPPMP",
     [7, 6, 7, 8, 7, 7, 8, 7, 7, 8, 7, 7, 8, 7, 7, 8, 7, 7, 9, 8]),
    ("Sari Handayani",
     "MPPPMPPPMPPPMPPPMPPP",
     [7, 6, 7, 7, 8, 7, 7, 7, 8, 7, 7, 7, 8, 7, 7, 7, 9, 7, 7, 8]),
    ("Budi Santosa",
     "PPMPPPPMPPPPPMPPPPPP",
     [6, 7, 7, 7, 7, 7, 7, 8, 7, 7, 7, 7, 7, 9, 7, 7, 7, 7, 7, 8]),
    ("Maya Putri",
     "PPPPPPPPPMPPPPPPPPPP",
     [6, 7, 7, 7, 7, 7, 7, 7, 7, 8, 7, 7, 7, 7, 7, 7, 7, 7, 7, 8]),
    ("Fajar Ramadhan",
     "PPPPPPPPPPPPPPPPPPPP",
     [6, 7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 8]),
]

rows = []
for nama, pola, jam_list in PLAN:
    assert len(pola) == 20 and len(jam_list) == 20
    assert all(6 <= j <= 9 for j in jam_list)
    for tgl, huruf, jam in zip(TANGGAL, pola, jam_list):
        rows.append((nama, tgl, "Malam" if huruf == "M" else "Pagi", jam))
assert len(rows) == 120

# Periksa komposisi yang dituntut draf.
total_jam = {}
total_malam = {}
for nama, _, shift, jam in rows:
    total_jam[nama] = total_jam.get(nama, 0) + jam
    if shift == "Malam":
        total_malam[nama] = total_malam.get(nama, 0) + jam
for nama, _, _ in PLAN:
    total_malam.setdefault(nama, 0)
assert len(set(total_jam.values())) == 6, total_jam
assert len(set(total_malam.values())) == 6, total_malam
urut_malam = sorted(total_malam.values(), reverse=True)
assert urut_malam[0] - urut_malam[1] >= 8, total_malam
assert min(total_malam.values()) == 0, total_malam

FIRST = 5
LAST = FIRST + len(rows) - 1  # 124
for i, (nama, tgl, shift, jam) in enumerate(rows):
    row = FIRST + i
    fill = PatternFill("solid", fgColor=CREAM) if (row % 2 == 1) else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=row, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ds.cell(row=row, column=2, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "dd/mm/yyyy"; c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=row, column=3, value=shift); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=row, column=4, value=jam); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "0.0"; c.alignment = Alignment(vertical="center", horizontal="center")
    ds.row_dimensions[row].height = 16

# Blok Rekap: baris 125 kosong pemisah, heading 126, header 127, jawaban 128-133.
# Label nama digabung A:B; jawaban "Total Jam" di C, "Total Jam Malam" di D.
ds.merge_cells(start_row=126, start_column=1, end_row=126, end_column=4)
c = ds.cell(row=126, column=1, value="Rekap — Jam Shift per Karyawan")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[126].height = 20
ds.merge_cells(start_row=127, start_column=1, end_row=127, end_column=2)
for col, h in ((1, "Nama"), (3, "Total Jam"), (4, "Total Jam Malam")):
    c = ds.cell(row=127, column=col, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
cc = ds.cell(row=127, column=2); cc.fill = PatternFill("solid", fgColor=GREEN); cc.border = border
ds.row_dimensions[127].height = 22

REKAP_FIRST = 128
for j, (nama, _, _) in enumerate(PLAN):
    rr = REKAP_FIRST + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    c = ds.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    cc = ds.cell(row=rr, column=2); cc.fill = fill; cc.border = border
    # Sel jawaban: kosong, kuning — diisi pemain dengan SUMIF / SUMIFS.
    for col in (3, 4):
        c = ds.cell(row=rr, column=col, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        c.number_format = "0.0"
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:D{LAST}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

total_jam_harapan = [{"nama": n, "total_jam": total_jam[n]} for n, _, _ in PLAN]
total_malam_harapan = [{"nama": n, "total_jam_malam": total_malam[n]} for n, _, _ in PLAN]

meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-08",
    "sheets": ["Instruksi", "Jadwal Shift"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-08-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-08",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-08 Office Quest",
    "total_jam_harapan": total_jam_harapan,
    "total_jam_malam_harapan": total_malam_harapan,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

print(f"Rows: {len(rows)} baris jadwal, baris {FIRST}..{LAST}; Rekap baris {REKAP_FIRST}..{REKAP_FIRST + 5}")
print("Total jam per karyawan:", [(n, total_jam[n]) for n, _, _ in PLAN])
print("Total jam malam per karyawan:", [(n, total_malam[n]) for n, _, _ in PLAN])
wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
