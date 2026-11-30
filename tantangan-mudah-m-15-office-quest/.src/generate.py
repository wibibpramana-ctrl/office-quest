#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-15 Office Quest (xlsx)."""
import os
from datetime import time
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "tantangan-mudah-m-15-office-quest.xlsx")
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
wb.properties.title = "Tantangan Mudah M-15 Office Quest"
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
c = ws["A1"]; c.value = "M-15 — Total Jam Bersih-Bersih Tono"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-15"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Tono"),
    ("Jenis", "Absensi & HR"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Pengurangan waktu sederhana; hasil akhir berupa total jam."),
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
c = ws.cell(row=r, column=1, value="Tono mencatat jam mulai dan jam selesai bersih-bersihnya setiap hari. Sekarang ia butuh total jam seminggunya untuk dilaporkan ke Bu Olla.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cJam Kerja\u201d. Di sana ada 6 hari (Senin\u2013Sabtu) dengan Jam Mulai dan Jam Selesai bersih-bersih Tono.",
    "2.  Di kolom \u201cLama (jam)\u201d (sel kuning), isi tiap baris dengan rumus (Jam Selesai \u2212 Jam Mulai) \u00d7 24 \u2014 contoh untuk baris 5: =(C5-B5)*24. Kenapa dikali 24? Excel menyimpan jam sebagai pecahan hari (misalnya 12:00 = 0,5 hari), jadi selisih dua jam harus dikali 24 supaya hasilnya dalam jam. Boleh juga mengetik hasil hitungannya; salin rumusnya ke baris-baris lain bila memakai rumus.",
    "3.  Di blok \u201cRekap\u201d di bawah tabel, isi sel \u201cTotal Jam\u201d (kuning) dengan =SUM dari kolom Lama \u2014 contoh: =SUM(D5:D10).",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Lama (jam) \u2014 tiap baris harus sama dengan (Jam Selesai \u2212 Jam Mulai) \u00d7 24 \u2014 dan Total Jam harus sama dengan jumlah keenam hari. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Jam Kerja ----------
jk = wb.create_sheet("Jam Kerja")
jk.sheet_properties.pageSetUpPr.fitToPage = True
jk.page_setup.orientation = "portrait"; jk.page_setup.paperSize = jk.PAPERSIZE_A4
jk.page_setup.fitToWidth = 1; jk.page_setup.fitToHeight = 1
jk.print_title_rows = "1:4"
widths = [16, 14, 14, 16]
for i, w in enumerate(widths, 1):
    jk.column_dimensions[get_column_letter(i)].width = w

jk.merge_cells("A1:D1")
c = jk["A1"]; c.value = "Jam Kerja — Bersih-Bersih Tono"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
jk.row_dimensions[1].height = 30
jk.merge_cells("A2:D2")
c = jk["A2"]; c.value = "M-15  •  Total Jam Bersih-Bersih Tono  •  Pemberi: Tono"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
jk.row_dimensions[2].height = 18
jk.merge_cells("A3:D3")
c = jk["A3"]; c.value = "Isi kolom \u201cLama (jam)\u201d (kuning) dengan (Jam Selesai \u2212 Jam Mulai) \u00d7 24. Lalu isi Total Jam di blok Rekap."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
jk.row_dimensions[3].height = 16

headers = ["Hari", "Jam Mulai", "Jam Selesai", "Lama (jam)"]
for i, h in enumerate(headers, 1):
    c = jk.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
jk.row_dimensions[4].height = 22

# Lama harapan: 4, 4, 3.5, 4.5, 3.5, 2.5 — total 22 jam. Semua bersih (bulat atau .5).
rows = [
    ("Senin", time(8, 0), time(12, 0)),
    ("Selasa", time(8, 30), time(12, 30)),
    ("Rabu", time(7, 30), time(11, 0)),
    ("Kamis", time(9, 0), time(13, 30)),
    ("Jumat", time(8, 0), time(11, 30)),
    ("Sabtu", time(9, 30), time(12, 0)),
]
first, last = 5, 4 + len(rows)
for idx, (hari, mulai, selesai) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = jk.cell(row=rr, column=1, value=hari); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    for col, v in ((2, mulai), (3, selesai)):
        c = jk.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center")
        c.number_format = "hh:mm"
    # Kolom Lama (jam): kosong, kuning — diisi pemain dengan (Jam Selesai - Jam Mulai) x 24.
    c = jk.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "0.0"
    jk.row_dimensions[rr].height = 16

# Blok Rekap: satu baris kosong pemisah, lalu heading + satu baris "Total Jam".
jk.row_dimensions[11].height = 8
jk.merge_cells("A12:D12")
c = jk.cell(row=12, column=1, value="Rekap — Total Jam Seminggu")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); c.alignment = Alignment(vertical="center")
jk.row_dimensions[12].height = 20
jk.merge_cells("A13:C13")
c = jk.cell(row=13, column=1, value="Total Jam"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center")
c = jk.cell(row=13, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.number_format = "0.0"
jk.row_dimensions[13].height = 18

jk.freeze_panes = "A5"
jk.auto_filter.ref = f"A4:D{last}"
jk.sheet_properties.pageSetUpPr.fitToPage = True
harapan = []
for hari, mulai, selesai in rows:
    lama = (selesai.hour * 60 + selesai.minute - mulai.hour * 60 - mulai.minute) / 60
    harapan.append((hari, lama))
print(f"Rows: {len(rows)} hari, baris {first}..{last}; Lama harapan: {harapan}; Total: {sum(l for _, l in harapan)} jam")
wb.save(OUT)
print("Saved:", OUT)
