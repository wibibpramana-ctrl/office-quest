#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-08 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-08-office-quest.xlsx")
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

ROTASI = ["Tono", "Rina", "Dito", "Bima"]
HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]

# Jadwal benar: Pagi memakai rotasi [Tono, Rina, Dito, Bima] berulang;
# Sore memakai rotasi yang sama digeser 2 langkah (mulai dari Dito).
jadwal_benar = []
for i in range(14):
    jadwal_benar.append({
        "minggu": i // 7 + 1,
        "hari": HARI[i % 7],
        "pagi": ROTASI[i % 4],
        "sore": ROTASI[(i + 2) % 4],
    })

# Cacat yang sengaja dibuat (hanya ini):
# (a) 4 sel dikosongkan (hari berbeda, campur Pagi dan Sore);
# (b) 2 sel digandakan: shift Sore ditimpa nama shift Pagi di hari yang sama.
# Baris data di sheet: hari ke-n ada di baris 4+n.
cacat = [
    {"sel": "C6", "hari_ke": 2, "shift": "Sore", "jenis": "kosong",
     "isi_file": None, "isi_benar": "Bima"},
    {"sel": "B9", "hari_ke": 5, "shift": "Pagi", "jenis": "kosong",
     "isi_file": None, "isi_benar": "Tono"},
    {"sel": "C13", "hari_ke": 9, "shift": "Sore", "jenis": "kosong",
     "isi_file": None, "isi_benar": "Dito"},
    {"sel": "B16", "hari_ke": 12, "shift": "Pagi", "jenis": "kosong",
     "isi_file": None, "isi_benar": "Bima"},
    {"sel": "C10", "hari_ke": 6, "shift": "Sore", "jenis": "ganda",
     "isi_file": "Rina", "isi_benar": "Bima"},
    {"sel": "C15", "hari_ke": 11, "shift": "Sore", "jenis": "ganda",
     "isi_file": "Dito", "isi_benar": "Tono"},
]

# Isi file: jadwal benar, lalu terapkan cacat.
rows = []
for j in jadwal_benar:
    rows.append([j["hari"], j["pagi"], j["sore"]])
for c in cacat:
    rr = 4 + c["hari_ke"]
    col = 2 if c["shift"] == "Pagi" else 3
    rows[c["hari_ke"] - 1][col - 1] = c["isi_file"]

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-08 Office Quest"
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
c = ws["A1"]; c.value = "M-08 — Jadwal Piket Tono yang Bolong"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-08"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Tono"),
    ("Jenis", "Rapikan Data"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Tanpa rumus; menguji ketelitian membaca pola."),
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
c = ws.cell(row=r, column=1, value="Jadwal piket bersih-bersih Tono ada sel yang kosong dan ada nama yang tertulis dua kali di hari yang sama.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cJadwal Piket\u201d. Di sana ada jadwal 2 minggu (14 hari, shift Pagi dan Sore) untuk 4 petugas: Tono, Rina, Dito, Bima.",
    "2.  Amati pola rotasinya: shift Pagi berputar Tono \u2192 Rina \u2192 Dito \u2192 Bima lalu kembali ke Tono; shift Sore memakai putaran yang sama tapi mulai dari Dito. Baris-baris yang sudah lengkap menunjukkan polanya.",
    "3.  Lengkapi 4 sel kosong (kuning) sesuai pola, dan betulkan 2 hari yang namanya ganda \u2014 di hari itu satu nama tertulis dua kali; ganti shift yang salah dengan nama yang benar menurut pola. Tulis nama persis seperti di daftar petugas.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah isi tiap sel Pagi dan Sore \u2014 harus sama dengan jadwal benar menurut rotasi; satu sel salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Jadwal Piket ----------
ds = wb.create_sheet("Jadwal Piket")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [22, 18, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:C1")
c = ds["A1"]; c.value = "Jadwal Piket — Bersih-Bersih (2 Minggu)"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:C2")
c = ds["A2"]; c.value = "M-08  •  Jadwal Piket Tono yang Bolong  •  Pemberi: Tono"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:C3")
c = ds["A3"]; c.value = "Lengkapi sel kosong (kuning) dan betulkan 2 hari yang namanya ganda, mengikuti pola rotasi jadwal."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Hari", "Pagi", "Sore"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

sel_kosong = {c["sel"] for c in cacat if c["jenis"] == "kosong"}
first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate(row, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        # Sel kosong yang harus dilengkapi pemain: kuning.
        alamat = f"{get_column_letter(col)}{rr}"
        c.fill = PatternFill("solid", fgColor=YELLOW) if alamat in sel_kosong else fill
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:C{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 500,
    "kode_tantangan": "M-08",
    "sheets": ["Instruksi", "Jadwal Piket"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-08-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-08",
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-08 Office Quest",
    "type": "spreadsheet",
    "jadwal_harapan": jadwal_benar,
    "cacat": cacat,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True)

print(f"Rows: {len(rows)} hari, baris {first}..{last}; cacat: {len(cacat)} (kosong {sum(1 for c in cacat if c['jenis']=='kosong')}, ganda {sum(1 for c in cacat if c['jenis']=='ganda')})")
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
