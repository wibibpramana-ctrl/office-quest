#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-06 Office Quest (xlsx)."""
import json
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-06-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-06 Office Quest"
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
c = ws["A1"]; c.value = "S-06 — Paket Jio yang Bermasalah"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-06"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Jio"),
    ("Jenis", "Logistik / Audit"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "COUNTIFS dua kriteria; ada satu jawaban teks di akhir."),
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
c = ws.cell(row=r, column=1, value="Bulan ini paket gagal kirim terasa lebih banyak dari biasanya. Jio minta dibuktikan dengan angka, bukan perasaan — jadi ia minta daftar 150 paket bulan ini dihitung: berapa paket yang gagal per wilayah, dan wilayah mana yang paling banyak gagalnya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet \u201cPaket\u201d. Di sana ada 150 baris paket (No Resi, Wilayah, Status \u2014 \u201cTerkirim\u201d atau \u201cGagal\u201d), urutannya diacak, plus blok \u201cRekap\u201d di bawah tabel yang masih kosong.", 28),
    ('2.  Di blok \u201cRekap\u201d, isi tiap baris wilayah dengan rumus COUNTIFS yang menghitung paket \u201cGagal\u201d untuk wilayah itu \u2014 contoh untuk baris pertama Rekap (nama wilayah di A157): =COUNTIFS($B$5:$B$154,$A157,$C$5:$C$154,"Gagal").', 42),
    ("3.  Di baris terakhir Rekap, \u201cWilayah Gagal Terbanyak\u201d, TULIS nama wilayah dengan jumlah gagal terbanyak sebagai teks (bukan rumus) \u2014 lihat angka di lima baris Rekap di atasnya, lalu tulis nama wilayah yang angkanya paling besar.", 42),
    ("4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.", 28),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok Rekap \u2014 tiap jumlah gagal per wilayah harus sama dengan hitungan COUNTIFS (Wilayah + Status \u201cGagal\u201d), dan baris \u201cWilayah Gagal Terbanyak\u201d harus berisi nama wilayah yang jumlah gagalnya paling besar. Satu baris salah mengurangi skor; syarat lulus skor \u2265 70.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Paket ----------
ds = wb.create_sheet("Paket")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
widths = [16, 22, 16]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:C1")
c = ds["A1"]; c.value = "Paket — Bulan Ini"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:C2")
c = ds["A2"]; c.value = "S-06  •  Paket Jio yang Bermasalah  •  Pemberi: Jio"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:C3")
c = ds["A3"]; c.value = "Hitung paket \u201cGagal\u201d per wilayah dengan COUNTIFS, lalu tulis wilayah dengan gagal terbanyak di blok \u201cRekap\u201d di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No Resi", "Wilayah", "Status"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# Komposisi: jumlah paket per wilayah tidak sama; gagal per wilayah semua
# berbeda; terbanyak unggul minimal 3 dari peringkat kedua; total gagal 25-45.
# Jakarta 38 (12 gagal), Bandung 32 (9), Surabaya 28 (7), Medan 27 (5),
# Makassar 25 (3) -> 150 paket, 36 gagal.
PLAN = [
    ("Jakarta", 38, 12),
    ("Bandung", 32, 9),
    ("Surabaya", 28, 7),
    ("Medan", 27, 5),
    ("Makassar", 25, 3),
]
GAGAL = "Gagal"; KIRIM = "Terkirim"

pairs = []
for wilayah, total, gagal in PLAN:
    pairs.extend([(wilayah, GAGAL)] * gagal)
    pairs.extend([(wilayah, KIRIM)] * (total - gagal))
rng = random.Random(606)
rng.shuffle(pairs)
assert len(pairs) == 150

FIRST = 5
LAST = FIRST + len(pairs) - 1  # 154
for i, (wilayah, status) in enumerate(pairs):
    row = FIRST + i
    fill = PatternFill("solid", fgColor=CREAM) if (row % 2 == 1) else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate((f"PKG-{i + 1:03d}", wilayah, status), 1):
        c = ds.cell(row=row, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col in (1, 3) else "left")
    ds.row_dimensions[row].height = 16

# Blok Rekap: baris 155 kosong pemisah, heading 156, jawaban 157-161
# (5 wilayah), baris 162 "Wilayah Gagal Terbanyak".
REKAP_FIRST = 157
ds.merge_cells(start_row=156, start_column=1, end_row=156, end_column=3)
c = ds.cell(row=156, column=1, value="Rekap — Paket Gagal per Wilayah")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[156].height = 20
for j, (wilayah, _, _) in enumerate(PLAN):
    rr = REKAP_FIRST + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    c = ds.cell(row=rr, column=1, value=wilayah); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    cc = ds.cell(row=rr, column=2); cc.fill = fill; cc.border = border
    # Sel jawaban: kosong, kuning — diisi pemain dengan COUNTIFS.
    c = ds.cell(row=rr, column=3, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.row_dimensions[rr].height = 16

# Baris terakhir Rekap: wilayah gagal terbanyak (jawaban teks).
rr = REKAP_FIRST + 5  # 162
fill = PatternFill("solid", fgColor=CREAM)
ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
c = ds.cell(row=rr, column=1, value="Wilayah Gagal Terbanyak"); c.font = label_font; c.fill = fill; c.border = border
c.alignment = Alignment(vertical="center")
cc = ds.cell(row=rr, column=2); cc.fill = fill; cc.border = border
c = ds.cell(row=rr, column=3, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:C{LAST}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

jumlah_gagal_harapan = [{"jumlah": g, "wilayah": w} for w, _, g in PLAN]
wilayah_terbanyak = max(PLAN, key=lambda p: p[2])[0]

meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "jumlah_gagal_harapan": jumlah_gagal_harapan,
    "kode_tantangan": "S-06",
    "sheets": ["Instruksi", "Paket"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-06-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-06",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-06 Office Quest",
    "type": "spreadsheet",
    "wilayah_gagal_terbanyak": wilayah_terbanyak,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

total_gagal = sum(g for _, _, g in PLAN)
print(f"Rows: 150 baris paket, baris {FIRST}..{LAST}; Rekap baris {REKAP_FIRST}..{REKAP_FIRST + 5}; total gagal: {total_gagal}")
print("Jumlah paket per wilayah:", [(w, t) for w, t, _ in PLAN])
print("Jumlah gagal per wilayah:", [(w, g) for w, _, g in PLAN])
print("Wilayah gagal terbanyak:", wilayah_terbanyak)
wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
