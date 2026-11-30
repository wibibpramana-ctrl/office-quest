#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-04 Office Quest (xlsx).

Menulis workbook + meta.json dari data yang sama (satu sumber kebenaran,
pola M-09/M-13/M-14/M-16).
"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-04-office-quest.xlsx")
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

# Urutan baris acak (bukan A-Z, bukan terurut nilai). Tiap nilai akhir
# = (4*Kedisiplinan + 4*Kualitas + 2*Kerja Sama) / 10 — pembilang habis
# dibagi 10, jadi semua nilai akhir bilangan bulat; ke-25 nilai berbeda.
rows = [
    ("Nina Marlina", 78, 65, 89),
    ("Hendra Gunawan", 74, 95, 87),
    ("Dian Cahyono", 97, 98, 80),
    ("Ratna Sari", 85, 70, 85),
    ("Dewi Sartika", 65, 99, 82),
    ("Siti Rahma", 89, 60, 92),
    ("Rizky Ananda", 97, 88, 90),
    ("Maya Anggraini", 97, 100, 86),
    ("Ayu Lestari", 83, 83, 98),
    ("Yusuf Maulana", 71, 65, 83),
    ("Tono Wibowo", 79, 98, 66),
    ("Fitri Amelia", 84, 88, 71),
    ("Intan Permata", 64, 72, 73),
    ("Joko Santoso", 72, 99, 98),
    ("Eko Saputra", 74, 80, 97),
    ("Budi Prasetyo", 60, 68, 69),
    ("Andi Firmansyah", 56, 66, 76),
    ("Dedi Supriadi", 96, 96, 61),
    ("Agus Wijaya", 95, 62, 56),
    ("Rina Kartika", 59, 99, 64),
    ("Sari Melati", 94, 75, 97),
    ("Rudi Hartono", 76, 72, 64),
    ("Fajar Ramadhan", 64, 67, 73),
    ("Lestari Ningsih", 71, 57, 84),
    ("Putri Maharani", 81, 81, 76),
]

def nilai_akhir(k, q, s):
    num = 4 * k + 4 * q + 2 * s
    assert num % 10 == 0, f"pembilang {num} tidak habis dibagi 10"
    return num // 10

harapan = []
for nama, k, q, s in rows:
    harapan.append({
        "nama": nama,
        "kedisiplinan": k,
        "kualitas_kerja": q,
        "kerja_sama": s,
        "nilai_akhir": nilai_akhir(k, q, s),
    })
finals = [h["nilai_akhir"] for h in harapan]
assert len(set(finals)) == len(finals) == 25, "nilai akhir harus 25 dan berbeda semua"
terurut = sorted(harapan, key=lambda h: h["nilai_akhir"], reverse=True)

wb = Workbook()
wb.properties.title = "Tantangan Sedang S-04 Office Quest"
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
c = ws["A1"]; c.value = "S-04 — Penilaian Kinerja dengan Bobot"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-04"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Absensi & HR / Penilaian"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Perkalian berbobot per orang; menguji ketelitian membaca persen."),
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
c = ws.cell(row=r, column=1, value="Penilaian triwulan tidak lagi memakai rata-rata biasa. Bu Olla menetapkan bobot: kedisiplinan 40%, kualitas kerja 40%, dan kerja sama 20%.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cPenilaian\u201d. Di sana ada 25 karyawan dengan tiga nilai komponen (Kedisiplinan, Kualitas Kerja, Kerja Sama), plus kolom \u201cNilai Akhir\u201d yang masih kosong.",
    "2.  Di kolom \u201cNilai Akhir\u201d (sel kuning), isi tiap baris dengan rumus tertimbang \u2014 contoh untuk baris 5: =B5*40%+C5*40%+D5*20%. Salin rumusnya ke baris-baris lain. Bobotnya: Kedisiplinan 40%, Kualitas Kerja 40%, Kerja Sama 20%.",
    "3.  Sesudah semua Nilai Akhir terisi, urutkan seluruh tabel berdasarkan kolom Nilai Akhir dari yang tertinggi ke terendah \u2014 pakai Sort di Excel (Data \u2192 Sort, urutkan menurut Nilai Akhir, Largest to Smallest). Pastikan seluruh baris ikut tersortir supaya nama dan ketiga nilai komponen tetap menempel pada orang yang benar.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Nilai Akhir \u2014 tiap baris harus sama dengan nilai tertimbang (Kedisiplinan 40% + Kualitas Kerja 40% + Kerja Sama 20%) \u2014 dan urutan tabel dari Nilai Akhir tertinggi ke terendah. Satu nilai salah atau satu baris salah tempat mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Penilaian ----------
ds = wb.create_sheet("Penilaian")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [34, 16, 16, 16, 16]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "Penilaian Kinerja Triwulan — Nilai Tertimbang"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "S-04  •  Penilaian Kinerja dengan Bobot  •  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Isi kolom \u201cNilai Akhir\u201d (kuning) dengan rumus tertimbang, lalu urutkan tabel dari Nilai Akhir tertinggi ke terendah."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Kedisiplinan", "Kualitas Kerja", "Kerja Sama", "Nilai Akhir"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(rows)
for idx, (nama, k, q, s) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate((nama, k, q, s), 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
    # Kolom Nilai Akhir: kosong, kuning — diisi pemain dengan rumus tertimbang.
    c = ds.cell(row=rr, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:E{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True
print(f"Rows: {len(rows)} karyawan, baris {first}..{last}; Nilai Akhir harapan: min {min(finals)}, maks {max(finals)}, semua bulat dan berbeda")
wb.save(OUT)
print("Saved:", OUT)

# ---------- meta.json (satu sumber kebenaran dengan generator) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-04",
    "sheets": ["Instruksi", "Penilaian"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-04-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-04",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-04 Office Quest",
    "type": "spreadsheet",
    "nilai_akhir_harapan": harapan,
    "baris_terurut_harapan": terurut,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
print("Saved:", META)
