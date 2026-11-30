#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-06 Office Quest (xlsx).

Pola batch M-02/M-03/M-04 + S-04 (skor berbobot + RANK) + S-13 (IF gabungan
+ jebakan batas). Generator juga menulis meta.json dari data yang sama
(satu sumber kebenaran), seperti M-09/S-05/S-13.
"""
import json
import os
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-06-office-quest.xlsx")
META_OUT = os.path.join(BASE, "meta.json")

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

# (Nama, Nilai Kinerja 60-98, Kehadiran % 75-100, Masa Kerja tahun 1-15)
# Urutan tampil di file sengaja TIDAK diurutkan menurut skor — pemain yang
# memberi peringkat dengan RANK. Skor akhir semua berbeda (diperiksa di bawah).
rows = [
    ("Maya Anggraini", 98, 100, 12),
    ("Dian Cahyono", 96, 98, 11),
    ("Rizky Ananda", 95, 97, 10),
    ("Dedi Supriadi", 94, 96, 9),
    ("Joko Santoso", 97, 90, 8),
    ("Sari Melati", 88, 94, 7),
    ("Ayu Lestari", 90, 88, 6),
    ("Hendra Gunawan", 89, 92, 5),
    ("Tono Wibowo", 87, 85, 8),
    ("Fitri Amelia", 86, 91, 4),
    ("Dewi Sartika", 85, 80, 10),
    ("Eko Saputra", 84, 94, 3),
    ("Putri Maharani", 83, 82, 12),
    ("Andi Firmansyah", 82, 90, 6),
    ("Rina Wijaya", 81, 96, 2),
    ("Budi Santosa", 80, 77, 15),
    ("Agus Setiawan", 79, 84, 7),
    ("Lina Marlina", 78, 99, 1),
    ("Rizal Ramadhan", 77, 76, 9),
    ("Anisa Rahmawati", 76, 88, 5),
    ("Yoga Pratama", 75, 92, 4),
    ("Ratna Dewi", 74, 79, 11),
    ("Dedi Kurniawan", 73, 83, 6),
    ("Sinta Maharani", 72, 86, 8),
    ("Kartika Sari", 71, 75, 13),
    ("Fajar Ramadhan", 70, 81, 9),
    ("Wulan Sari", 69, 77, 14),
    ("Bambang Sutrisno", 68, 89, 3),
    ("Citra Lestari", 67, 93, 2),
    ("Gita Permata", 66, 80, 5),
]

# ---------- Jawaban harapan (dihitung dengan Fraction, tanpa artefak float) ----------
def hitung(nama, kinerja, kehadiran, masa):
    smk = min(masa * 10, 100)
    akhir = Fraction(kinerja, 2) + Fraction(3 * kehadiran, 10) + Fraction(smk, 5)
    return smk, akhir

dihitung = []
for nama, kinerja, kehadiran, masa in rows:
    smk, akhir = hitung(nama, kinerja, kehadiran, masa)
    dihitung.append({"nama": nama, "kinerja": kinerja, "kehadiran": kehadiran,
                     "masa": masa, "skor_masa_kerja": smk, "skor_akhir": akhir})

skor_list = [d["skor_akhir"] for d in dihitung]
assert len(set(skor_list)) == 30, "Skor Akhir tidak semua berbeda!"
terurut = sorted(dihitung, key=lambda d: -d["skor_akhir"])
for i, d in enumerate(terurut, 1):
    d["peringkat"] = i
    d["rekomendasi"] = "Diusulkan" if (i <= 5 and d["kehadiran"] > 90) else "Belum"
jumlah_diusulkan = sum(1 for d in terurut if d["rekomendasi"] == "Diusulkan")
assert jumlah_diusulkan == 4, f"Diusulkan = {jumlah_diusulkan}, harus 4"
top5 = [d for d in terurut if d["peringkat"] <= 5]
assert len([d for d in top5 if d["kehadiran"] == 90]) == 1, "Jebakan batas 90% di 5 besar harus tepat 1"
assert any(d["peringkat"] >= 6 and d["kehadiran"] > 90 for d in terurut), "Butuh jebakan peringkat 6+"

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-06 Office Quest"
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
c = ws["A1"]; c.value = "U-06 — Siapa yang Layak Naik Jabatan?"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-06"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Absensi & HR / Penilaian"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 80"),
    ("Perkiraan", "Tiga syarat harus benar sekaligus."),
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
c = ws.cell(row=r, column=1, value="Ada kuota promosi semester ini. Bu Olla minta daftar peringkat yang adil dari nilai kinerja, kehadiran, dan masa kerja \u2014 bukan dari kedekatan.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet \u201cPenilaian Promosi\u201d. Di sana ada 30 karyawan dengan Nilai Kinerja, Kehadiran (%), dan Masa Kerja (tahun).", 28),
    ("2.  Di kolom \u201cSkor Masa Kerja\u201d (sel kuning), isi tiap baris dengan =MIN(Masa Kerja\u00d710,100) \u2014 contoh untuk baris 5: =MIN(D5*10,100). Masa kerja 10 tahun atau lebih bernilai 100.", 42),
    ("3.  Di kolom \u201cSkor Akhir\u201d (sel kuning), isi tiap baris dengan Nilai Kinerja\u00d750% + Kehadiran\u00d730% + Skor Masa Kerja\u00d720% \u2014 contoh untuk baris 5: =B5*50%+C5*30%+E5*20%. Kehadiran ditulis sebagai angka (95 berarti 95%), bukan desimal.", 42),
    ("4.  Di kolom \u201cPeringkat\u201d (sel kuning), isi tiap baris dengan RANK dari Skor Akhir \u2014 contoh untuk baris 5: =RANK(F5,$F$5:$F$34). Peringkat 1 = Skor Akhir tertinggi.", 42),
    ("5.  Di kolom \u201cRekomendasi\u201d (sel kuning), isi tiap baris dengan IF gabungan \u2014 contoh untuk baris 5: =IF(AND(G5<=5,C5>90),\"Diusulkan\",\"Belum\"). Hanya peringkat 5 besar DAN kehadiran di atas 90% yang \u201cDiusulkan\u201d.", 42),
    ("6.  Perhatian jebakan: kehadiran TEPAT 90% TIDAK diusulkan (syaratnya di atas 90%), dan kehadiran tinggi saja tidak cukup bila peringkatnya di luar 5 besar.", 28),
    ("7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus, hadiah 10.000 koin diberikan sekali.", 28),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Skor Masa Kerja, Skor Akhir, Peringkat, dan Rekomendasi \u2014 Skor Masa Kerja harus sama dengan MIN(Masa Kerja\u00d710,100); Skor Akhir harus sama dengan Nilai Kinerja\u00d750% + Kehadiran\u00d730% + Skor Masa Kerja\u00d720%; Peringkat harus sama dengan RANK dari Skor Akhir (1 = tertinggi, tanpa seri); Rekomendasi \u201cDiusulkan\u201d hanya bila peringkat 5 ke atas DAN kehadiran di atas 90%.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Penilaian Promosi ----------
ds = wb.create_sheet("Penilaian Promosi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [20, 14, 14, 16, 15, 12, 11, 14]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:H1")
c = ds["A1"]; c.value = "Penilaian Promosi — 30 Karyawan"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:H2")
c = ds["A2"]; c.value = "U-06  \u2022  Siapa yang Layak Naik Jabatan?  \u2022  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:H3")
c = ds["A3"]; c.value = "Isi kolom kuning: Skor Masa Kerja, Skor Akhir, Peringkat, dan Rekomendasi. Kehadiran ditulis sebagai angka (95 berarti 95%). Bobot Skor Akhir: Nilai Kinerja 50%, Kehadiran 30%, Skor Masa Kerja 20%."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

headers = ["Nama", "Nilai Kinerja", "Kehadiran (%)", "Masa Kerja (tahun)",
           "Skor Masa Kerja", "Skor Akhir", "Peringkat", "Rekomendasi"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 30

first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate(row, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        c.number_format = "#,##0"
    # Kolom jawaban E-H: kosong, kuning — diisi pemain.
    for col in range(5, 9):
        c = ds.cell(row=rr, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.cell(row=rr, column=6).number_format = "0.0"
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:H{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
karyawan_harapan = []
by_nama = {d["nama"]: d for d in terurut}
for nama, kinerja, kehadiran, masa in rows:
    d = by_nama[nama]
    karyawan_harapan.append({
        "nama": nama,
        "nilai_kinerja": kinerja,
        "kehadiran": kehadiran,
        "masa_kerja": masa,
        "skor_masa_kerja": d["skor_masa_kerja"],
        "skor_akhir": float(d["skor_akhir"]),
        "peringkat": d["peringkat"],
        "rekomendasi": d["rekomendasi"],
    })

meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-06",
    "sheets": ["Instruksi", "Penilaian Promosi"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-06-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-06",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-06 Office Quest",
    "type": "spreadsheet",
    "karyawan_harapan": karyawan_harapan,
    "jumlah_diusulkan": jumlah_diusulkan,
}
with open(META_OUT, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

wb.save(OUT)
print(f"Rows: {len(rows)} karyawan, baris {first}..{last}")
print("Diusulkan:", [d["nama"] for d in terurut if d["rekomendasi"] == "Diusulkan"])
print("Jebakan batas 90% di 5 besar:", [d["nama"] for d in top5 if d["kehadiran"] == 90])
print("Saved:", OUT)
print("Meta:", META_OUT)
