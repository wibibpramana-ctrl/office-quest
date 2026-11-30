#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-20 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-20-office-quest.xlsx")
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

# Urutan tingkat jabatan: Direktur (1) -> Manager (2) -> Supervisor (3) ->
# Senior Staff (4) -> Staff (5) -> Magang (6); dalam jabatan yang sama, Nama A-Z.
TINGKAT = {"Direktur": 1, "Manager": 2, "Supervisor": 3,
           "Senior Staff": 4, "Staff": 5, "Magang": 6}

# Baris data dalam urutan ACAK di file (tidak terurut menurut tingkat jabatan).
rows = [
    ("Maya Kusuma", "Staff", "Pemasaran"),
    ("Andika Pratama", "Magang", "Operasional"),
    ("Ratna Dewi", "Manager", "Keuangan"),
    ("Sari Wulandari", "Senior Staff", "SDM"),
    ("Bambang Sutrisno", "Supervisor", "Operasional"),
    ("Dian Puspita", "Magang", "Pemasaran"),
    ("Putri Ayu Lestari", "Direktur", "Manajemen"),
    ("Andi Wijaya", "Staff", "IT"),
    ("Agus Prasetyo", "Senior Staff", "Produksi"),
    ("Fajar Nugroho", "Staff", "Keuangan"),
    ("Dewi Anggraini", "Supervisor", "SDM"),
    ("Budi Santoso", "Manager", "Operasional"),
]

# Judul kolom di file SENGAJA BERANTAKAN (tidak seragam).
headers_berantakan = ["nama", "JABATAN", "divisi "]
headers_harapan = ["Nama", "Jabatan", "Divisi"]

terurut = sorted(rows, key=lambda r: (TINGKAT[r[1]], r[0]))

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-20 Office Quest"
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
c = ws["A1"]; c.value = "M-20 — Tabel Perkenalan yang Siap Tempel"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-20"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Rekap & Laporan / Penyajian"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Penutup ringan sebelum lima kasus UMKM penutup tingkat Mudah."),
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
c = ws.cell(row=r, column=1, value="Ada karyawan baru mulai besok. Pak Bima minta tabel perkenalan tim dibuat rapi dan siap ditempel di papan kantor.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Tim Kantor”. Di sana ada tabel 12 anggota tim dengan kolom Nama, Jabatan, dan Divisi — tapi judul kolomnya belum seragam dan urutannya masih acak.",
    "2.  Betulkan ketiga judul kolom menjadi “Nama”, “Jabatan”, “Divisi” (persis, tanpa spasi berlebih), lalu urutkan baris data berdasarkan tingkat jabatan: Direktur → Manager → Supervisor → Senior Staff → Staff → Magang. Dalam jabatan yang sama, urutkan berdasarkan Nama A–Z. Baris “Total Anggota” di bawah TIDAK ikut diurutkan.",
    "3.  Tulis angka jumlah anggota (12) di sel kuning baris “Total Anggota”. Tidak ada rumus baru di tantangan ini — yang dinilai kerapian hasil akhirnya.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 70 = lulus, hadiah 500 koin diberikan sekali.",
]
step_heights = [28, 42, 28, 28]
for s, h in zip(steps, step_heights):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah judul kolom (harus persis “Nama”, “Jabatan”, “Divisi”), urutan baris menurut tingkat jabatan lalu Nama A–Z, dan angka total anggota di baris terakhir. Baris Total Anggota tidak boleh ikut diurutkan.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Tim Kantor ----------
tk = wb.create_sheet("Tim Kantor")
tk.sheet_properties.pageSetUpPr.fitToPage = True
tk.page_setup.orientation = "portrait"; tk.page_setup.paperSize = tk.PAPERSIZE_A4
tk.page_setup.fitToWidth = 1; tk.page_setup.fitToHeight = 1
tk.print_title_rows = "1:4"
widths = [26, 20, 20]
for i, w in enumerate(widths, 1):
    tk.column_dimensions[get_column_letter(i)].width = w

tk.merge_cells("A1:C1")
c = tk["A1"]; c.value = "Tim Kantor — Perkenalan Karyawan Baru"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
tk.row_dimensions[1].height = 30
tk.merge_cells("A2:C2")
c = tk["A2"]; c.value = "M-20  •  Tabel Perkenalan yang Siap Tempel  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
tk.row_dimensions[2].height = 18
tk.merge_cells("A3:C3")
c = tk["A3"]; c.value = "Betulkan judul kolom, urutkan baris menurut tingkat jabatan, lalu tulis jumlah anggota di sel kuning baris Total Anggota."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
tk.row_dimensions[3].height = 16

for i, h in enumerate(headers_berantakan, 1):
    c = tk.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
tk.row_dimensions[4].height = 22

first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate(row, 1):
        c = tk.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="left")
    tk.row_dimensions[rr].height = 16

# Baris Total Anggota (terakhir, TIDAK ikut diurutkan): label di A, sel jawaban
# kuning digabung B:C — pemain menulis angka jumlah anggota (12), bukan rumus.
rr = last + 1
c = tk.cell(row=rr, column=1, value="Total Anggota"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
tk.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=3)
c = tk.cell(row=rr, column=2, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c2 = tk.cell(row=rr, column=3, value=None); c2.fill = PatternFill("solid", fgColor=YELLOW); c2.border = border
tk.row_dimensions[rr].height = 18

tk.freeze_panes = "A5"
tk.auto_filter.ref = f"A4:C{last}"
tk.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 500,
    "judul_kolom_harapan": headers_harapan,
    "kode_tantangan": "M-20",
    "sheets": ["Instruksi", "Tim Kantor"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-20-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-20",
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-20 Office Quest",
    "type": "spreadsheet",
    "baris_terurut_harapan": [
        {"nama": n, "jabatan": j, "divisi": d} for n, j, d in terurut
    ],
    "total_anggota": len(rows),
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True)

print(f"Rows: {len(rows)} anggota, baris {first}..{last}; baris Total: {rr}")
print("Terurut harapan:", [f"{n} ({j})" for n, j, _ in terurut])
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
