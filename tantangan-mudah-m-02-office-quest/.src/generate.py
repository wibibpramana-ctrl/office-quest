#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-02 Office Quest (xlsx)."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "tantangan-mudah-m-02-office-quest.xlsx")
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
wb.properties.title = "Tantangan Mudah M-02 Office Quest"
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
c = ws["A1"]; c.value = "M-02 — Urutkan Daftar Nama Karyawan"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-02"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Rapikan Data"),
    ("Hadiah", "500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Tanpa rumus; menguji ketelitian mengurutkan tanpa mengacaukan baris."),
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
c = ws.cell(row=r, column=1, value="Daftar nama karyawan untuk papan pengumuman masih acak. Bu Olla minta daftarnya diurutkan supaya mudah dicari.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cDaftar Karyawan\u201d. Di sana ada daftar 30 karyawan (Nama dan Jabatan) dalam urutan acak.",
    "2.  Urutkan tabel berdasarkan kolom Nama dari A ke Z — pakai Sort di Excel (Data \u2192 Sort, urutkan menurut Nama, A ke Z). Pastikan seluruh baris ikut tersortir supaya kolom Jabatan tetap menempel pada nama yang benar.",
    "3.  Jangan mengetik ulang nama: menyortir lebih aman daripada mengetik ulang (rawan salah ketik). Bila tetap mengetik ulang, periksa ejaan tiap nama dengan teliti.",
    "4.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah urutan Nama dari A ke Z dan apakah tiap Jabatan masih menempel pada nama yang benar. Satu nama salah tempat atau satu jabatan tertukar mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Daftar Karyawan ----------
ds = wb.create_sheet("Daftar Karyawan")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [34, 28]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:B1")
c = ds["A1"]; c.value = "Daftar Karyawan — Papan Pengumuman"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:B2")
c = ds["A2"]; c.value = "M-02  •  Urutkan Daftar Nama Karyawan  •  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:B3")
c = ds["A3"]; c.value = "Urutkan tabel di bawah ini berdasarkan Nama A–Z (pakai Sort). Jabatan harus tetap menempel pada nama yang benar."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Jabatan"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# Urutan acak (random.Random(7) dari daftar terurut) — 0 nama sudah di posisi terurutnya.
rows = [
    ("Joko Susilo", "Supervisor"),
    ("Bella Kusuma", "Staff Marketing"),
    ("Fajar Nugroho", "Staff IT"),
    ("Slamet Riyadi", "Staff Produksi"),
    ("Budi Santoso", "Manager"),
    ("Ratna Dewi", "Manager"),
    ("Citra Lestari", "Staff Administrasi"),
    ("Agus Setiawan", "Staff Administrasi"),
    ("Eko Prasetyo", "Staff Produksi"),
    ("Chandra Gunawan", "Staff IT"),
    ("Putri Ayu Lestari", "Direktur"),
    ("Kartika Sari", "Staff Keuangan"),
    ("Nadia Putri", "Staff Marketing"),
    ("Endang Sulistiani", "Manager"),
    ("Lukman Hakim", "Magang"),
    ("Maya Kusuma", "Staff HR"),
    ("Hendra Saputra", "Staff Gudang"),
    ("Budi Hartono", "Staff Gudang"),
    ("Fitri Handayani", "Staff HR"),
    ("Muhammad Rizky", "Staff IT"),
    ("Hana Wijayanti", "Staff Administrasi"),
    ("Dewi Anggraini", "Supervisor"),
    ("Anisa Rahmawati", "Staff HR"),
    ("Gita Permata", "Staff Marketing"),
    ("Andika Pratama", "Magang"),
    ("Andi Wijaya", "Staff Keuangan"),
    ("Indra Lesmana", "Staff Produksi"),
    ("Dian Puspita", "Magang"),
    ("Bambang Sutrisno", "Supervisor"),
    ("Dedi Kurniawan", "Staff Keuangan"),
]
first, last = 5, 4 + len(rows)
for idx, (nama, jabatan) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate((nama, jabatan), 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center")
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:B{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True
print(f"Rows: {len(rows)} karyawan, baris {first}..{last}; terurut A-Z: {sorted(n for n, _ in rows)[0]} .. {sorted(n for n, _ in rows)[-1]}")
wb.save(OUT)
print("Saved:", OUT)
