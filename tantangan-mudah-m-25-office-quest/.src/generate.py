#!/usr/bin/env python3
"""Generator: Tantangan Mudah M-25 Office Quest (xlsx).

Tiga sheet: "Instruksi", "Checklist Onboarding" (5 karyawan baru, 6 sel item
kosong + kolom Status IF + blok Rekap COUNTIF), dan "Daftar Sumber"
(daftar lengkap 5 karyawan + ketiga item, urutan diacak).
Generator juga menulis meta.json dari data yang sama (satu sumber kebenaran).
"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-mudah-m-25-office-quest.xlsx")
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

# (nama, akun, meja, perlengkapan) — nilai LENGKAP (jawaban harapan).
# Urutan tabel utama, baris 5..9.
karyawan = [
    ("Dewi Lestari", "Sudah", "Sudah", "Sudah"),   # Siap
    ("Andi Kurniawan", "Sudah", "Belum", "Sudah"),  # Belum (Meja)
    ("Sari Handayani", "Sudah", "Sudah", "Belum"),  # Belum (Perlengkapan)
    ("Budi Santosa", "Sudah", "Sudah", "Sudah"),    # Siap
    ("Maya Putri", "Belum", "Sudah", "Sudah"),      # Belum (Akun)
]
# Sel item yang dikosongkan di tabel utama: (indeks karyawan 0-based, kolom
# item 0=Akun, 1=Meja, 2=Perlengkapan) — 6 sel kuning, campur kolom dan orang.
KOSONG = {(0, 1), (1, 0), (2, 0), (2, 2), (3, 0), (4, 1)}
# Urutan Daftar Sumber (indeks ke karyawan) — sengaja berbeda dari tabel utama.
SUMBER = [4, 3, 0, 2, 1]

ITEMS = ("Akun", "Meja", "Perlengkapan")

def status_dari(items):
    return "Siap" if all(v == "Sudah" for v in items) else "Belum"

status_harapan = [status_dari(k[1:]) for k in karyawan]
JUMLAH_SIAP = sum(1 for s in status_harapan if s == "Siap")

wb = Workbook()
wb.properties.title = "Tantangan Mudah M-25 Office Quest"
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
c = ws["A1"]; c.value = "M-25 — Paket Onboarding Karyawan Baru"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Mudah  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "M-25"),
    ("Tingkat", "Mudah"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Absensi & HR"),
    ("Hadiah", "500 koin + EKS-03 Dasi Kupu Sage  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Penutup tingkat Mudah: dua sheet, penandaan, dan hitungan kesiapan."),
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
c = ws.cell(row=r, column=1, value="Lima karyawan baru mulai Senin. Bu Olla harus memastikan tiap orang sudah dapat akun, meja, dan perlengkapan \u2014 tidak boleh ada yang terlewat di hari pertama.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cChecklist Onboarding\u201d. Di sana ada 5 karyawan baru dengan tiga item: Akun, Meja, dan Perlengkapan \u2014 6 sel item masih kosong (sel kuning), sisanya sudah terisi \u201cSudah\u201d atau \u201cBelum\u201d.",
    "2.  Buka sheet \u201cDaftar Sumber\u201d. Di sana ada daftar lengkap ke-5 karyawan beserta ketiga itemnya \u2014 tapi urutannya berbeda dari tabel utama. Untuk tiap sel kuning di Checklist, cari nama yang sama di Daftar Sumber, lalu salin nilainya (\u201cSudah\u201d atau \u201cBelum\u201d). Jangan mengubah item yang sudah terisi.",
    "3.  Isi kolom \u201cStatus\u201d (sel kuning) dengan rumus IF: bila ketiga item \u201cSudah\u201d \u2192 \u201cSiap\u201d, selain itu \u201cBelum\u201d \u2014 contoh untuk baris 5: =IF(AND(B5=\"Sudah\",C5=\"Sudah\",D5=\"Sudah\"),\"Siap\",\"Belum\"). Salin rumusnya ke baris-baris lain.",
    "4.  Isi \u201cJumlah Siap 100%\u201d di blok Rekap dengan =COUNTIF(E5:E9,\"Siap\") \u2014 menghitung berapa orang yang statusnya \u201cSiap\u201d. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 500 koin + EKS-03 Dasi Kupu Sage diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Status \u2014 tiap status harus \u201cSiap\u201d bila ketiga itemnya \u201cSudah\u201d dan \u201cBelum\u201d bila ada satu saja yang \u201cBelum\u201d \u2014 serta \u201cJumlah Siap 100%\u201d yang harus sama dengan jumlah orang berstatus \u201cSiap\u201d. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Checklist Onboarding ----------
ds = wb.create_sheet("Checklist Onboarding")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [30, 14, 14, 16, 14]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "Checklist Onboarding — Karyawan Baru"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "M-25  •  Paket Onboarding Karyawan Baru  •  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Isi sel kuning: lengkapi item dari sheet \u201cDaftar Sumber\u201d berdasarkan nama, lalu isi kolom \u201cStatus\u201d dengan rumus IF."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Akun", "Meja", "Perlengkapan", "Status"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(karyawan)
for idx, (nama, *items) in enumerate(karyawan, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    # Kolom item: terisi, atau kosong + kuning bila masuk KOSONG.
    for j, v in enumerate(items):
        c = ds.cell(row=rr, column=2 + j)
        c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center")
        if (idx - 1, j) in KOSONG:
            c.value = None
            c.fill = PatternFill("solid", fgColor=YELLOW)
        else:
            c.value = v
            c.font = body_font
            c.fill = fill
    # Kolom Status: kosong, kuning — diisi pemain dengan IF.
    c = ds.cell(row=rr, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    ds.row_dimensions[rr].height = 16

# Blok Rekap: baris 10 kosong pemisah, heading baris 11, jawaban baris 12.
ds.merge_cells("A11:E11")
c = ds["A11"]; c.value = "Rekap — Kesiapan Onboarding"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[11].height = 20
ds.merge_cells("A12:D12")
c = ds.cell(row=12, column=1, value="Jumlah Siap 100%"); c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2)
c.alignment = Alignment(vertical="center")
c = ds.cell(row=12, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="center")
ds.row_dimensions[12].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:E{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Daftar Sumber ----------
sb = wb.create_sheet("Daftar Sumber")
sb.sheet_properties.pageSetUpPr.fitToPage = True
sb.page_setup.orientation = "portrait"; sb.page_setup.paperSize = sb.PAPERSIZE_A4
sb.page_setup.fitToWidth = 1; sb.page_setup.fitToHeight = 1
sb.print_title_rows = "1:4"
for i, w in enumerate([30, 14, 14, 16], 1):
    sb.column_dimensions[get_column_letter(i)].width = w

sb.merge_cells("A1:D1")
c = sb["A1"]; c.value = "Daftar Sumber — Paket Onboarding"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
sb.row_dimensions[1].height = 30
sb.merge_cells("A2:D2")
c = sb["A2"]; c.value = "M-25  •  Daftar lengkap 5 karyawan baru  •  Sumber: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
sb.row_dimensions[2].height = 18
sb.merge_cells("A3:D3")
c = sb["A3"]; c.value = "Daftar ini lengkap dan benar. Urutannya sengaja berbeda dari tabel utama \u2014 cocokkan berdasarkan nama, bukan posisi baris."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
sb.row_dimensions[3].height = 16

for i, h in enumerate(["Nama", "Akun", "Meja", "Perlengkapan"], 1):
    c = sb.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
sb.row_dimensions[4].height = 22

for idx, kidx in enumerate(SUMBER, 1):
    rr = 4 + idx
    nama, *items = karyawan[kidx]
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = sb.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for j, v in enumerate(items):
        c = sb.cell(row=rr, column=2 + j, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center")
    sb.row_dimensions[rr].height = 16

sb.freeze_panes = "A5"
sb.auto_filter.ref = f"A4:D{4 + len(karyawan)}"
sb.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_item_eksklusif": "EKS-03 Dasi Kupu Sage",
    "hadiah_koin": 500,
    "item_harapan": [
        {"akun": akun, "meja": meja, "nama": nama, "perlengkapan": perlengkapan}
        for nama, akun, meja, perlengkapan in karyawan
    ],
    "jumlah_siap": JUMLAH_SIAP,
    "kode_tantangan": "M-25",
    "sheets": ["Instruksi", "Checklist Onboarding", "Daftar Sumber"],
    "skor_minimum": 70,
    "slug": "tantangan-mudah-m-25-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri M-25",
    "status_harapan": [
        {"nama": nama, "status": status}
        for (nama, *_), status in zip(karyawan, status_harapan)
    ],
    "tingkat": "Mudah",
    "title": "Tantangan Mudah M-25 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(karyawan)} karyawan, baris {first}..{last}; sel item kosong: {len(KOSONG)} {sorted(KOSONG)}; status harapan: {status_harapan}; jumlah siap: {JUMLAH_SIAP}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
