#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-02 Office Quest (xlsx)."""
import datetime
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-02-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-02 Office Quest"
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
c = ws["A1"]; c.value = "S-02 — Audit Absensi: Bolos Tanpa Keterangan"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-02"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Audit / Absensi & HR"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Dua langkah: tandai dulu, baru hitung."),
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
c = ws.cell(row=r, column=1, value="Bu Olla curiga ada ketidakhadiran yang tidak tercatat keterangannya. Ia minta daftar absensi 10 karyawan selama dua minggu ini disisir — baris yang bolos tanpa keterangan harus ditandai, lalu dihitung per karyawan.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet \u201cAbsensi\u201d. Di sana ada 100 baris absensi (10 karyawan \u00d7 10 hari kerja, 2\u201313 November 2026), plus kolom \u201cTandai\u201d yang masih kosong.", 28),
    ('2.  Di kolom \u201cTandai\u201d (sel kuning), isi tiap baris dengan rumus IF yang menandai bolos tanpa keterangan \u2014 contoh untuk baris 5: =IF(AND(C5="Tidak Hadir",D5=""),"Bolos tanpa keterangan",""). Salin rumusnya ke semua baris (Excel menyesuaikan nomor barisnya).', 42),
    ("3.  Baris \u201cHadir\u201d tidak pernah ditandai, dan baris \u201cTidak Hadir\u201d yang Keterangannya terisi (Sakit, Izin, atau Cuti) juga tidak ditandai \u2014 hanya \u201cTidak Hadir\u201d dengan Keterangan kosong yang ditandai.", 28),
    ('4.  Di blok \u201cRekap\u201d di bawah tabel, isi tiap baris dengan rumus COUNTIFS yang menghitung \u201cBolos tanpa keterangan\u201d untuk karyawan itu \u2014 contoh untuk baris pertama Rekap (nama di A107): =COUNTIFS($A$5:$A$104,$A107,$E$5:$E$104,"Bolos tanpa keterangan").', 42),
    ("5.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus (tantangan audit menuntut lebih teliti), hadiah 2.500 koin diberikan sekali.", 28),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Tandai \u2014 tiap baris harus \u201cBolos tanpa keterangan\u201d tepat bila Status \u201cTidak Hadir\u201d dan Keterangan kosong, dan kosong bila tidak; serta blok Rekap \u2014 tiap jumlah harus sama dengan hitungan COUNTIFS untuk karyawan itu. Satu baris salah mengurangi skor; syarat lulus skor \u2265 80.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Absensi ----------
ds = wb.create_sheet("Absensi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
widths = [24, 14, 14, 30, 26]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "Absensi — Dua Minggu Terakhir"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "S-02  •  Audit Absensi: Bolos Tanpa Keterangan  •  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Isi kolom \u201cTandai\u201d (kuning) dengan rumus IF \u2014 \u201cTidak Hadir\u201d dan Keterangan kosong berarti \u201cBolos tanpa keterangan\u201d. Lalu isi blok \u201cRekap\u201d di bawah tabel dengan COUNTIFS per karyawan."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Tanggal", "Status", "Keterangan", "Tandai"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# 10 hari kerja: Senin-Jumat, 2-6 dan 9-13 November 2026.
DATES = [datetime.date(2026, 11, d) for d in (2, 3, 4, 5, 6, 9, 10, 11, 12, 13)]
H = "Hadir"; T = "Tidak Hadir"
BOLOS = "Bolos tanpa keterangan"
# Per karyawan: indeks hari (0-9) yang bolos, dan hari yang tidak hadir beralasan.
PLAN = [
    ("Ratna Dewi",    [],        {3: "Izin"}),
    ("Rizal Ramadhan", [6],      {1: "Sakit"}),
    ("Maya Kusuma",   [2, 7],   {5: "Cuti"}),
    ("Yoga Pratama",  [0, 4, 8], {2: "Sakit"}),
    ("Anisa Rahmawati", [1, 3, 6, 9], {5: "Izin"}),
    ("Lina Marlina",  [4],      {0: "Sakit", 8: "Cuti"}),
    ("Sinta Maharani", [5, 9],   {2: "Izin"}),
    ("Agus Setiawan", [],        {1: "Sakit", 7: "Izin"}),
    ("Dedi Kurniawan", [2, 5, 8], {0: "Cuti"}),
    ("Fitri Handayani", [3, 6],  {9: "Sakit"}),
]

tanda_harapan = []
jumlah_bolos_harapan = []
row = 5
for nama, bolos_idx, alasan in PLAN:
    bolos_set = set(bolos_idx)
    jumlah = 0
    for i, tgl in enumerate(DATES):
        if i in bolos_set:
            status, ket, tanda = T, None, BOLOS
            jumlah += 1
        elif i in alasan:
            status, ket, tanda = T, alasan[i], ""
        else:
            status, ket, tanda = H, "Tepat waktu", ""
        fill = PatternFill("solid", fgColor=CREAM) if (row % 2 == 1) else PatternFill("solid", fgColor=WHITE)
        for col, v in enumerate((nama, tgl, status, ket), 1):
            c = ds.cell(row=row, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
            c.alignment = Alignment(vertical="center", horizontal="center" if col in (2, 3) else "left")
        ds.cell(row=row, column=2).number_format = "DD/MM/YYYY"
        # Kolom Tandai: kosong, kuning — diisi pemain dengan IF.
        c = ds.cell(row=row, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        ds.row_dimensions[row].height = 16
        tanda_harapan.append({"nama": nama, "tanggal": tgl.isoformat(), "tanda": tanda})
        row += 1
    jumlah_bolos_harapan.append({"jumlah": jumlah, "nama": nama})

# Blok Rekap: baris 105 kosong pemisah, heading 106, jawaban 107-116.
REKAP_FIRST = 107
ds.merge_cells(start_row=106, start_column=1, end_row=106, end_column=5)
c = ds.cell(row=106, column=1, value="Rekap — Bolos Tanpa Keterangan per Karyawan")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[106].height = 20
for j, (nama, _, _) in enumerate(PLAN):
    rr = REKAP_FIRST + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    c = ds.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 5):
        cc = ds.cell(row=rr, column=col); cc.fill = fill; cc.border = border
    # Sel jawaban: kosong, kuning — diisi pemain dengan COUNTIFS.
    c = ds.cell(row=rr, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = "A4:E104"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "jumlah_bolos_harapan": jumlah_bolos_harapan,
    "kode_tantangan": "S-02",
    "sheets": ["Instruksi", "Absensi"],
    "skor_minimum": 80,
    "slug": "tantangan-sedang-s-02-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-02",
    "tanda_harapan": tanda_harapan,
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-02 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

total_bolos = sum(e["jumlah"] for e in jumlah_bolos_harapan)
print(f"Rows: 100 baris absensi, baris 5..104; Rekap baris {REKAP_FIRST}..{REKAP_FIRST + 9}; total bolos: {total_bolos}")
print("Jumlah bolos per karyawan:", [(e["nama"], e["jumlah"]) for e in jumlah_bolos_harapan])
wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
