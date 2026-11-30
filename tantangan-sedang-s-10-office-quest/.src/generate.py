#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-10 Office Quest (xlsx).

Tiga sheet: "Instruksi", "Transaksi Kas" (40 transaksi, 1 tanpa bon),
dan "Bon" (39 bon, urutan diacak). Generator juga menulis meta.json
dari data yang sama (satu sumber kebenaran).
"""
import datetime
import json
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-10-office-quest.xlsx")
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

D = datetime.date
# (no, tanggal, keterangan, jumlah) — 40 transaksi kas, baris 5..44.
# Semua Jumlah UNIK (kelipatan 1.000) supaya COUNTIF pada kolom Jumlah
# di sheet Bon memberi jawaban yang tidak ambigu.
KAS = [
    (1, D(2026, 11, 2), "Beli ATK", 125000),
    (2, D(2026, 11, 2), "Bensin motor kurir", 50000),
    (3, D(2026, 11, 3), "Konsumsi rapat", 175000),
    (4, D(2026, 11, 3), "Fotokopi dokumen", 45000),
    (5, D(2026, 11, 4), "Beli tinta printer", 210000),
    (6, D(2026, 11, 4), "Parkir tamu", 30000),
    (7, D(2026, 11, 5), "Air mineral galon", 75000),
    (8, D(2026, 11, 5), "Beli kopi dan gula", 85000),
    (9, D(2026, 11, 6), "Ongkir kirim paket", 62000),
    (10, D(2026, 11, 6), "Beli map dan amplop", 40000),
    (11, D(2026, 11, 9), "Servis printer", 350000),
    (12, D(2026, 11, 9), "Konsumsi lembur", 150000),
    (13, D(2026, 11, 10), "Beli lampu ruangan", 95000),
    (14, D(2026, 11, 10), "Pulsa internet kantor", 250000),
    (15, D(2026, 11, 11), "Beli sabun dan tisu", 60000),
    (16, D(2026, 11, 11), "Taksi dinas", 120000),
    (17, D(2026, 11, 12), "Beli kabel dan colokan", 88000),
    (18, D(2026, 11, 12), "Cetak spanduk", 275000),
    (19, D(2026, 11, 13), "Beli tanaman hias", 135000),
    (20, D(2026, 11, 13), "Konsumsi rapat klien", 220000),
    (21, D(2026, 11, 16), "Beli baterai dan lampu", 70000),
    (22, D(2026, 11, 16), "Ongkir kirim dokumen", 35000),
    (23, D(2026, 11, 17), "Servis AC kantor", 325000),
    (24, D(2026, 11, 18), "Beli kertas A4", 180000),
    (25, D(2026, 11, 18), "Bensin motor kurir", 55000),
    (26, D(2026, 11, 19), "Beli mug dan piring", 110000),
    (27, D(2026, 11, 19), "Fotokopi laporan", 48000),
    (28, D(2026, 11, 20), "Beli kursi lipat", 420000),
    (29, D(2026, 11, 20), "Konsumsi acara kantor", 310000),
    (30, D(2026, 11, 23), "Beli pembersih lantai", 65000),
    (31, D(2026, 11, 23), "Servis kipas angin", 140000),
    (32, D(2026, 11, 24), "Beli pulpen dan pensil", 52000),
    (33, D(2026, 11, 24), "Ongkir kirim paket", 78000),
    (34, D(2026, 11, 25), "Beli jam dinding", 90000),
    (35, D(2026, 11, 25), "Konsumsi rapat", 165000),
    (36, D(2026, 11, 26), "Beli karpet kecil", 230000),
    (37, D(2026, 11, 26), "Bensin motor kurir", 58000),
    (38, D(2026, 11, 27), "Beli rak arsip", 380000),
    (39, D(2026, 11, 27), "Servis dispenser", 105000),
    (40, D(2026, 11, 30), "Beli kalender meja", 42000),
]
# No transaksi yang bonnya hilang: tepat satu.
HILANG_NO = 23
# Bon: semua transaksi kas kecuali yang hilang, urutan diacak (seed tetap).
BON = [row for row in KAS if row[0] != HILANG_NO]
random.Random(11).shuffle(BON)

KAS_FIRST, KAS_LAST = 5, 4 + len(KAS)          # 5..44
BON_FIRST, BON_LAST = 5, 4 + len(BON)          # 5..43
REKAP_FIRST = KAS_LAST + 3                     # 47 (baris 45 pemisah, 46 heading)

wb = Workbook()
wb.properties.title = "Tantangan Sedang S-10 Office Quest"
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
c = ws["A1"]; c.value = "S-10 — Bon yang Hilang"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-10"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Dito"),
    ("Jenis", "Audit / Keuangan & Anggaran"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Boleh memakai VLOOKUP atau penandaan manual; yang dinilai temuan akhirnya."),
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
c = ws.cell(row=r, column=1, value="Total kas dan total bon tidak cocok — selisihnya satu transaksi. Dito yakin ada bon yang belum tercatat. Bantu Dito menemukan transaksi yang bonnya hilang.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet \u201cTransaksi Kas\u201d. Di sana ada 40 transaksi kas kecil bulan November 2026 (No, Tanggal, Keterangan, Jumlah). Buka juga sheet \u201cBon\u201d: 39 bon yang sudah tercatat \u2014 urutannya berbeda dari Transaksi Kas, jadi cocokkan berdasarkan isi, bukan posisi baris.", 42),
    ("2.  Isi kolom \u201cAda Bon?\u201d (kuning) dengan rumus yang memeriksa tiap transaksi kas di sheet \u201cBon\u201d \u2014 contoh untuk baris pertama: =IF(COUNTIF(Bon!$D$5:$D$43,D5)>0,\"Ada\",\"Hilang\"). Rumus ini memeriksa apakah Jumlah transaksi itu ada di daftar Bon. Jumlah tiap transaksi berbeda-beda di file ini, jadi mencocokkan dari kolom Jumlah sudah cukup. Tulis \u201cAda\u201d bila bonnya ada, \u201cHilang\u201d bila tidak ada.", 56),
    ("3.  Di blok \u201cRekap\u201d di bawah tabel Transaksi Kas, isi \u201cTotal Kas\u201d dengan =SUM(D5:D44) dan \u201cTotal Bon\u201d dengan =SUM(Bon!D5:D43).", 28),
    ("4.  Isi \u201cNilai Transaksi yang Hilang\u201d dengan nilai Jumlah dari transaksi yang ditandai \u201cHilang\u201d \u2014 boleh diketik angkanya, boleh juga dengan rumus. Hanya ada SATU transaksi yang hilang, dan selisih Total Kas \u2212 Total Bon harus sama dengan nilai itu \u2014 pakai ini untuk memeriksa jawabanmu.", 42),
    ("5.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus (tantangan audit menuntut lebih teliti), hadiah 2.500 koin diberikan sekali.", 28),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom \u201cAda Bon?\u201d \u2014 tepat satu baris \u201cHilang\u201d dan sisanya \u201cAda\u201d; serta blok Rekap \u2014 Total Kas, Total Bon, dan Nilai Transaksi yang Hilang harus sama dengan hitungan yang benar. Satu baris salah menandai mengurangi skor; syarat lulus skor \u2265 80.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Transaksi Kas ----------
ds = wb.create_sheet("Transaksi Kas")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
widths = [6, 14, 34, 18, 14]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "Transaksi Kas — November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "S-10  •  Bon yang Hilang  •  Pemberi: Dito"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Isi kolom \u201cAda Bon?\u201d (kuning) dengan rumus yang memeriksa tiap transaksi di sheet \u201cBon\u201d, lalu isi blok \u201cRekap\u201d di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No", "Tanggal", "Keterangan", "Jumlah (Rp)", "Ada Bon?"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

for idx, (no, tgl, ket, jumlah) in enumerate(KAS, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=no); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=2, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "DD/MM/YYYY"; c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=3, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ds.cell(row=rr, column=4, value=jumlah); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    # Kolom "Ada Bon?": kosong, kuning — diisi pemain dengan rumus.
    c = ds.cell(row=rr, column=5, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    ds.row_dimensions[rr].height = 16

# Blok Rekap: baris 45 kosong pemisah, heading 46, jawaban 47-49.
ds.merge_cells(start_row=KAS_LAST + 2, start_column=1, end_row=KAS_LAST + 2, end_column=5)
c = ds.cell(row=KAS_LAST + 2, column=1, value="Rekap — Kas vs Bon")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[KAS_LAST + 2].height = 20
for j, label in enumerate(["Total Kas", "Total Bon", "Nilai Transaksi yang Hilang"]):
    rr = REKAP_FIRST + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    c = ds.cell(row=rr, column=1, value=label); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 5):
        cc = ds.cell(row=rr, column=col); cc.fill = fill; cc.border = border
    # Sel jawaban: kosong, kuning — diisi pemain dengan SUM / nilai.
    c = ds.cell(row=rr, column=5, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    c.alignment = Alignment(vertical="center", horizontal="right")
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:E{KAS_LAST}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Bon ----------
sb = wb.create_sheet("Bon")
sb.sheet_properties.pageSetUpPr.fitToPage = True
sb.page_setup.orientation = "landscape"; sb.page_setup.paperSize = sb.PAPERSIZE_A4
sb.page_setup.fitToWidth = 1; sb.page_setup.fitToHeight = 0
sb.print_title_rows = "1:4"
for i, w in enumerate([10, 14, 34, 18], 1):
    sb.column_dimensions[get_column_letter(i)].width = w

sb.merge_cells("A1:D1")
c = sb["A1"]; c.value = "Bon — Daftar Bon yang Tercatat"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
sb.row_dimensions[1].height = 30
sb.merge_cells("A2:D2")
c = sb["A2"]; c.value = "S-10  •  39 bon  •  Sumber: Dito"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
sb.row_dimensions[2].height = 18
sb.merge_cells("A3:D3")
c = sb["A3"]; c.value = "Daftar ini berisi bon yang sudah tercatat. Urutannya sengaja berbeda dari Transaksi Kas \u2014 cocokkan berdasarkan isi (Tanggal, Keterangan, Jumlah), bukan posisi baris."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
sb.row_dimensions[3].height = 16

for i, h in enumerate(["No Bon", "Tanggal", "Keterangan", "Jumlah (Rp)"], 1):
    c = sb.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
sb.row_dimensions[4].height = 22

for idx, (no, tgl, ket, jumlah) in enumerate(BON, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = sb.cell(row=rr, column=1, value=f"B-{idx:03d}"); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = sb.cell(row=rr, column=2, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "DD/MM/YYYY"; c.alignment = Alignment(vertical="center", horizontal="center")
    c = sb.cell(row=rr, column=3, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = sb.cell(row=rr, column=4, value=jumlah); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    sb.row_dimensions[rr].height = 16

sb.freeze_panes = "A5"
sb.auto_filter.ref = f"A4:D{BON_LAST}"
sb.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
bon_keys = {(tgl, ket, jumlah) for _, tgl, ket, jumlah in BON}
tanda = []
for no, tgl, ket, jumlah in KAS:
    tanda.append({"no": no, "tanda": "Ada" if (tgl, ket, jumlah) in bon_keys else "Hilang"})
hilang = [row for row in KAS if row[0] == HILANG_NO][0]
total_kas = sum(j for _, _, _, j in KAS)
total_bon = sum(j for _, _, _, j in BON)
meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-10",
    "nilai_transaksi_hilang": hilang[3],
    "sheets": ["Instruksi", "Transaksi Kas", "Bon"],
    "skor_minimum": 80,
    "slug": "tantangan-sedang-s-10-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-10",
    "tanda_harapan": tanda,
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-10 Office Quest",
    "total_bon": total_bon,
    "total_kas": total_kas,
    "transaksi_hilang": {
        "jumlah": hilang[3],
        "keterangan": hilang[2],
        "no": hilang[0],
        "tanggal": hilang[1].isoformat(),
    },
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(KAS)} transaksi kas, baris {KAS_FIRST}..{KAS_LAST}; {len(BON)} bon, baris {BON_FIRST}..{BON_LAST}; hilang: No {HILANG_NO} ({hilang[2]}, {hilang[3]})")
print(f"Total Kas: {total_kas}; Total Bon: {total_bon}; selisih: {total_kas - total_bon}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
