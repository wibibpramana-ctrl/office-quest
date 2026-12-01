#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-15 Office Quest (xlsx).

Tiga sheet: "Instruksi", "Data Distribusi" (matriks tarif 3 gudang x 8
wilayah + volume + kapasitas + penugasan saat ini), dan "Optimasi"
(Blok 1 biaya 24 kombinasi + Blok 2 penugasan saat ini + Blok 3
penugasan usulan + Blok 4 pembuktian penghematan). Generator juga
menulis meta.json dari data yang sama (satu sumber kebenaran).

Rancangan (diasersi keras di bawah):
- Gudang terdekat BUKAN yang termurah di 4 wilayah (Jawa Barat, Jawa
  Tengah, Bali, Kalimantan) — inti pelajarannya.
- Penugasan usulan referensi = termurah per wilayah (pencarian menyeluruh
  3^8 = 6.561 penugasan) dan MEMENUHI kapasitas, hemat >= 10%.
- Tarif kelipatan 500, volume kelipatan 10 karton, semua biaya kelipatan 1.000.
"""
import itertools
import json
import math
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-15-office-quest.xlsx")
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
money_fmt = "#,##0"

# ---------- Data rancangan ----------
GUDANG = ["Jakarta", "Surabaya", "Medan"]
WILAYAH = ["Jabodetabek", "Jawa Barat", "Jawa Tengah", "Jawa Timur",
           "Bali", "Sumatera Utara", "Sumatera Barat", "Kalimantan"]
VOLUME = {"Jabodetabek": 1200, "Jawa Barat": 900, "Jawa Tengah": 800,
          "Jawa Timur": 1100, "Bali": 400, "Sumatera Utara": 700,
          "Sumatera Barat": 500, "Kalimantan": 600}
TARIF = {
    "Jabodetabek":   {"Jakarta": 8500,  "Surabaya": 14000, "Medan": 18500},
    "Jawa Barat":    {"Jakarta": 13000, "Surabaya": 9500,  "Medan": 17500},
    "Jawa Tengah":   {"Jakarta": 9000,  "Surabaya": 12000, "Medan": 16500},
    "Jawa Timur":    {"Jakarta": 14000, "Surabaya": 8500,  "Medan": 16000},
    "Bali":          {"Jakarta": 11000, "Surabaya": 14500, "Medan": 18000},
    "Sumatera Utara": {"Jakarta": 17500, "Surabaya": 20000, "Medan": 10500},
    "Sumatera Barat": {"Jakarta": 16500, "Surabaya": 18500, "Medan": 11500},
    "Kalimantan":    {"Jakarta": 13500, "Surabaya": 11000, "Medan": 15000},
}
KAPASITAS = {"Jakarta": 2600, "Surabaya": 2800, "Medan": 2200}
SAAT_INI = {"Jabodetabek": "Jakarta", "Jawa Barat": "Jakarta",
            "Jawa Tengah": "Surabaya", "Jawa Timur": "Surabaya",
            "Bali": "Surabaya", "Sumatera Utara": "Medan",
            "Sumatera Barat": "Medan", "Kalimantan": "Medan"}

# ---------- Hitungan rancangan (Fraction) + asersi ----------
def biaya_kombinasi(w, g):
    return VOLUME[w] * TARIF[w][g]

def volume_per_gudang(penugasan):
    return {g: sum(VOLUME[w] for w in WILAYAH if penugasan[w] == g) for g in GUDANG}

def layak(penugasan):
    vg = volume_per_gudang(penugasan)
    return all(vg[g] <= KAPASITAS[g] for g in GUDANG)

def total_biaya(penugasan):
    return sum(biaya_kombinasi(w, penugasan[w]) for w in WILAYAH)

assert all(t % 500 == 0 for w in WILAYAH for t in TARIF[w].values()), "tarif harus kelipatan 500"
assert all(v % 10 == 0 for v in VOLUME.values()), "volume harus kelipatan 10"
assert all(biaya_kombinasi(w, g) % 1000 == 0 for w in WILAYAH for g in GUDANG), "biaya harus kelipatan 1.000"
assert sum(KAPASITAS.values()) >= sum(VOLUME.values()), "total kapasitas harus >= total volume"
assert layak(SAAT_INI), "penugasan saat ini harus memenuhi kapasitas"

lebih_murah = [w for w in WILAYAH if min(TARIF[w], key=TARIF[w].get) != SAAT_INI[w]]
assert len(lebih_murah) >= 3, f"wilayah yang lebih murah dari gudang lain hanya {len(lebih_murah)}"

# Pencarian menyeluruh 3^8 penugasan untuk usulan terbaik yang memenuhi kapasitas.
terbaik = None
for combo in itertools.product(GUDANG, repeat=len(WILAYAH)):
    p = dict(zip(WILAYAH, combo))
    if not layak(p):
        continue
    b = total_biaya(p)
    if terbaik is None or b < terbaik[0]:
        terbaik = (b, p)
biaya_optimum, usulan = terbaik
biaya_saat_ini = total_biaya(SAAT_INI)
penghematan = biaya_saat_ini - biaya_optimum
penghematan_persen = Fraction(penghematan, biaya_saat_ini)
assert penghematan > 0, "usulan harus lebih murah"
assert penghematan_persen >= Fraction(1, 10), f"hemat hanya {penghematan_persen}"
# Usulan optimum harus sama dengan termurah per wilayah (dan layak).
assert usulan == {w: min(TARIF[w], key=TARIF[w].get) for w in WILAYAH}, "optimum bukan min per wilayah"

kombinasi = [{"wilayah": w, "gudang": g, "tarif": TARIF[w][g],
              "volume": VOLUME[w], "biaya": biaya_kombinasi(w, g)}
             for w in WILAYAH for g in GUDANG]
saat_ini_list = [{"wilayah": w, "gudang": SAAT_INI[w],
                  "biaya": biaya_kombinasi(w, SAAT_INI[w]), "volume": VOLUME[w]}
                 for w in WILAYAH]
usulan_list = [{"wilayah": w, "gudang": usulan[w],
                "biaya": biaya_kombinasi(w, usulan[w]), "volume": VOLUME[w]}
               for w in WILAYAH]
vg_saat_ini = volume_per_gudang(SAAT_INI)
vg_usulan = volume_per_gudang(usulan)
status = lambda vg: {g: ("OK" if vg[g] <= KAPASITAS[g] else "Melebihi") for g in GUDANG}

# ---------- Workbook ----------
wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-15 Office Quest"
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
c = ws["A1"]; c.value = "X-15 — Optimasi Biaya Distribusi Nasional"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-15"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Jio"),
    ("Jenis", "Studi Kasus — Logistik / Optimasi"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80, dan biaya usulan harus benar-benar lebih rendah dari biaya saat ini dengan kapasitas tidak dilanggar"),
    ("Perkiraan", "Boleh dikerjakan dengan tabel coba-coba yang rapi; tidak wajib memakai Solver, tapi hasil akhirnya harus terbukti lebih murah."),
]
r = 4
for label, val in info:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    a = ws.cell(row=r, column=1, value=label); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    b = ws.cell(row=r, column=3, value=val); b.font = body_font; b.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 30 if len(val) > 90 else 18
    r += 1

r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Cerita"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Perusahaan mengirim barang dari 3 gudang — Jakarta, Surabaya, dan Medan — ke 8 wilayah di seluruh Indonesia. Selama ini tiap wilayah dilayani gudang terdekat menurut peta. Tapi Jio curiga: biaya per karton rute terdekat itu ternyata paling mahal, karena tarif ekspedisi dan minimum muatan tiap rute berbeda-beda.")
c.font = body_font; c.alignment = wrap
ws.row_dimensions[r].height = 30; ws.row_dimensions[r+1].height = 30
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cData Distribusi\u201d. Di sana ada matriks tarif per karton (3 gudang \u00d7 8 wilayah), volume tiap wilayah per bulan, kapasitas tiap gudang, dan penugasan saat ini (gudang terdekat).",
    "2.  Isi Blok 1 di sheet \u201cOptimasi\u201d: Biaya tiap kombinasi = Tarif per Karton \u00d7 Volume \u2014 contoh untuk Jabodetabek\u2013Jakarta (baris 7): =C7*D7. Ada 24 kombinasi.",
    "3.  Isi Blok 2 \u2014 Penugasan Saat Ini: Biaya Saat Ini tiap wilayah diambil dari Blok 1 sesuai gudang terdekatnya \u2014 contoh untuk Jabodetabek (baris 34): =E7. Lalu Total Biaya Saat Ini = SUM Biaya Saat Ini 8 wilayah \u2014 contoh: =SUM(C34:C41). Periksa Volume per Gudang Saat Ini terhadap Kapasitas \u2014 contoh Jakarta: =SUMIF($B$34:$B$41,\"Jakarta\",$D$34:$D$41) \u2014 dan Status Kapasitas \u2014 contoh: =IF(B45<=C45,\"OK\",\"Melebihi\").",
    "4.  Bandingkan tarif ketiga gudang tiap wilayah di Blok 1 \u2014 gudang terdekat belum tentu termurah. Susun Penugasan Usulan di Blok 3: tulis gudang pilihan tiap wilayah di kolom Gudang Usulan, isi ketiga kolom Biaya per gudang dari Blok 1 \u2014 contoh untuk Jabodetabek (baris 51): Biaya Jakarta =E7, Biaya Surabaya =E8, Biaya Medan =E9 \u2014 lalu Biaya yang Dipilih mengikuti gudang yang ditulis \u2014 contoh: =IF(B51=\"Jakarta\",C51,IF(B51=\"Surabaya\",D51,E51)).",
    "5.  Hitung Total Biaya Usulan = SUM Biaya yang Dipilih \u2014 contoh: =SUM(F51:F58) \u2014 dan Volume per Gudang Usulan \u2014 contoh Jakarta: =SUMIF($B$51:$B$58,\"Jakarta\",$G$51:$G$58) \u2014 lalu periksa Status Kapasitasnya. Pastikan TIDAK ADA gudang yang Melebihi kapasitas.",
    "6.  Isi Blok 4 \u2014 Pembuktian: Penghematan = Total Biaya Saat Ini \u2212 Total Biaya Usulan \u2014 contoh: =C67-C68 \u2014 dan Penghematan % = Penghematan \u00f7 Total Biaya Saat Ini \u2014 contoh: =C69/C67. Penghematan HARUS lebih dari 0.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus, hadiah 15.000 koin diberikan sekali \u2014 dengan syarat biaya usulan benar-benar lebih rendah dan kapasitas tidak dilanggar.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, math.ceil(len(s) / 105) * 15)
    r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning \u2014 24 biaya kombinasi, biaya saat ini dan totalnya, volume dan status kapasitas tiap gudang, penugasan usulan beserta biaya yang dipilih, dan pembuktian penghematan. Biaya usulan harus benar-benar lebih rendah dari biaya saat ini DAN tidak ada gudang yang melebihi kapasitas \u2014 bila salah satu gagal, tantangan ini tidak lulus.")
c.font = small_font; c.alignment = wrap
ws.row_dimensions[r].height = 30; ws.row_dimensions[r+1].height = 30

def judul_sheet(ws, title, subtitle, note, ncols):
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
    last = get_column_letter(ncols)
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]; c.value = title; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]; c.value = subtitle; c.font = sub_font
    c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 18
    ws.merge_cells(f"A3:{last}3")
    c = ws["A3"]; c.value = note
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[3].height = 16

def seksi(ws, row, text, ncols):
    last = get_column_letter(ncols)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 22

def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 30

def data_cell(ws, row, col, value, fill, fmt=None, align="center"):
    c = ws.cell(row=row, column=col, value=value); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal=align)
    if fmt:
        c.number_format = fmt
    return c

def jawab_cell(ws, row, col):
    c = ws.cell(row=row, column=col, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    return c

# ---------- Sheet 2: Data Distribusi ----------
ds = wb.create_sheet("Data Distribusi")
judul_sheet(ds, "Data Distribusi — Tarif, Volume, Kapasitas, dan Penugasan Saat Ini",
            "X-15  •  Optimasi Biaya Distribusi Nasional  •  Pemberi: Jio",
            "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk menghitung sheet \u201cOptimasi\u201d.", 4)
for i, w in enumerate([26, 18, 18, 18], 1):
    ds.column_dimensions[get_column_letter(i)].width = w

seksi(ds, 4, "Tabel 1 — Matriks Tarif per Karton (Rp)", 4)
header_row(ds, 5, ["Wilayah", "Jakarta", "Surabaya", "Medan"])
for idx, w in enumerate(WILAYAH, 1):
    rr = 5 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(ds, rr, 1, w, fill, align="left")
    for j, g in enumerate(GUDANG, 2):
        data_cell(ds, rr, j, TARIF[w][g], fill, fmt=money_fmt)
    ds.row_dimensions[rr].height = 16

seksi(ds, 15, "Tabel 2 — Volume per Wilayah (karton/bulan)", 2)
header_row(ds, 16, ["Wilayah", "Volume (karton/bulan)"])
for idx, w in enumerate(WILAYAH, 1):
    rr = 16 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(ds, rr, 1, w, fill, align="left")
    data_cell(ds, rr, 2, VOLUME[w], fill, fmt=money_fmt)
    ds.row_dimensions[rr].height = 16

seksi(ds, 26, "Tabel 3 — Kapasitas Gudang (karton/bulan)", 2)
header_row(ds, 27, ["Gudang", "Kapasitas (karton/bulan)"])
for idx, g in enumerate(GUDANG, 1):
    rr = 27 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(ds, rr, 1, g, fill, align="left")
    data_cell(ds, rr, 2, KAPASITAS[g], fill, fmt=money_fmt)
    ds.row_dimensions[rr].height = 16

seksi(ds, 32, "Tabel 4 — Penugasan Saat Ini (gudang terdekat menurut peta)", 2)
header_row(ds, 33, ["Wilayah", "Gudang Saat Ini"])
for idx, w in enumerate(WILAYAH, 1):
    rr = 33 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(ds, rr, 1, w, fill, align="left")
    data_cell(ds, rr, 2, SAAT_INI[w], fill, align="left")
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A4"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Optimasi ----------
op = wb.create_sheet("Optimasi")
judul_sheet(op, "Optimasi — Biaya Distribusi Nasional",
            "X-15  •  Optimasi Biaya Distribusi Nasional  •  Pemberi: Jio",
            "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Biaya usulan harus lebih murah dari biaya saat ini dan tidak ada gudang yang melebihi kapasitas.", 7)
for i, w in enumerate([24, 16, 18, 18, 18, 18, 16], 1):
    op.column_dimensions[get_column_letter(i)].width = w

# Blok 1 — Biaya per Kombinasi (baris 7-30)
seksi(op, 5, "Blok 1 — Biaya per Kombinasi Gudang–Wilayah", 5)
header_row(op, 6, ["Wilayah", "Gudang", "Tarif per Karton (Rp)", "Volume (karton)", "Biaya (Rp)"])
for idx, (w, g) in enumerate([(w, g) for w in WILAYAH for g in GUDANG], 1):
    rr = 6 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(op, rr, 1, w, fill, align="left")
    data_cell(op, rr, 2, g, fill, align="left")
    data_cell(op, rr, 3, TARIF[w][g], fill, fmt=money_fmt)
    data_cell(op, rr, 4, VOLUME[w], fill, fmt=money_fmt)
    jawab_cell(op, rr, 5)
    op.row_dimensions[rr].height = 16

# Blok 2 — Penugasan Saat Ini (baris 34-41, total 42, volume gudang 45-47)
seksi(op, 32, "Blok 2 — Penugasan Saat Ini", 4)
header_row(op, 33, ["Wilayah", "Gudang Saat Ini", "Biaya Saat Ini (Rp)", "Volume (karton)"])
for idx, w in enumerate(WILAYAH, 1):
    rr = 33 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(op, rr, 1, w, fill, align="left")
    data_cell(op, rr, 2, SAAT_INI[w], fill, align="left")
    jawab_cell(op, rr, 3)
    data_cell(op, rr, 4, VOLUME[w], fill, fmt=money_fmt)
    op.row_dimensions[rr].height = 16
op.merge_cells("A42:B42")
c = op.cell(row=42, column=1, value="Total Biaya Saat Ini (Rp)"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
op.cell(row=42, column=2).fill = PatternFill("solid", fgColor=CREAM2)
op.cell(row=42, column=2).border = border
op.merge_cells("C42:D42")
jawab_cell(op, 42, 3)
op.cell(row=42, column=4).fill = PatternFill("solid", fgColor=YELLOW)
op.cell(row=42, column=4).border = border
op.row_dimensions[42].height = 18

seksi(op, 43, "Volume per Gudang — Saat Ini", 4)
header_row(op, 44, ["Gudang", "Volume (karton)", "Kapasitas (karton/bulan)", "Status Kapasitas"])
for idx, g in enumerate(GUDANG, 1):
    rr = 44 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(op, rr, 1, g, fill, align="left")
    jawab_cell(op, rr, 2)
    data_cell(op, rr, 3, KAPASITAS[g], fill, fmt=money_fmt)
    jawab_cell(op, rr, 4)
    op.row_dimensions[rr].height = 16

# Blok 3 — Penugasan Usulan (baris 51-58, total 59, volume gudang 62-64)
seksi(op, 49, "Blok 3 — Penugasan Usulan", 7)
header_row(op, 50, ["Wilayah", "Gudang Usulan", "Biaya Jakarta (Rp)", "Biaya Surabaya (Rp)",
                     "Biaya Medan (Rp)", "Biaya yang Dipilih (Rp)", "Volume (karton)"])
for idx, w in enumerate(WILAYAH, 1):
    rr = 50 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(op, rr, 1, w, fill, align="left")
    for col in (2, 3, 4, 5, 6):
        jawab_cell(op, rr, col)
    data_cell(op, rr, 7, VOLUME[w], fill, fmt=money_fmt)
    op.row_dimensions[rr].height = 16
op.merge_cells("A59:E59")
c = op.cell(row=59, column=1, value="Total Biaya Usulan (Rp)"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
for col in (2, 3, 4, 5):
    op.cell(row=59, column=col).fill = PatternFill("solid", fgColor=CREAM2)
    op.cell(row=59, column=col).border = border
op.merge_cells("F59:G59")
jawab_cell(op, 59, 6)
op.cell(row=59, column=7).fill = PatternFill("solid", fgColor=YELLOW)
op.cell(row=59, column=7).border = border
op.row_dimensions[59].height = 18

seksi(op, 60, "Volume per Gudang — Usulan", 4)
header_row(op, 61, ["Gudang", "Volume (karton)", "Kapasitas (karton/bulan)", "Status Kapasitas"])
for idx, g in enumerate(GUDANG, 1):
    rr = 61 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(op, rr, 1, g, fill, align="left")
    jawab_cell(op, rr, 2)
    data_cell(op, rr, 3, KAPASITAS[g], fill, fmt=money_fmt)
    jawab_cell(op, rr, 4)
    op.row_dimensions[rr].height = 16

# Blok 4 — Pembuktian (baris 67-70)
seksi(op, 66, "Blok 4 — Pembuktian Penghematan", 7)
for rr, label, ket in [
        (67, "Total Biaya Saat Ini (Rp)", "Rujukan ke Total Biaya Saat Ini di Blok 2"),
        (68, "Total Biaya Usulan (Rp)", "Rujukan ke Total Biaya Usulan di Blok 3"),
        (69, "Penghematan (Rp)", "Harus lebih dari 0"),
        (70, "Penghematan (%)", "Penghematan \u00f7 Total Biaya Saat Ini")]:
    op.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    c = op.cell(row=rr, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
    op.cell(row=rr, column=2).fill = PatternFill("solid", fgColor=CREAM2)
    op.cell(row=rr, column=2).border = border
    jawab_cell(op, rr, 3)
    op.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=7)
    c = op.cell(row=rr, column=4, value=ket); c.font = small_font
    c.alignment = Alignment(vertical="center", wrap_text=True)
    op.row_dimensions[rr].height = 18

op.freeze_panes = "A4"
op.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-15",
    "sheets": ["Instruksi", "Data Distribusi", "Optimasi"],
    "skor_minimum": 80,
    "slug": "tantangan-ekstra-sulit-x-15-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-15",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-15 Office Quest",
    "type": "spreadsheet",
    "kombinasi_harapan": kombinasi,
    "penugasan_saat_ini": {
        "per_wilayah": saat_ini_list,
        "total_biaya": biaya_saat_ini,
        "volume_per_gudang": vg_saat_ini,
        "status_kapasitas": status(vg_saat_ini),
    },
    "usulan_referensi": {
        "per_wilayah": usulan_list,
        "total_biaya": biaya_optimum,
        "penghematan": penghematan,
        "penghematan_persen": float(penghematan_persen),
        "volume_per_gudang": vg_usulan,
        "status_kapasitas": status(vg_usulan),
    },
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

wb.save(OUT)
print(f"Saved: {OUT}")
print(f"Biaya saat ini: {biaya_saat_ini}; usulan referensi: {biaya_optimum}; "
      f"hemat: {penghematan} ({penghematan_persen} = {float(penghematan_persen)*100:.1f}%)")
print(f"Usulan: {usulan}; volume gudang usulan: {vg_usulan}")
print(f"Wilayah yang lebih murah dari gudang lain: {lebih_murah}")
