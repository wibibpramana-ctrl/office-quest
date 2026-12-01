#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-11 Office Quest (xlsx).

Pola batch M-02/M-03/M-04 (palet Forest Cream, subjudul "Status: DRAFT",
sheet Instruksi 7 baris info, sel jawaban kuning kosong, 0 rumus terisi).
Generator sekaligus menulis meta.json dari data yang sama (satu sumber
kebenaran) — pola yang sama dipakai M-09/M-13/U-11/X-06.
"""
import json
import os
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-11-office-quest.xlsx")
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
MONEY = "#,##0"

# ---------- Data ----------
# nama, slug, volume, jam TK/unit, jam mesin/unit, setup, inspeksi,
# pengemasan (unit), material (kg), bahan/unit, upah/unit, harga jual/unit
PRODUK = [
    ("Kopi Sachet",            "kopi_sachet",            20000, Fraction(1, 4),  Fraction(1, 10),  40,  40, 20000, 25000,  5000,  2000, 12500),
    ("Kopi Premium Kaleng",    "kopi_premium_kaleng",     2000, Fraction(1),     Fraction(1, 2),  160, 200,  2000,  6000, 25000, 10000, 55000),
    ("Teh Celup Kotak",        "teh_celup_kotak",         15000, Fraction(3, 10), Fraction(1, 10),  60,  90, 15000, 30000,  4000,  2500, 11000),
    ("Biskuit Kaleng Premium", "biskuit_kaleng_premium",  5000, Fraction(1, 2),  Fraction(2, 5),  120, 120,  5000, 25000, 18000,  8000, 48000),
    ("Gula Pasir 1 kg",        "gula_pasir_1kg",          10000, Fraction(1, 5),  Fraction(1, 10),  40,  50, 10000, 40000,  6000,  2000, 13000),
    ("Susu UHT 1 L",           "susu_uht_1l",             8000, Fraction(1, 2),  Fraction(3, 10),  80, 100,  8000, 24000, 12000,  5000, 32000),
]
AKTIVITAS = [
    # nama, slug, pool, satuan
    ("Setup Mesin",          "setup_mesin",          150_000_000, "kali"),
    ("Inspeksi",             "inspeksi",             120_000_000, "kali"),
    ("Pengemasan",           "pengemasan",           180_000_000, "unit"),
    ("Penanganan Material",  "penanganan_material",  150_000_000, "kg"),
]
TOTAL_OVERHEAD = sum(a[2] for a in AKTIVITAS)

# ---------- Hitung jawaban harapan (Fraction) ----------
tot_pemicu = {
    "setup_mesin": sum(p[5] for p in PRODUK),
    "inspeksi": sum(p[6] for p in PRODUK),
    "pengemasan": sum(p[7] for p in PRODUK),
    "penanganan_material": sum(p[8] for p in PRODUK),
}
tot_jam_tk = sum(Fraction(p[2]) * p[3] for p in PRODUK)
tarif = {a[1]: Fraction(a[2], tot_pemicu[a[1]]) for a in AKTIVITAS}
tarif_lama = Fraction(TOTAL_OVERHEAD, tot_jam_tk)

tarif_harapan = {}
for nama, slug, pool, satuan in AKTIVITAS:
    assert tarif[slug].denominator == 1, f"tarif {slug} tidak bulat: {tarif[slug]}"
    tarif_harapan[slug] = {"nama": nama, "pool": pool, "satuan": satuan,
                           "total_pemicu": tot_pemicu[slug], "tarif": int(tarif[slug])}
assert tarif_lama.denominator == 1, f"tarif lama tidak bulat: {tarif_lama}"

produk_harapan = {}
total_abc = Fraction(0)
for nama, slug, vol, tk, mesin, setup, insp, kemas, mat, bahan, upah, jual in PRODUK:
    oh = {"setup_mesin": tarif["setup_mesin"] * setup,
          "inspeksi": tarif["inspeksi"] * insp,
          "pengemasan": tarif["pengemasan"] * kemas,
          "penanganan_material": tarif["penanganan_material"] * mat}
    tot_oh = sum(oh.values())
    hpp_abc = bahan + upah + tot_oh / vol
    hpp_lama = bahan + upah + tarif_lama * tk
    assert hpp_abc.denominator == 1, f"HPP ABC {slug} tidak bulat: {hpp_abc}"
    assert hpp_lama.denominator == 1, f"HPP lama {slug} tidak bulat: {hpp_lama}"
    total_abc += tot_oh
    produk_harapan[slug] = {
        "nama": nama,
        "overhead_setup": int(oh["setup_mesin"]),
        "overhead_inspeksi": int(oh["inspeksi"]),
        "overhead_pengemasan": int(oh["pengemasan"]),
        "overhead_material": int(oh["penanganan_material"]),
        "total_overhead": int(tot_oh),
        "hpp_abc": int(hpp_abc),
        "hpp_lama": int(hpp_lama),
        "selisih": int(hpp_abc - hpp_lama),
        "status": "Rugi" if jual < hpp_abc else "Untung",
    }
# Invarian rancangan (inti pelajaran + pembuktian).
assert total_abc == TOTAL_OVERHEAD, f"pembuktian gagal: {total_abc} != {TOTAL_OVERHEAD}"
assert sum(1 for v in produk_harapan.values() if v["status"] == "Rugi") >= 2, "kurang dari 2 produk Rugi"
assert produk_harapan["kopi_sachet"]["selisih"] < 0, "produk sederhana harus HPP lama > HPP ABC"
assert produk_harapan["kopi_premium_kaleng"]["selisih"] > 0, "produk rumit harus HPP lama < HPP ABC"

meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-11",
    "pembuktian": {"selisih": 0, "total_overhead_abc": int(total_abc),
                   "total_overhead_pool": TOTAL_OVERHEAD},
    "produk_harapan": produk_harapan,
    "sheets": ["Instruksi", "Data Produksi & Overhead", "Perhitungan ABC"],
    "skor_minimum": 85,
    "slug": "tantangan-ekstra-sulit-x-11-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-11",
    "tarif_harapan": tarif_harapan,
    "tarif_lama": int(tarif_lama),
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-11 Office Quest",
    "total_jam_tenaga_kerja": int(tot_jam_tk),
    "type": "spreadsheet",
}

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-11 Office Quest"
wb.properties.creator = "Office Quest"


def judul_sheet(ws, judul, subjudul, nkol):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=nkol)
    c = ws["A1"]; c.value = judul; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=nkol)
    c = ws["A2"]; c.value = subjudul; c.font = sub_font
    c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 18


def header_bar(ws, row, headers, widths):
    for i, (h, w) in enumerate(zip(headers, widths), 1):
        ws.column_dimensions[get_column_letter(i)].width = w
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 32


def section(ws, row, teks, nkol):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=nkol)
    c = ws.cell(row=row, column=1, value=teks)
    c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
    ws.row_dimensions[row].height = 20


def sel_kuning(ws, row, col):
    c = ws.cell(row=row, column=col, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    return c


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
c = ws["A1"]; c.value = "X-11 — Harga Pokok Berbasis Aktivitas di Pabrik Empat Departemen"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-11"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Dito"),
    ("Jenis", "Studi Kasus — Activity-Based Costing"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 85"),
    ("Perkiraan", "Perbandingan metode lama vs ABC adalah inti pelajaran kasus ini."),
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
c = ws.cell(row=r, column=1, value="Pabrik menghitung harga pokok semua produk dengan satu tarif overhead berdasarkan jam tenaga kerja. Akibatnya produk sederhana terlihat mahal dan produk rumit terlihat murah — dan harga jual keduanya jadi salah. Dito minta harga pokok dihitung ulang dengan metode ABC (Activity-Based Costing) supaya tiap produk menanggung overhead sesuai aktivitas yang benar-benar dipakainya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cData Produksi & Overhead\u201d. Di sana ada data 6 produk (volume, jam tenaga kerja, jumlah setup, jumlah inspeksi, pengemasan, material) dan 4 pool overhead. Kolom Jam Mesin hanya data pendukung — tidak dipakai dalam perhitungan ABC maupun metode lama.",
    "2.  Isi Blok 1 di sheet \u201cPerhitungan ABC\u201d: Total Pemicu tiap aktivitas = jumlah pemicu 6 produk — contoh untuk setup: =SUM('Data Produksi & Overhead'!E6:E11). Lalu Tarif per Pemicu = Total Biaya Pool \u00f7 Total Pemicu — contoh untuk setup: =B6/C6.",
    "3.  Isi Blok 2: Overhead per aktivitas tiap produk = Tarif \u00d7 jumlah pemicu produk itu — contoh Overhead Setup baris 13: ='Data Produksi & Overhead'!E6*$E$6; Overhead Inspeksi: ='Data Produksi & Overhead'!F6*$E$7; Overhead Pengemasan: ='Data Produksi & Overhead'!G6*$E$8; Overhead Material: ='Data Produksi & Overhead'!H6*$E$9. Lalu Total Overhead ABC = jumlah keempat overhead — contoh: =SUM(E13:H13).",
    "4.  Hitung HPP per Unit ABC = Biaya Bahan per Unit + Upah Langsung per Unit + (Total Overhead ABC \u00f7 Volume) — contoh baris 13: =C13+D13+I13/B13.",
    "5.  Hitung HPP per Unit Metode Lama = Biaya Bahan per Unit + Upah Langsung per Unit + (Tarif Lama \u00d7 Jam TK per Unit) — contoh baris 13: =C13+D13+'Data Produksi & Overhead'!$B$22*'Data Produksi & Overhead'!C6. Tarif lama Rp30.000 per jam tenaga kerja ada di sheet Data (baris 22).",
    "6.  Isi Selisih = HPP ABC \u2212 HPP Lama — contoh: =J13-K13 — dan Status — contoh: =IF(M13<J13,\"Rugi\",\"Untung\"). \u201cRugi\u201d bila Harga Jual lebih kecil dari HPP ABC, \u201cUntung\u201d bila tidak.",
    "7.  Isi Blok 3 — Pembuktian: Total Overhead ABC yang dialokasikan = SUM Total Overhead ABC 6 produk — contoh: =SUM(I13:I18) — lalu Selisih = dialokasikan \u2212 Total Overhead pool — contoh: =B21-B22. Selisih HARUS 0; bila tidak 0, ada tarif atau alokasi yang salah. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 85 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 56; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning — tarif 4 aktivitas, HPP ABC dan HPP Lama tiap produk, Selisih, Status, dan Pembuktian. Perhatikan: produk sederhana (volume besar, sedikit setup/inspeksi) biasanya HPP Lamanya lebih tinggi dari HPP ABC-nya, sedangkan produk rumit (volume kecil, banyak setup/inspeksi) biasanya sebaliknya. Satu sel salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Produksi & Overhead ----------
ds = wb.create_sheet("Data Produksi & Overhead")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:5"
judul_sheet(ds, "Data Produksi & Overhead — Tahun 2026",
            "X-11  •  Harga Pokok Berbasis Aktivitas di Pabrik Empat Departemen  •  Pemberi: Dito", 11)
ds.merge_cells("A3:K3")
c = ds["A3"]; c.value = "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk menghitung sheet \u201cPerhitungan ABC\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

section(ds, 4, "Tabel 1 — Data Produksi 6 Produk", 11)
headers1 = ["Produk", "Volume Produksi (unit/tahun)", "Jam Tenaga Kerja per Unit",
            "Jam Mesin per Unit", "Jumlah Setup (kali)", "Jumlah Inspeksi (kali)",
            "Jumlah Pengemasan (unit)", "Material Ditangani (kg)",
            "Biaya Bahan per Unit (Rp)", "Upah Langsung per Unit (Rp)", "Harga Jual per Unit (Rp)"]
widths1 = [26, 16, 14, 13, 13, 14, 16, 15, 16, 16, 15]
header_bar(ds, 5, headers1, widths1)
for idx, p in enumerate(PRODUK, 1):
    rr = 5 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    vals = [p[0], p[2], float(p[3]), float(p[4]), p[5], p[6], p[7], p[8], p[9], p[10], p[11]]
    for col, v in enumerate(vals, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        if col in (2, 5, 6, 7, 8, 9, 10, 11):
            c.number_format = MONEY
        elif col in (3, 4):
            c.number_format = "0.00"
    ds.row_dimensions[rr].height = 16

section(ds, 13, "Tabel 2 — Pool Overhead per Aktivitas", 11)
headers2 = ["Aktivitas", "Total Biaya Pool (Rp)", "Pemicu Biaya", "Satuan"]
widths2 = [26, 22, 22, 12]
header_bar(ds, 14, headers2, widths2)
for idx, (nama, slug, pool, satuan) in enumerate(AKTIVITAS, 1):
    rr = 14 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    pemicu = {"setup_mesin": "Jumlah setup", "inspeksi": "Jumlah inspeksi",
              "pengemasan": "Unit dikemas", "penanganan_material": "Material ditangani"}[slug]
    for col, v in enumerate((nama, pool, pemicu, satuan), 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        if col == 2:
            c.number_format = MONEY
    ds.row_dimensions[rr].height = 16
rr = 19
c = ds.cell(row=rr, column=1, value="Total Overhead"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
c = ds.cell(row=rr, column=2, value=TOTAL_OVERHEAD); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.number_format = MONEY
c.alignment = Alignment(vertical="center", horizontal="center")
ds.merge_cells("C19:D19")
c = ds.cell(row=rr, column=3, value="Jumlah keempat pool di atas"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
c.alignment = Alignment(vertical="center")
ds.row_dimensions[rr].height = 16

section(ds, 21, "Tarif Overhead Metode Lama", 11)
c = ds.cell(row=22, column=1, value="Tarif overhead lama (Rp per jam tenaga kerja)")
c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
c.alignment = Alignment(vertical="center", wrap_text=True)
c = ds.cell(row=22, column=2, value=int(tarif_lama)); c.font = body_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.number_format = MONEY
c.alignment = Alignment(vertical="center", horizontal="center")
ds.merge_cells("C22:K22")
c = ds.cell(row=22, column=3, value="Total Overhead Rp600.000.000 \u00f7 Total Jam Tenaga Kerja 20.000 jam")
c.font = small_font; c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[22].height = 18
ds.freeze_panes = "A6"

# ---------- Sheet 3: Perhitungan ABC ----------
ab = wb.create_sheet("Perhitungan ABC")
ab.sheet_properties.pageSetUpPr.fitToPage = True
ab.page_setup.orientation = "landscape"; ab.page_setup.paperSize = ab.PAPERSIZE_A4
ab.page_setup.fitToWidth = 1; ab.page_setup.fitToHeight = 1
ab.print_title_rows = "1:5"
judul_sheet(ab, "Perhitungan ABC — Harga Pokok Berbasis Aktivitas",
            "X-11  •  Harga Pokok Berbasis Aktivitas di Pabrik Empat Departemen  •  Pemberi: Dito", 14)
ab.merge_cells("A3:N3")
c = ab["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Blok Pembuktian harus 0 — bila tidak 0, ada tarif atau alokasi yang salah."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ab.row_dimensions[3].height = 16

section(ab, 4, "Blok 1 — Tarif per Aktivitas", 14)
headers_b1 = ["Aktivitas", "Total Biaya Pool (Rp)", "Total Pemicu", "Satuan", "Tarif per Pemicu (Rp)"]
widths_b1 = [26, 20, 14, 10, 20]
header_bar(ab, 5, headers_b1, widths_b1)
for idx, (nama, slug, pool, satuan) in enumerate(AKTIVITAS, 1):
    rr = 5 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ab.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c = ab.cell(row=rr, column=2, value=pool); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = MONEY; c.alignment = Alignment(vertical="center", horizontal="center")
    sel_kuning(ab, rr, 3)
    c = ab.cell(row=rr, column=4, value=satuan); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    sel_kuning(ab, rr, 5)
    ab.row_dimensions[rr].height = 16

section(ab, 11, "Blok 2 — HPP per Produk", 14)
headers_b2 = ["Produk", "Volume (unit)", "Biaya Bahan per Unit (Rp)", "Upah Langsung per Unit (Rp)",
              "Overhead Setup (Rp)", "Overhead Inspeksi (Rp)", "Overhead Pengemasan (Rp)",
              "Overhead Material (Rp)", "Total Overhead ABC (Rp)", "HPP per Unit ABC (Rp)",
              "HPP per Unit Metode Lama (Rp)", "Selisih ABC \u2212 Lama (Rp)",
              "Harga Jual per Unit (Rp)", "Status"]
widths_b2 = [26, 13, 16, 16, 15, 15, 16, 16, 16, 15, 16, 15, 15, 10]
header_bar(ab, 12, headers_b2, widths_b2)
for idx, p in enumerate(PRODUK, 1):
    rr = 12 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    terisi = {1: p[0], 2: p[2], 3: p[9], 4: p[10], 13: p[11]}
    for col, v in terisi.items():
        c = ab.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        if col in (2, 3, 4, 13):
            c.number_format = MONEY
    for col in (5, 6, 7, 8, 9, 10, 11, 12, 14):
        sel_kuning(ab, rr, col)
    ab.row_dimensions[rr].height = 16

section(ab, 20, "Blok 3 — Pembuktian", 14)
c = ab.cell(row=21, column=1, value="Total Overhead ABC yang dialokasikan (Rp)")
c.font = label_font; c.alignment = Alignment(vertical="center", wrap_text=True)
sel_kuning(ab, 21, 2)
c = ab.cell(row=22, column=1, value="Total Overhead (pool) (Rp)")
c.font = label_font; c.alignment = Alignment(vertical="center")
c = ab.cell(row=22, column=2, value=TOTAL_OVERHEAD); c.font = body_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.number_format = MONEY
c.alignment = Alignment(vertical="center", horizontal="center")
c = ab.cell(row=23, column=1, value="Selisih (Rp) — HARUS 0")
c.font = label_font; c.alignment = Alignment(vertical="center")
sel_kuning(ab, 23, 2)
for rr in (21, 22, 23):
    ab.row_dimensions[rr].height = 18
ab.freeze_panes = "A13"

with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
print("Tarif:", {k: int(v) for k, v in tarif.items()}, "| Tarif lama:", int(tarif_lama))
print("HPP ABC/Lama:", {k: (v["hpp_abc"], v["hpp_lama"], v["status"]) for k, v in produk_harapan.items()})
print("Pembuktian: total ABC", int(total_abc), "= pool", TOTAL_OVERHEAD, "selisih 0")
