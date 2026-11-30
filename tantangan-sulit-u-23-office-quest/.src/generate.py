#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-23 Office Quest (xlsx).

Dua sheet: "Instruksi" dan "Profitabilitas Menu" (24 menu restoran +
blok Rekap + blok Usulan di bawah tabel). Generator juga menulis
meta.json dari data yang sama (satu sumber kebenaran).
"""
import json
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-23-office-quest.xlsx")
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
pct_fmt = "0%"

# ---------- Data rancangan ----------
# (menu, kategori, harga jual, food cost per porsi, jumlah terjual sebulan)
# Margin % semuanya persen bulat; kuadran 6/6/6/6; tepat 1 menu di 40%
# (Nasi Goreng Spesial); tepat 1 menu bermargin negatif (Nasi Uduk Ayam);
# menu terlaris (Nasi Ayam Geprek, 320) di Laris-Margin Kecil.
MENU = [
    ("Nasi Goreng Spesial", "Makanan Utama", 25000, 15000, 180),
    ("Nasi Ayam Geprek", "Makanan Utama", 20000, 16000, 320),
    ("Steak Daging Sapi", "Makanan Utama", 60000, 30000, 45),
    ("Nasi Uduk Ayam", "Makanan Utama", 20000, 25000, 40),
    ("Ayam Bakar Madu", "Makanan Utama", 30000, 15000, 150),
    ("Sate Ayam", "Makanan Utama", 25000, 20000, 250),
    ("Salmon Panggang", "Makanan Utama", 55000, 22000, 30),
    ("Bakso Urat", "Makanan Utama", 20000, 16000, 80),
    ("Es Teh Manis", "Minuman", 10000, 4000, 220),
    ("Soto Ayam", "Makanan Utama", 20000, 14000, 210),
    ("Es Kopi Susu Gula Aren", "Minuman", 18000, 9000, 90),
    ("Gado-Gado", "Makanan Utama", 15000, 12000, 85),
    ("Pisang Goreng Cokelat", "Camilan", 15000, 6000, 135),
    ("Jus Alpukat", "Minuman", 15000, 10500, 160),
    ("Puding Cokelat", "Penutup", 12000, 6000, 70),
    ("Es Jeruk Peras", "Minuman", 8000, 6000, 95),
    ("Mie Goreng Jawa", "Makanan Utama", 20000, 9000, 130),
    ("Kentang Goreng", "Camilan", 12000, 9000, 280),
    ("Sup Buntut", "Makanan Utama", 45000, 18000, 55),
    ("Roti Bakar Cokelat", "Camilan", 10000, 8000, 75),
    ("Kopi Tubruk", "Minuman", 15000, 6000, 190),
    ("Teh Tarik", "Minuman", 20000, 13000, 110),
    ("Salad Buah", "Penutup", 20000, 11000, 60),
    ("Bubur Ayam", "Makanan Utama", 12000, 9000, 55),
]
assert len(MENU) == 24, "harus tepat 24 menu"
assert len({m[0] for m in MENU}) == 24, "nama menu harus unik"
for nama, kat, harga, fc, terjual in MENU:
    assert harga % 500 == 0 and fc % 500 == 0, (nama, harga, fc)
    assert terjual >= 0, nama

KUADRAN = [
    "Laris–Margin Besar",
    "Laris–Margin Kecil",
    "Sepi–Margin Besar",
    "Sepi–Margin Kecil",
]


def hitung_kuadran(terjual, margin_persen):
    laris = "Laris" if terjual >= 100 else "Sepi"
    besar = "Margin Besar" if margin_persen >= Fraction(2, 5) else "Margin Kecil"
    return f"{laris}–{besar}"


# ---------- Jawaban harapan (dihitung dari data yang sama) ----------
menu_harapan = []
total_margin = 0
jumlah_kuadran = {k: 0 for k in KUADRAN}
for nama, kat, harga, fc, terjual in MENU:
    margin = harga - fc
    persen = Fraction(margin, harga)
    assert (persen * 100).denominator == 1, (nama, persen)
    tm = margin * terjual
    kuadran = hitung_kuadran(terjual, persen)
    menu_harapan.append({
        "menu": nama,
        "kategori": kat,
        "harga_jual": harga,
        "food_cost": fc,
        "jumlah_terjual": terjual,
        "margin_per_porsi": margin,
        "margin_persen": float(persen),
        "total_margin": tm,
        "kuadran": kuadran,
    })
    total_margin += tm
    jumlah_kuadran[kuadran] += 1

# Asersi rancangan (gagal keras bila angka melanggar syarat tugas).
assert all(v >= 3 for v in jumlah_kuadran.values()), jumlah_kuadran
assert sum(1 for e in menu_harapan if e["margin_persen"] == 0.4) == 1, "tepat 1 menu di 40%"
negatif = [e for e in menu_harapan if e["margin_per_porsi"] < 0]
assert len(negatif) == 1, negatif
assert negatif[0]["kuadran"] == "Sepi–Margin Kecil", negatif
terlaris = max(menu_harapan, key=lambda e: e["jumlah_terjual"])
assert terlaris["menu"] == "Nasi Ayam Geprek", terlaris
assert terlaris["kuadran"] == "Laris–Margin Kecil", terlaris
assert len({e["total_margin"] for e in menu_harapan}) == 24, "total margin harus berbeda"

sepi_kecil = [e for e in menu_harapan if e["kuadran"] == "Sepi–Margin Kecil"]
sepi_kecil.sort(key=lambda e: e["total_margin"])
usulan_harapan = [e["menu"] for e in sepi_kecil[:3]]
assert negatif[0]["menu"] in usulan_harapan, "usulan harus memuat menu bermargin negatif"

# ---------- Workbook ----------
wb = Workbook()
wb.properties.title = "Tantangan Sulit U-23 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, chars_per_line=120, line_h=15, min_h=18):
    lines = max(1, -(-len(teks) // chars_per_line))
    return max(min_h, lines * line_h)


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
c = ws["A1"]; c.value = "U-23 — Profitabilitas Menu Restoran"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-23"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Miko"),
    ("Jenis", "Analisis — studi kasus restoran"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70, termasuk usulan yang sesuai kuadrannya"),
    ("Perkiraan", "Menu engineering versi sederhana yang benar-benar dipakai restoran."),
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
cerita = (
    "Restoran \u201cDapur Miko\u201d punya 24 menu. Menu terlaris ternyata marginnya "
    "paling tipis karena food cost-nya tinggi, sementara menu yang sepi justru "
    "marginnya besar. Miko minta dihitung food cost dan margin tiap menu, total "
    "margin sebulan, lalu menu dikelompokkan ke empat kuadran \u2014 dan 3 menu "
    "diusulkan untuk dihapus atau diubah harganya."
)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita); c.font = body_font; c.alignment = wrap
h = tinggi_teks(cerita, chars_per_line=110)
ws.row_dimensions[r].height = -(-h // 2); ws.row_dimensions[r + 1].height = -(-h // 2)
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cProfitabilitas Menu\u201d. Di sana ada 24 menu (No, Menu, Kategori, Harga Jual, Food Cost per Porsi, Jumlah Terjual Sebulan), plus blok \u201cRekap\u201d dan blok \u201cUsulan\u201d di bawah tabel yang masih kosong.",
    "2.  Isi kolom \u201cMargin per Porsi\u201d dengan Harga Jual dikurangi Food Cost per Porsi \u2014 contoh untuk baris pertama (Nasi Goreng Spesial, baris 5): =D5-E5. Margin bisa NEGATIF bila Food Cost lebih besar dari Harga Jual \u2014 itu menu yang rugi di tiap porsi.",
    "3.  Isi kolom \u201cMargin %\u201d dengan Margin per Porsi dibagi Harga Jual \u2014 contoh: =G5/D5 (format sel sudah persen). Lalu isi kolom \u201cTotal Margin Sebulan\u201d dengan Margin per Porsi dikali Jumlah Terjual Sebulan \u2014 contoh: =G5*F5.",
    "4.  Isi kolom \u201cKuadran\u201d dengan IF: \u201cLaris\u201d bila Jumlah Terjual \u2265 100 porsi/bulan, \u201cSepi\u201d bila < 100; \u201cMargin Besar\u201d bila Margin % \u2265 40%, \u201cMargin Kecil\u201d bila < 40% \u2014 contoh untuk baris 5: =IF(AND(F5>=100,H5>=40%),\"Laris\u2013Margin Besar\",IF(AND(F5>=100,H5<40%),\"Laris\u2013Margin Kecil\",IF(AND(F5<100,H5>=40%),\"Sepi\u2013Margin Besar\",\"Sepi\u2013Margin Kecil\"))). PERHATIAN: menu dengan Margin % TEPAT 40% masuk \u201cMargin Besar\u201d, bukan \u201cMargin Kecil\u201d.",
    "5.  Isi blok \u201cRekap\u201d: \u201cTotal Margin Sebulan\u201d dengan SUM dari kolom Total Margin Sebulan \u2014 contoh: =SUM(I5:I28). Lalu isi jumlah menu tiap kuadran dengan COUNTIF dari kolom Kuadran \u2014 contoh untuk \u201cLaris\u2013Margin Besar\u201d: =COUNTIF($J$5:$J$28,\"Laris\u2013Margin Besar\").",
    "6.  Di blok \u201cUsulan\u201d, TULIS nama 3 menu yang diusulkan dihapus atau diubah harganya sebagai teks (bukan rumus): ketiganya HARUS dari kuadran \u201cSepi\u2013Margin Kecil\u201d, pilih 3 menu dengan Total Margin Sebulan TERENDAH di kuadran itu (termasuk menu yang bermargin negatif). Lalu simpan dan unggah. Skor \u2265 70 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, tinggi_teks(s, chars_per_line=120) + 4); r += 1
r += 1
catatan = (
    "Catatan penilaian: yang diperiksa adalah Margin per Porsi tiap menu, Margin % tiap menu, "
    "Total Margin Sebulan tiap menu, Kuadran tiap menu (ambang 100 porsi dan 40% \u2014 tepat 40% "
    "= \u201cMargin Besar\u201d), Total Margin Sebulan di blok Rekap, jumlah menu tiap kuadran, dan "
    "3 menu usulan yang harus dari kuadran \u201cSepi\u2013Margin Kecil\u201d (3 dengan Total Margin "
    "terendah, termasuk yang bermargin negatif). Satu sel salah mengurangi skor."
)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan); c.font = small_font; c.alignment = wrap
h = tinggi_teks(catatan, chars_per_line=100)  # sengaja konservatif (pelajaran U-13): teks merge tidak boleh terpotong
ws.row_dimensions[r].height = -(-h // 2); ws.row_dimensions[r + 1].height = -(-h // 2)

# ---------- Sheet 2: Profitabilitas Menu ----------
pm = wb.create_sheet("Profitabilitas Menu")
pm.sheet_properties.pageSetUpPr.fitToPage = True
pm.page_setup.orientation = "landscape"; pm.page_setup.paperSize = pm.PAPERSIZE_A4
pm.page_setup.fitToWidth = 1; pm.page_setup.fitToHeight = 0
pm.print_title_rows = "1:4"
widths_pm = {"A": 6, "B": 26, "C": 16, "D": 16, "E": 20, "F": 18, "G": 18, "H": 12, "I": 20, "J": 22}
for col, w in widths_pm.items():
    pm.column_dimensions[col].width = w

pm.merge_cells("A1:J1")
c = pm["A1"]; c.value = "Profitabilitas Menu — Restoran Dapur Miko"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
pm.row_dimensions[1].height = 30
pm.merge_cells("A2:J2")
c = pm["A2"]; c.value = "U-23  •  Profitabilitas Menu Restoran  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
pm.row_dimensions[2].height = 18
pm.merge_cells("A3:J3")
c = pm["A3"]; c.value = "Isi sel kuning: Margin per Porsi, Margin %, Total Margin Sebulan, dan Kuadran tiap menu. Blok Rekap dan Usulan di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
pm.row_dimensions[3].height = 16

headers_pm = ["No", "Menu", "Kategori", "Harga Jual (Rp)", "Food Cost per Porsi (Rp)",
              "Jumlah Terjual Sebulan", "Margin per Porsi (Rp)", "Margin %",
              "Total Margin Sebulan (Rp)", "Kuadran"]
for i, h in enumerate(headers_pm, 1):
    c = pm.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
pm.row_dimensions[4].height = 32

FIRST, LAST = 5, 4 + len(MENU)  # 5..28
for idx, (nama, kat, harga, fc, terjual) in enumerate(MENU, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = pm.cell(row=rr, column=1, value=idx); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = pm.cell(row=rr, column=2, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = pm.cell(row=rr, column=3, value=kat); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = pm.cell(row=rr, column=4, value=harga); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    c = pm.cell(row=rr, column=5, value=fc); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    c = pm.cell(row=rr, column=6, value=terjual); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="center")
    # Kolom jawaban G-J: kosong + kuning.
    for col, fmt in [(7, money_fmt), (8, pct_fmt), (9, money_fmt), (10, None)]:
        c = pm.cell(row=rr, column=col)
        c.value = None
        c.fill = PatternFill("solid", fgColor=YELLOW)
        c.border = border
        if fmt:
            c.number_format = fmt
        c.alignment = Alignment(vertical="center", horizontal="right" if fmt else "center")
    pm.row_dimensions[rr].height = 16

pm.freeze_panes = "A5"
pm.auto_filter.ref = f"A4:J{LAST}"

# ---------- Blok Rekap (baris 30 heading, 31 total, 32-35 kuadran) ----------
# Baris 29 kosong pemisah.
pm.merge_cells("A30:J30")
c = pm["A30"]; c.value = "Rekap — Total Margin dan Jumlah Menu per Kuadran"
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
pm.row_dimensions[30].height = 20

# Baris 31: Total Margin Sebulan (label A:D, jawaban E:J digabung).
pm.merge_cells("A31:D31")
c = pm["A31"]; c.value = "Total Margin Sebulan (Rp)"; c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
for col in range(2, 5):
    cc = pm.cell(row=31, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
pm.merge_cells("E31:J31")
c = pm.cell(row=31, column=5); c.value = None
c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.number_format = money_fmt; c.font = body_font; c.alignment = Alignment(vertical="center", horizontal="right")
for col in range(6, 11):
    cc = pm.cell(row=31, column=col); cc.fill = PatternFill("solid", fgColor=YELLOW); cc.border = border
pm.row_dimensions[31].height = 18

# Baris 32-35: jumlah menu tiap kuadran.
for j, kuadran in enumerate(KUADRAN):
    rr = 32 + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    pm.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    c = pm.cell(row=rr, column=1, value=kuadran); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 5):
        cc = pm.cell(row=rr, column=col); cc.fill = fill; cc.border = border
    pm.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=10)
    c = pm.cell(row=rr, column=5); c.value = None
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"; c.font = body_font; c.alignment = Alignment(vertical="center", horizontal="right")
    for col in range(6, 11):
        cc = pm.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=YELLOW); cc.border = border
    pm.row_dimensions[rr].height = 16

# ---------- Blok Usulan (baris 37 heading, 38-40 usulan 1-3) ----------
# Baris 36 kosong pemisah.
pm.merge_cells("A37:J37")
c = pm["A37"]; c.value = "Usulan — Menu yang Diusulkan Dihapus/Diubah Harganya"
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
pm.row_dimensions[37].height = 20

for j in range(3):
    rr = 38 + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    pm.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    c = pm.cell(row=rr, column=1, value=f"Usulan {j + 1}"); c.font = label_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 5):
        cc = pm.cell(row=rr, column=col); cc.fill = fill; cc.border = border
    pm.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=10)
    c = pm.cell(row=rr, column=5); c.value = None
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.font = body_font; c.alignment = Alignment(vertical="center")
    for col in range(6, 11):
        cc = pm.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=YELLOW); cc.border = border
    pm.row_dimensions[rr].height = 16

pm.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-23",
    "kuadran_harapan": [
        {"kuadran": k, "jumlah": jumlah_kuadran[k]} for k in KUADRAN
    ],
    "menu_harapan": menu_harapan,
    "sheets": ["Instruksi", "Profitabilitas Menu"],
    "skor_minimum": 70,
    "slug": "tantangan-sulit-u-23-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-23",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-23 Office Quest",
    "total_margin": total_margin,
    "type": "spreadsheet",
    "usulan_harapan": usulan_harapan,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(MENU)} menu, baris {FIRST}..{LAST}; Rekap baris 31..35; Usulan baris 38..40")
print(f"Kuadran: {jumlah_kuadran}")
print(f"Total margin sebulan: {total_margin:,}")
print(f"Terlaris: {terlaris['menu']} ({terlaris['jumlah_terjual']} porsi) — {terlaris['kuadran']}")
print(f"Usulan: {usulan_harapan}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
