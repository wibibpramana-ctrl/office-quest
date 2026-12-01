#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-14 Office Quest (xlsx).

Analisis Cohort Pelanggan SaaS: retensi 12 bulan, churn bulanan, LTV dan
LTV/CAC per kanal. Generator sekaligus menulis meta.json dari data yang sama
(satu sumber kebenaran), mengikuti pola M-09/M-13/U-11/X-05.
"""
import json
import os
from decimal import Decimal, ROUND_HALF_UP
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-14-office-quest.xlsx")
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
yellow_fill = PatternFill("solid", fgColor=YELLOW)

ARPU = 200000
COHORTS = [
    {"cohort": "Januari 2026", "kanal": "Iklan Berbayar", "ukuran": 100, "cac": 1500000,
     "aktif": [70, 55, 45, 38, 32, 28, 25, 22, 20, 18, 16, 15]},
    {"cohort": "Februari 2026", "kanal": "Referral", "ukuran": 100, "cac": 400000,
     "aktif": [92, 86, 81, 77, 74, 71, 69, 67, 65, 63, 61, 60]},
    {"cohort": "Maret 2026", "kanal": "Media Sosial", "ukuran": 100, "cac": 600000,
     "aktif": [85, 74, 66, 60, 55, 51, 48, 45, 43, 41, 39, 38]},
    {"cohort": "April 2026", "kanal": "Pameran", "ukuran": 100, "cac": 500000,
     "aktif": [88, 80, 74, 69, 65, 62, 59, 57, 55, 53, 51, 50]},
]


def bulat_2dp(frac):
    """Fraction -> float dibulatkan ke 2 desimal (ROUND_HALF_UP)."""
    d = (Decimal(frac.numerator) / Decimal(frac.denominator)).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP)
    return float(d)


def hitung(cohort):
    """Jawaban harapan satu cohort dari data mentah (Fraction)."""
    uk = cohort["ukuran"]
    akt = cohort["aktif"]
    ret = [Fraction(a, uk) for a in akt]
    churn = [1 - ret[0]] + [1 - ret[i] / ret[i - 1] for i in range(1, 12)]
    jumlah_retensi = sum(ret)
    ltv = ARPU * jumlah_retensi
    ltv_cac = Fraction(int(ltv), cohort["cac"])
    return {
        "retensi": ret,                       # Fraction
        "retensi_persen": [a * 100 // uk for a in akt],
        "churn_persen": [bulat_2dp(c * 100) for c in churn],
        "jumlah_retensi": float(jumlah_retensi),
        "ltv": int(ltv),
        "ltv_cac": bulat_2dp(ltv_cac),
        "keputusan": "Hentikan" if ltv_cac < 1 else "Lanjutkan",
    }


# ---------- Asersi rancangan ----------
hasil = [hitung(c) for c in COHORTS]
assert sum(c["ukuran"] for c in COHORTS) == 400, "total pelanggan harus 400"
for c, h in zip(COHORTS, hasil):
    assert all(c["aktif"][i] >= c["aktif"][i + 1] for i in range(11)), "aktif tidak boleh naik"
    assert c["aktif"][0] < c["ukuran"], "Bulan 1 harus < ukuran cohort"
    assert all(a * 100 % c["ukuran"] == 0 for a in c["aktif"]), "retensi harus persen bulat"
    assert Fraction(h["ltv"]).denominator == 1, "LTV harus bilangan bulat"
rasio = [h["ltv_cac"] for h in hasil]
assert len([r for r in rasio if r < 1]) == 1, "tepat 1 kanal harus LTV/CAC < 1"
assert len([r for r in rasio if r > 1]) == 3, "3 kanal lain harus LTV/CAC > 1"
assert len(set(rasio)) == 4, "keempat rasio harus berbeda"
kanal_dihentikan = COHORTS[rasio.index(min(rasio))]["kanal"]
assert kanal_dihentikan == "Iklan Berbayar"

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-14 Office Quest"
wb.properties.creator = "Office Quest"


def judul_sheet(ws, judul, subjudul, n_kolom):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_kolom)
    c = ws.cell(row=1, column=1, value=judul)
    c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN)
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_kolom)
    c = ws.cell(row=2, column=1, value=subjudul)
    c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 18


def header_seksi(ws, baris, teks, n_kolom):
    ws.merge_cells(start_row=baris, start_column=1, end_row=baris, end_column=n_kolom)
    c = ws.cell(row=baris, column=1, value=teks)
    c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[baris].height = 22


def header_tabel(ws, baris, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=baris, column=i, value=h)
        c.font = head_font; c.fill = PatternFill("solid", fgColor=GREEN)
        c.alignment = center; c.border = border
    ws.row_dimensions[baris].height = 30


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
c = ws["A1"]; c.value = "X-14 — Analisis Cohort Pelanggan SaaS: Churn dan Nilai Seumur Hidup"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-14"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Rina"),
    ("Jenis", "Studi Kasus — Analisis Data Bisnis Digital"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80, termasuk keputusan kanal yang sesuai angka LTV/CAC hitungan sendiri"),
    ("Perkiraan", "Tabel cohort adalah format analisis standar di perusahaan teknologi sungguhan."),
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
c = ws.cell(row=r, column=1, value="Startup SaaS B2B tempat Rina bekerja membakar uang untuk iklan, tapi tidak tahu apakah pelanggan yang didapat bertahan cukup lama untuk menutup biaya akuisisinya. Investor meminta buktinya dalam angka cohort — retensi per bulan, churn, dan perbandingan nilai seumur hidup pelanggan (LTV) terhadap biaya akuisisi (CAC) per kanal.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Data Pelanggan”. Di sana ada 4 cohort (Januari–April 2026), masing-masing 100 pelanggan dari satu kanal akuisisi yang berbeda: Iklan Berbayar, Referral, Media Sosial, dan Pameran. CAC per pelanggan berbeda tiap kanal; ARPU Rp200.000 per bulan sama untuk semua cohort. Tabel Pelanggan Aktif berisi jumlah pelanggan yang masih aktif di Bulan 1 sampai Bulan 12.",
    "2.  Isi Blok Retensi di sheet “Analisis Cohort”: Retensi Bulan ke-n = Pelanggan Aktif Bulan ke-n ÷ Ukuran Cohort. Tulis dalam persen (70 berarti 70%). Contoh untuk cohort Januari, Bulan 1: =C6/$B6. Contoh Bulan 12: =N6/$B6.",
    "3.  Isi Blok Churn: Churn Bulan 1 = 1 − Retensi Bulan 1. Bulan 2 sampai 12: Churn = 1 − (Retensi bulan ini ÷ Retensi bulan lalu). Tulis dalam persen. Contoh Churn Bulan 1 cohort Januari: =1-O6. Contoh Churn Bulan 2: =1-P6/O6.",
    "4.  Isi Jumlah Retensi 12 Bulan di Blok LTV & CAC = SUM Retensi Bulan 1 sampai 12 — contoh cohort Januari: =SUM(O6:Z6). Angka ini (dalam desimal, mis. 3.84) adalah perkiraan umur pelanggan dalam bulan.",
    "5.  Isi LTV = ARPU × Jumlah Retensi — contoh: =E20*D20. Lalu isi LTV/CAC = LTV ÷ CAC — contoh: =F20/G20.",
    "6.  Isi Keputusan: “Hentikan” bila LTV/CAC < 1 (pelanggan tidak pernah menutup biaya akuisisinya), “Lanjutkan” bila ≥ 1 — contoh: =IF(H20<1,\"Hentikan\",\"Lanjutkan\").",
    "7.  Isi Blok Rekap: Kanal yang Dihentikan adalah kanal yang LTV/CAC-nya < 1; LTV/CAC Terendah = MIN keempat rasio — contoh: =MIN(H20:H23); Total Pelanggan = SUM ukuran keempat cohort — contoh: =SUM(C20:C23). Setelah semua terisi, simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 42; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning — retensi 12 bulan dan churn 12 bulan tiap cohort, Jumlah Retensi, LTV, LTV/CAC, dan Keputusan tiap kanal, serta 3 angka Rekap. Satu sel salah mengurangi skor. Keputusan “Hentikan” hanya benar bila LTV/CAC kanal itu < 1 menurut hitunganmu sendiri — keputusan yang tidak sesuai angka tidak dihitung.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Pelanggan ----------
ds = wb.create_sheet("Data Pelanggan")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:3"
judul_sheet(ds, "Data Pelanggan — Cohort dan Pelanggan Aktif (2026)",
            "X-14  •  Analisis Cohort Pelanggan SaaS  •  Pemberi: Rina", 13)
ds.merge_cells("A3:M3")
c = ds["A3"]; c.value = "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk menghitung sheet “Analisis Cohort”."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 16

widths_data = [16, 20, 15, 20, 16] + [11] * 8
for i, w in enumerate(widths_data, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

header_seksi(ds, 4, "Tabel Cohort", 5)
header_tabel(ds, 5, ["Cohort", "Kanal Akuisisi", "Ukuran Cohort",
                     "CAC per Pelanggan (Rp)", "ARPU (Rp/bulan)"])
for idx, c_ in enumerate(COHORTS):
    rr = 6 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate([c_["cohort"], c_["kanal"], c_["ukuran"], c_["cac"], ARPU], 1):
        c = ds.cell(row=rr, column=col, value=v)
        c.font = body_font; c.fill = fill; c.border = border; c.alignment = Alignment(vertical="center")
        if col in (3, 4, 5):
            c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 18

header_seksi(ds, 11, "Tabel Pelanggan Aktif per Bulan", 13)
header_tabel(ds, 12, ["Cohort"] + ["Bulan %d" % m for m in range(1, 13)])
for idx, c_ in enumerate(COHORTS):
    rr = 13 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=c_["cohort"])
    c.font = body_font; c.fill = fill; c.border = border; c.alignment = Alignment(vertical="center")
    for m, a in enumerate(c_["aktif"], 2):
        c = ds.cell(row=rr, column=m, value=a)
        c.font = body_font; c.fill = fill; c.border = border; c.alignment = center
    ds.row_dimensions[rr].height = 18
ds.freeze_panes = "B6"

# ---------- Sheet 3: Analisis Cohort ----------
an = wb.create_sheet("Analisis Cohort")
an.sheet_properties.pageSetUpPr.fitToPage = True
an.page_setup.orientation = "landscape"; an.page_setup.paperSize = an.PAPERSIZE_A4
an.page_setup.fitToWidth = 1; an.page_setup.fitToHeight = 1
an.print_title_rows = "1:3"
judul_sheet(an, "Analisis Cohort — Retensi, Churn, LTV dan CAC",
            "X-14  •  Analisis Cohort Pelanggan SaaS  •  Pemberi: Rina", 26)
an.merge_cells("A3:Z3")
c = an["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Retensi dan Churn ditulis dalam persen (70 berarti 70%); Jumlah Retensi dan LTV/CAC dalam desimal."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
an.row_dimensions[3].height = 16

an.column_dimensions["A"].width = 16
an.column_dimensions["B"].width = 14
for col in range(3, 27):
    an.column_dimensions[get_column_letter(col)].width = 11

# Blok Retensi: baris 4-9
header_seksi(an, 4, "Blok Retensi — Pelanggan Aktif dan Retensi per Bulan", 26)
header_tabel(an, 5, ["Cohort", "Ukuran Cohort"]
             + ["Aktif Bulan %d" % m for m in range(1, 13)]
             + ["Retensi Bulan %d (%%)" % m for m in range(1, 13)])
for idx, c_ in enumerate(COHORTS):
    rr = 6 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = an.cell(row=rr, column=1, value=c_["cohort"])
    c.font = body_font; c.fill = fill; c.border = border; c.alignment = Alignment(vertical="center")
    c = an.cell(row=rr, column=2, value=c_["ukuran"])
    c.font = body_font; c.fill = fill; c.border = border; c.alignment = center
    for m, a in enumerate(c_["aktif"], 3):
        c = an.cell(row=rr, column=m, value=a)
        c.font = body_font; c.fill = fill; c.border = border; c.alignment = center
    for col in range(15, 27):
        c = an.cell(row=rr, column=col, value=None)
        c.font = body_font; c.fill = yellow_fill; c.border = border; c.alignment = center
        c.number_format = "0.00"
    an.row_dimensions[rr].height = 18

# Blok Churn: baris 11-16
header_seksi(an, 11, "Blok Churn — Tingkat Churn Bulanan (%)", 13)
header_tabel(an, 12, ["Cohort"] + ["Churn Bulan %d (%%)" % m for m in range(1, 13)])
for idx, c_ in enumerate(COHORTS):
    rr = 13 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = an.cell(row=rr, column=1, value=c_["cohort"])
    c.font = body_font; c.fill = fill; c.border = border; c.alignment = Alignment(vertical="center")
    for col in range(2, 14):
        c = an.cell(row=rr, column=col, value=None)
        c.font = body_font; c.fill = yellow_fill; c.border = border; c.alignment = center
        c.number_format = "0.00"
    an.row_dimensions[rr].height = 18

# Blok LTV & CAC: baris 18-23
header_seksi(an, 18, "Blok LTV & CAC", 9)
header_tabel(an, 19, ["Cohort", "Kanal", "Ukuran Cohort", "Jumlah Retensi 12 Bulan",
                      "ARPU (Rp)", "LTV (Rp)", "CAC (Rp)", "LTV/CAC", "Keputusan"])
for idx, c_ in enumerate(COHORTS):
    rr = 20 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    given = {1: c_["cohort"], 2: c_["kanal"], 3: c_["ukuran"], 5: ARPU, 7: c_["cac"]}
    for col, v in given.items():
        c = an.cell(row=rr, column=col, value=v)
        c.font = body_font; c.fill = fill; c.border = border; c.alignment = Alignment(vertical="center")
        if col in (3, 5, 7):
            c.number_format = "#,##0"
    for col, fmt in ((4, "0.00"), (6, "#,##0"), (8, "0.00"), (9, None)):
        c = an.cell(row=rr, column=col, value=None)
        c.font = body_font; c.fill = yellow_fill; c.border = border; c.alignment = center
        if fmt:
            c.number_format = fmt
    an.row_dimensions[rr].height = 18

# Blok Rekap: baris 25-28
header_seksi(an, 25, "Rekap", 2)
rekap = ["Kanal yang Dihentikan", "LTV/CAC Terendah", "Total Pelanggan"]
for i, label in enumerate(rekap):
    rr = 26 + i
    c = an.cell(row=rr, column=1, value=label)
    c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
    c.alignment = Alignment(vertical="center")
    c = an.cell(row=rr, column=2, value=None)
    c.font = body_font; c.fill = yellow_fill; c.border = border; c.alignment = center
    if i > 0:
        c.number_format = "0.00" if i == 1 else "#,##0"
    an.row_dimensions[rr].height = 18
an.freeze_panes = "C6"

# ---------- meta.json ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-14",
    "sheets": ["Instruksi", "Data Pelanggan", "Analisis Cohort"],
    "skor_minimum": 80,
    "slug": "tantangan-ekstra-sulit-x-14-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-14",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-14 Office Quest",
    "type": "spreadsheet",
    "cohort_harapan": [
        {"cohort": c_["cohort"], "kanal": c_["kanal"], "ukuran_cohort": c_["ukuran"],
         "cac": c_["cac"], "arpu": ARPU, "aktif": c_["aktif"],
         "retensi_persen": h["retensi_persen"], "churn_persen": h["churn_persen"]}
        for c_, h in zip(COHORTS, hasil)
    ],
    "ltv_harapan": [
        {"cohort": c_["cohort"], "kanal": c_["kanal"], "jumlah_retensi": h["jumlah_retensi"],
         "ltv": h["ltv"], "ltv_cac": h["ltv_cac"], "keputusan": h["keputusan"]}
        for c_, h in zip(COHORTS, hasil)
    ],
    "rekap_harapan": {
        "kanal_dihentikan": kanal_dihentikan,
        "ltv_cac_terendah": min(rasio),
        "total_pelanggan": sum(c_["ukuran"] for c_ in COHORTS),
    },
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

wb.save(OUT)
print("Saved:", OUT)
print("LTV/CAC:", {c_["kanal"]: h["ltv_cac"] for c_, h in zip(COHORTS, hasil)},
      "-> dihentikan:", kanal_dihentikan)
