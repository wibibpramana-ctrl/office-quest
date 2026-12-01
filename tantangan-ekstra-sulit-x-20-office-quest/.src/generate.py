#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-20 Office Quest (xlsx).

Audit Energi dan Efisiensi Pabrik — tagihan listrik naik 40% padahal
produksi hanya naik 10%: tarif, volume, atau efisiensi?
Pola batch M-02/M-03/M-04 (palet Forest Cream, subjudul "Status: DRAFT",
0 rumus terisi; pemain menulis rumusnya sendiri). Generator sekaligus
menulis meta.json (satu sumber kebenaran, dari data yang sama).

DESAIN ANGKA (Fraction di mana-mana; semua tagihan dan kWh per Unit bulat):
- Produksi Jan 10.000 unit -> Des 11.000 unit (+10% persis).
- Tarif Jan Rp1.650/kWh -> Des Rp1.800/kWh.
- kWh per Unit Jan 2,4 -> Des 2,8; konsumsi Jan 24.000 kWh, Des 30.800 kWh.
- Tagihan Jan Rp39.600.000 -> Des Rp55.440.000 (+40% persis).
- Dekomposisi kenaikan Rp15.840.000: Efek Volume Rp3.960.000
  ((11.000-10.000) x 2,4 x 1.650) + Efek Tarif Rp4.620.000
  (30.800 x (1.800-1.650)) + Efek Efisiensi Rp7.260.000
  (11.000 x (2,8-2,4) x 1.650) = Rp15.840.000 persis.
- Bulan tengah: produksi naik bertahap kelipatan 100, kWh per Unit
  1 desimal, tarif kelipatan Rp25 — semua Tagihan dan kWh per Unit bulat.
- Lini mesin: jumlah kWh per Unit Awal 4 lini = 2,4 dan Akhir = 2,8
  (konsisten dengan total pabrik); produksi per Tahun 4 lini = 126.500
  unit (sama dengan total produksi 12 bulan). Kenaikan % keempat lini
  BERBEDA: Potong 12,5% / Cetak 20% / Kemas 0% / Perakitan 66,67%
  (2/3, disimpan dibulatkan 4 desimal) — terburuk JELAS: Lini Perakitan.
- Potensi hemat tahunan lini terburuk: 8.000 kWh x Rp1.800 = Rp14.400.000.
- Asersi di bawah gagal keras bila syarat desain dilanggar.
"""
import json
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-20-office-quest.xlsx")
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
money_fmt = "#,##0"
pct_fmt = "0.00%"
satu_desimal_fmt = "0.0"
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left_mid = Alignment(horizontal="left", vertical="center", wrap_text=True)
right_mid = Alignment(horizontal="right", vertical="center")

# ---------------- Data bulanan ----------------
BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni",
         "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
PRODUKSI = [10000, 10100, 10200, 10300, 10400, 10500,
            10600, 10700, 10800, 10900, 11000, 11000]
KWH_PER_UNIT = [Fraction("2.4"), Fraction("2.4"), Fraction("2.5"),
                Fraction("2.5"), Fraction("2.6"), Fraction("2.6"),
                Fraction("2.6"), Fraction("2.7"), Fraction("2.7"),
                Fraction("2.7"), Fraction("2.8"), Fraction("2.8")]
TARIF = [1650, 1650, 1675, 1675, 1700, 1700,
         1725, 1725, 1750, 1750, 1775, 1800]

KONSUMSI = [PRODUKSI[i] * KWH_PER_UNIT[i] for i in range(12)]
TAGIHAN = [KONSUMSI[i] * TARIF[i] for i in range(12)]

bulanan_harapan = []
for i in range(12):
    bulanan_harapan.append({
        "bulan": BULAN[i],
        "produksi": PRODUKSI[i],
        "konsumsi": int(KONSUMSI[i]),
        "tarif": TARIF[i],
        "tagihan": int(TAGIHAN[i]),
        "kwh_per_unit": float(KWH_PER_UNIT[i]),
    })

# ---------------- Dekomposisi (Januari vs Desember) ----------------
tagihan_jan = TAGIHAN[0]
tagihan_des = TAGIHAN[11]
kenaikan = tagihan_des - tagihan_jan
kenaikan_persen = Fraction(kenaikan, tagihan_jan)
efek_volume = (PRODUKSI[11] - PRODUKSI[0]) * KWH_PER_UNIT[0] * TARIF[0]
efek_tarif = KONSUMSI[11] * (TARIF[11] - TARIF[0])
efek_efisiensi = PRODUKSI[11] * (KWH_PER_UNIT[11] - KWH_PER_UNIT[0]) * TARIF[0]
pembuktian = efek_volume + efek_tarif + efek_efisiensi
kenaikan_volume_persen = Fraction(PRODUKSI[11] - PRODUKSI[0], PRODUKSI[0])

dekomposisi_harapan = {
    "tagihan_januari": int(tagihan_jan),
    "tagihan_desember": int(tagihan_des),
    "kenaikan": int(kenaikan),
    "kenaikan_persen": float(kenaikan_persen),
    "efek_volume": int(efek_volume),
    "efek_tarif": int(efek_tarif),
    "efek_efisiensi": int(efek_efisiensi),
    "pembuktian": int(pembuktian),
}

# ---------------- Lini mesin ----------------
# (nama, kWh/unit awal, kWh/unit akhir, produksi per tahun)
LINI = [
    ("Lini Potong", Fraction("0.8"), Fraction("0.9"), 32000),
    ("Lini Cetak", Fraction("0.5"), Fraction("0.6"), 28000),
    ("Lini Kemas", Fraction("0.8"), Fraction("0.8"), 26500),
    ("Lini Perakitan", Fraction("0.3"), Fraction("0.5"), 40000),
]
TARIF_DES = TARIF[11]

lini_harapan = []
for nama, awal, akhir, prod_thn in LINI:
    naik = akhir - awal
    persen = naik / awal if awal else Fraction(0)
    kelebihan = naik * prod_thn
    hemat = kelebihan * TARIF_DES
    lini_harapan.append({
        "lini": nama,
        "kwh_awal": float(awal),
        "kwh_akhir": float(akhir),
        "kenaikan": float(naik),
        "kenaikan_persen": round(float(persen), 4),
        "produksi_per_tahun": prod_thn,
        "kelebihan_kwh": int(kelebihan),
        "potensi_hemat": int(hemat),
    })

terburuk = max(lini_harapan, key=lambda e: e["kenaikan_persen"])
rekap_harapan = {
    "lini_terburuk": terburuk["lini"],
    "potensi_hemat_tahunan": terburuk["potensi_hemat"],
    "kenaikan_tagihan_persen": float(kenaikan_persen),
    "kenaikan_volume_persen": float(kenaikan_volume_persen),
}

# ---------------- Asersi desain ----------------
assert kenaikan_persen == Fraction(2, 5), f"kenaikan tagihan bukan 40%: {kenaikan_persen}"
assert kenaikan_volume_persen == Fraction(1, 10), "kenaikan volume bukan 10%"
assert pembuktian == kenaikan, f"pembuktian {pembuktian} != kenaikan {kenaikan}"
assert efek_volume == 3_960_000 and efek_tarif == 4_620_000 and efek_efisiensi == 7_260_000, \
    "angka dekomposisi berubah"
assert all(k.denominator == 1 for k in KONSUMSI + TAGIHAN), "ada konsumsi/tagihan bukan bulat"
assert sum(l[1] for l in LINI) == Fraction("2.4"), "jumlah kWh/unit awal lini != 2,4"
assert sum(l[2] for l in LINI) == Fraction("2.8"), "jumlah kWh/unit akhir lini != 2,8"
assert sum(l[3] for l in LINI) == sum(PRODUKSI), "produksi lini != total produksi tahunan"
persen_lini = [e["kenaikan_persen"] for e in lini_harapan]
assert len(set(persen_lini)) == 4, f"kenaikan % lini tidak semua berbeda: {persen_lini}"
terurut = sorted(persen_lini, reverse=True)
assert terurut[0] - terurut[1] >= 0.2, f"jarak terburuk ke peringkat 2 tidak jelas: {terurut}"
assert terburuk["lini"] == "Lini Perakitan", f"lini terburuk bukan Perakitan: {terburuk['lini']}"
assert terburuk["potensi_hemat"] == 14_400_000, "potensi hemat tahunan berubah"

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-20 Office Quest"
wb.properties.creator = "Office Quest"

def judul_sheet(ws, judul, subjudul, n_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_col)
    c = ws["A1"]; c.value = judul; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_col)
    c = ws["A2"]; c.value = subjudul; c.font = sub_font
    c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 20

def section(ws, row, teks, n_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_col)
    c = ws.cell(row=row, column=1, value=teks)
    c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
    c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 22

def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 30

def kuning(ws, row, col, fmt=money_fmt):
    c = ws.cell(row=row, column=col)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = fmt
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
c = ws["A1"]; c.value = "X-20 — Audit Energi dan Efisiensi Pabrik"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-20"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Dito"),
    ("Jenis", "Studi Kasus — Efisiensi Operasional"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian) + EKS-15 Topi Fedora Eksklusif Direktur"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Angka kuncinya adalah per unit, bukan total tagihan — total selalu naik bila produksi naik."),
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
c = ws.cell(row=r, column=1, value="Tagihan listrik pabrik tempat Dito bekerja naik 40% dalam setahun padahal volume produksi hanya naik 10%. Manajemen harus tahu apakah ini tarif, pemborosan, atau mesin yang mulai rusak — dari data, bukan dari dugaan. Dito minta auditnya dihitung sampai ke rupiah terakhir.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Data Energi”. Di sana ada data 12 bulan (Januari–Desember 2026): produksi, konsumsi listrik, dan tarif per kWh — serta data 4 lini mesin (kWh per Unit awal dan akhir, produksi per tahun).",
    "2.  Isi Blok 1 di sheet “Audit Energi”: Tagihan tiap bulan = Konsumsi × Tarif — contoh Januari (baris 7): =C7*D7; lalu kWh per Unit = Konsumsi ÷ Produksi — contoh Januari: =C7/B7. Angka kunci adalah PER UNIT, bukan total tagihan — total selalu naik bila produksi naik.",
    "3.  Isi Blok 2 — Dekomposisi Kenaikan (Januari vs Desember): Tagihan Januari — contoh: =E7; Tagihan Desember — contoh: =E18; Kenaikan Tagihan — contoh: =E22-E21; Kenaikan Tagihan % — contoh: =E23/E21.",
    "4.  Pisahkan kenaikannya: Efek Volume = (Produksi Des − Produksi Jan) × kWh per Unit Jan × Tarif Jan — contoh: =(B18-B7)*F7*D7; Efek Tarif = Konsumsi Des × (Tarif Des − Tarif Jan) — contoh: =C18*(D18-D7); Efek Efisiensi = Produksi Des × (kWh per Unit Des − kWh per Unit Jan) × Tarif Jan — contoh: =B18*(F18-F7)*D7; Pembuktian — contoh: =E25+E26+E27. Ketiga efek HARUS berjumlah sama dengan Kenaikan Tagihan.",
    "5.  Isi Blok 3 — Lini Mesin: Kenaikan kWh per Unit — contoh Lini Potong (baris 32): =C32-B32; Kenaikan % — contoh: =D32/B32; Kelebihan kWh per Tahun — contoh: =D32*F32; Potensi Hemat per Tahun — contoh: =G32*$D$18 (Tarif Desember ada di Blok 1, baris 18).",
    "6.  Isi Blok 4 — Rekap: Lini Terburuk adalah lini dengan Kenaikan % tertinggi; Potensi Penghematan Tahunan = Potensi Hemat per Tahun lini terburuk itu (rujuk ke kolom H Blok 3 pada baris lini itu); Kenaikan Tagihan % — contoh: =E24; Kenaikan Volume % — contoh: =(B18-B7)/B7.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 15.000 koin + EKS-15 Topi Fedora Eksklusif Direktur diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 44; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning — tagihan dan kWh per Unit 12 bulan, 8 sel Dekomposisi, 16 sel Lini Mesin, dan 4 sel Rekap. Pembuktian di Blok 2 harus sama dengan Kenaikan Tagihan; Lini Terburuk harus yang Kenaikan %-nya tertinggi.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Energi ----------
ds = wb.create_sheet("Data Energi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:2"
for col, w in zip("ABCD", [26, 22, 24, 22]):
    ds.column_dimensions[col].width = w

judul_sheet(ds, "Data Energi — Konsumsi Listrik Pabrik 2026",
            "X-20  •  Audit Energi dan Efisiensi Pabrik  •  Pemberi: Dito", 4)
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk mengisi sheet “Audit Energi”."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

section(ds, 5, "Tabel 1 — Konsumsi Listrik Bulanan 2026", 4)
header_row(ds, 6, ["Bulan", "Produksi (unit)", "Konsumsi Listrik (kWh)", "Tarif (Rp/kWh)"])
for i in range(12):
    rr = 7 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, val in enumerate((BULAN[i] + " 2026", PRODUKSI[i], int(KONSUMSI[i]), TARIF[i]), 1):
        c = ds.cell(row=rr, column=col, value=val); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = left_mid if col == 1 else right_mid
        if col > 1:
            c.number_format = money_fmt
    ds.row_dimensions[rr].height = 18

section(ds, 20, "Tabel 2 — Lini Mesin", 4)
header_row(ds, 21, ["Lini Mesin", "kWh per Unit Awal (Januari)", "kWh per Unit Akhir (Desember)", "Produksi per Tahun (unit)"])
for i, (nama, awal, akhir, prod_thn) in enumerate(LINI):
    rr = 22 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, val in enumerate((nama, float(awal), float(akhir), prod_thn), 1):
        c = ds.cell(row=rr, column=col, value=val); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = left_mid if col == 1 else right_mid
        if col in (2, 3):
            c.number_format = satu_desimal_fmt
        elif col == 4:
            c.number_format = money_fmt
    ds.row_dimensions[rr].height = 18

ds.merge_cells("A26:D26")
c = ds.cell(row=26, column=1, value="Catatan: jumlah kWh per Unit Awal keempat lini = 2,4 dan Akhir = 2,8 — sama dengan total pabrik. Produksi per Tahun keempat lini = 126.500 unit, sama dengan total produksi 12 bulan di Tabel 1.")
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = wrap
ds.row_dimensions[26].height = 28
ds.freeze_panes = "A4"

# ---------- Sheet 3: Audit Energi ----------
au = wb.create_sheet("Audit Energi")
au.sheet_properties.pageSetUpPr.fitToPage = True
au.page_setup.orientation = "landscape"; au.page_setup.paperSize = au.PAPERSIZE_A4
au.page_setup.fitToWidth = 1; au.page_setup.fitToHeight = 1
au.print_title_rows = "1:2"
widths = [22, 16, 16, 16, 19, 15, 20, 22]
for i, w in enumerate(widths, 1):
    au.column_dimensions[get_column_letter(i)].width = w

judul_sheet(au, "Audit Energi — Tagihan, Dekomposisi, dan Lini Mesin",
            "X-20  •  Audit Energi dan Efisiensi Pabrik  •  Pemberi: Dito", 8)
au.merge_cells("A3:H3")
c = au["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Angka kunci adalah kWh per Unit, bukan total tagihan. Pembuktian di Blok 2 harus sama dengan Kenaikan Tagihan."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
au.row_dimensions[3].height = 28

# Blok 1 — Bulanan
section(au, 5, "Blok 1 — Tagihan dan kWh per Unit per Bulan", 8)
header_row(au, 6, ["Bulan", "Produksi (unit)", "Konsumsi (kWh)", "Tarif (Rp/kWh)", "Tagihan (Rp)", "kWh per Unit"])
for i in range(12):
    rr = 7 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ca = au.cell(row=rr, column=1, value=BULAN[i] + " 2026")
    ca.font = body_font; ca.fill = fill; ca.border = border; ca.alignment = left_mid
    for col, val in ((2, PRODUKSI[i]), (3, int(KONSUMSI[i])), (4, TARIF[i])):
        c = au.cell(row=rr, column=col, value=val); c.font = body_font; c.fill = fill
        c.border = border; c.number_format = money_fmt; c.alignment = right_mid
    kuning(au, rr, 5, money_fmt)          # Tagihan
    kuning(au, rr, 6, satu_desimal_fmt)   # kWh per Unit
    au.row_dimensions[rr].height = 18

# Blok 2 — Dekomposisi
section(au, 20, "Blok 2 — Dekomposisi Kenaikan Tagihan (Januari vs Desember)", 8)
dekom_rows = [
    ("Tagihan Januari (Rp)", "Rujukan ke Tagihan Januari di Blok 1.", money_fmt),
    ("Tagihan Desember (Rp)", "Rujukan ke Tagihan Desember di Blok 1.", money_fmt),
    ("Kenaikan Tagihan (Rp)", "Desember − Januari.", money_fmt),
    ("Kenaikan Tagihan (%)", "Kenaikan ÷ Tagihan Januari.", pct_fmt),
    ("Efek Volume (Rp)", "(Produksi Des − Produksi Jan) × kWh per Unit Jan × Tarif Jan.", money_fmt),
    ("Efek Tarif (Rp)", "Konsumsi Des × (Tarif Des − Tarif Jan).", money_fmt),
    ("Efek Efisiensi (Rp)", "Produksi Des × (kWh per Unit Des − kWh per Unit Jan) × Tarif Jan.", money_fmt),
    ("Pembuktian — Jumlah Ketiga Efek (Rp)", "Harus sama dengan Kenaikan Tagihan.", money_fmt),
]
for i, (uraian, ket, fmt) in enumerate(dekom_rows):
    rr = 21 + i
    au.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    a = au.cell(row=rr, column=1, value=uraian); a.font = label_font; a.border = border; a.alignment = left_mid
    for col in range(2, 5):
        c = au.cell(row=rr, column=col); c.border = border
    kuning(au, rr, 5, fmt)
    au.merge_cells(start_row=rr, start_column=6, end_row=rr, end_column=8)
    g = au.cell(row=rr, column=6, value=ket); g.font = body_font; g.border = border; g.alignment = left_mid
    for col in range(7, 9):
        c = au.cell(row=rr, column=col); c.border = border
    au.row_dimensions[rr].height = 18

# Blok 3 — Lini Mesin
section(au, 30, "Blok 3 — Lini Mesin", 8)
header_row(au, 31, ["Lini", "kWh per Unit Awal", "kWh per Unit Akhir", "Kenaikan kWh per Unit",
                     "Kenaikan (%)", "Produksi per Tahun (unit)", "Kelebihan kWh per Tahun",
                     "Potensi Hemat per Tahun (Rp)"])
for i, (nama, awal, akhir, prod_thn) in enumerate(LINI):
    rr = 32 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ca = au.cell(row=rr, column=1, value=nama)
    ca.font = body_font; ca.fill = fill; ca.border = border; ca.alignment = left_mid
    for col, val, fmt in ((2, float(awal), satu_desimal_fmt), (3, float(akhir), satu_desimal_fmt),
                          (6, prod_thn, money_fmt)):
        c = au.cell(row=rr, column=col, value=val); c.font = body_font; c.fill = fill
        c.border = border; c.number_format = fmt; c.alignment = right_mid
    kuning(au, rr, 4, satu_desimal_fmt)  # Kenaikan kWh per Unit
    kuning(au, rr, 5, pct_fmt)           # Kenaikan %
    kuning(au, rr, 7, money_fmt)         # Kelebihan kWh per Tahun
    kuning(au, rr, 8, money_fmt)         # Potensi Hemat per Tahun
    au.row_dimensions[rr].height = 18

# Blok 4 — Rekap
section(au, 37, "Blok 4 — Rekap", 8)
rekap_rows = [
    ("Lini Terburuk", "Lini dengan Kenaikan % tertinggi.", None),
    ("Potensi Penghematan Tahunan (Rp)", "Rujukan ke Potensi Hemat lini terburuk di Blok 3.", money_fmt),
    ("Kenaikan Tagihan (%)", "Rujukan ke Blok 2.", pct_fmt),
    ("Kenaikan Volume (%)", "(Produksi Des − Produksi Jan) ÷ Produksi Jan.", pct_fmt),
]
for i, (uraian, ket, fmt) in enumerate(rekap_rows):
    rr = 38 + i
    au.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=5)
    a = au.cell(row=rr, column=1, value=uraian); a.font = label_font; a.border = border; a.alignment = left_mid
    for col in range(2, 6):
        c = au.cell(row=rr, column=col); c.border = border
    kuning(au, rr, 6, fmt if fmt else money_fmt)
    au.merge_cells(start_row=rr, start_column=7, end_row=rr, end_column=8)
    g = au.cell(row=rr, column=7, value=ket); g.font = body_font; g.border = border; g.alignment = left_mid
    c = au.cell(row=rr, column=8); c.border = border
    au.row_dimensions[rr].height = 18

au.freeze_panes = "A7"

wb.save(OUT)
print(f"Saved: {OUT}")
print(f"Tagihan Jan {int(tagihan_jan):,} -> Des {int(tagihan_des):,} "
      f"(+{float(kenaikan_persen)*100:.0f}%); volume {int(efek_volume):,} + "
      f"tarif {int(efek_tarif):,} + efisiensi {int(efek_efisiensi):,} = {int(pembuktian):,}; "
      f"terburuk {terburuk['lini']} hemat {terburuk['potensi_hemat']:,}")

# ---------------- meta.json ----------------
meta = {
    "bulanan_harapan": bulanan_harapan,
    "dekomposisi_harapan": dekomposisi_harapan,
    "format": "xlsx",
    "hadiah_item_eksklusif": "EKS-15 Topi Fedora Eksklusif Direktur",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-20",
    "lini_harapan": lini_harapan,
    "rekap_harapan": rekap_harapan,
    "sheets": ["Instruksi", "Data Energi", "Audit Energi"],
    "skor_minimum": 80,
    "slug": "tantangan-ekstra-sulit-x-20-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-20",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-20 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print(f"Saved: {META}")
