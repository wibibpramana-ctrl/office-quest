#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-18 Office Quest (xlsx).

Turnaround retail: laba kontribusi per cabang, peringkat, rekomendasi
tutup/pertahankan, dan dampak ke laba perusahaan.

DESAIN (ditegaskan di sini; bila dilanggar, generator gagal keras):
- 8 cabang, laba kontribusi SEMUA BERBEDA (peringkat 1-8 tanpa seri),
  kelipatan Rp1.000.000.
- TEPAT 2 cabang laba kontribusi NEGATIF (Medan, Palembang) -> "Tutup".
- JEBAKAN KLASIK: Yogyakarta (+45jt, setelah alokasi -15jt) dan Makassar
  (+25jt, setelah alokasi -15jt) terlihat rugi setelah alokasi biaya pusat
  padahal kontribusinya positif -> harus "Pertahankan".
- Total alokasi 8 cabang = Total Biaya Bersama Kantor Pusat (Rp560.000.000).
- Laba perusahaan saat ini NEGATIF (Rp-75.000.000); sesudah rekomendasi
  Rp+10.000.000; dampak +Rp85.000.000.

Angka dalam jutaan rupiah di data mentah, dikali 1.000.000 di generator.
"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-18-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")
JT = 1_000_000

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
money = '#,##0'

# ---------- Data mentah (jutaan rupiah) ----------
# cabang, penjualan, HPP, biaya langsung, alokasi biaya pusat
DATA = [
    ("Jakarta Pusat", 900, 600, 120, 130),
    ("Bandung",       620, 420,  90,  85),
    ("Surabaya",      750, 500, 110, 110),
    ("Medan",         350, 290,  90,  40),
    ("Semarang",      480, 340,  70,  60),
    ("Yogyakarta",    380, 275,  60,  60),
    ("Makassar",      300, 225,  50,  40),
    ("Palembang",     280, 250,  85,  35),
]
TOTAL_BIAYA_PUSAT_JT = 560

# ---------- Hitung jawaban harapan + tegaskan desain ----------
cabang_harapan = []
for nama, pj, hpp, bl, al in DATA:
    kon = (pj - hpp - bl) * JT
    setlh = kon - al * JT
    cabang_harapan.append({
        "cabang": nama,
        "penjualan": pj * JT,
        "hpp": hpp * JT,
        "biaya_langsung": bl * JT,
        "alokasi_biaya_pusat": al * JT,
        "laba_kontribusi": kon,
        "laba_setelah_alokasi": setlh,
        "peringkat": 0,  # diisi di bawah
        "rekomendasi": "Tutup" if kon < 0 else "Pertahankan",
    })
kons = [c["laba_kontribusi"] for c in cabang_harapan]
assert len(set(kons)) == 8, "laba kontribusi harus semua berbeda (peringkat tanpa seri)"
assert all(k % JT == 0 for k in kons), "laba kontribusi harus kelipatan Rp1.000.000"
assert sum(1 for k in kons if k < 0) == 2, "tepat 2 cabang laba kontribusi negatif"
assert sum(1 for k in kons if k > 0) == 6, "tepat 6 cabang laba kontribusi positif"
jebakan = [c for c in cabang_harapan if c["laba_kontribusi"] > 0 and c["laba_setelah_alokasi"] < 0]
assert len(jebakan) >= 2, "minimal 2 cabang jebakan (kontribusi positif, setelah alokasi negatif)"
assert {c["cabang"] for c in jebakan} == {"Yogyakarta", "Makassar"}, "jebakan harus Yogyakarta + Makassar"
assert sum(c["alokasi_biaya_pusat"] for c in cabang_harapan) == TOTAL_BIAYA_PUSAT_JT * JT, \
    "total alokasi harus sama dengan total biaya pusat"
urut = sorted(cabang_harapan, key=lambda c: -c["laba_kontribusi"])
for i, c in enumerate(urut, 1):
    c["peringkat"] = i

total_kontribusi = sum(kons)
total_pusat = TOTAL_BIAYA_PUSAT_JT * JT
laba_saat_ini = total_kontribusi - total_pusat
total_dipertahankan = sum(c["laba_kontribusi"] for c in cabang_harapan if c["rekomendasi"] == "Pertahankan")
laba_sesudah = total_dipertahankan - total_pusat
dampak = laba_sesudah - laba_saat_ini
assert laba_saat_ini < 0, "laba perusahaan saat ini harus negatif (perusahaan sedang rugi)"
assert dampak > 0, "dampak rekomendasi harus > 0"
assert laba_sesudah > laba_saat_ini

rekap_harapan = {
    "total_laba_kontribusi": total_kontribusi,
    "total_biaya_pusat": total_pusat,
    "laba_saat_ini": laba_saat_ini,
    "total_kontribusi_dipertahankan": total_dipertahankan,
    "laba_sesudah": laba_sesudah,
    "dampak": dampak,
}

meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "hadiah_item_eksklusif": "EKS-14 Lencana Krisis Teratasi",
    "kode_tantangan": "X-18",
    "sheets": ["Instruksi", "Data Cabang", "Analisis Turnaround"],
    "skor_minimum": 80,
    "slug": "tantangan-ekstra-sulit-x-18-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-18",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-18 Office Quest",
    "type": "spreadsheet",
    "cabang_harapan": cabang_harapan,
    "rekap_harapan": rekap_harapan,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

# ---------- Helpers ----------
def judul_blok(ws, row, ncols, teks):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=teks)
    c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
    c.alignment = Alignment(vertical="center")

def header_baris(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN)
        c.alignment = center
        c.border = border
    ws.row_dimensions[row].height = 30

def sel_kuning(ws, row, col):
    c = ws.cell(row=row, column=col)
    c.fill = PatternFill("solid", fgColor=YELLOW)
    c.font = body_font
    c.border = border
    c.alignment = Alignment(vertical="center")
    c.number_format = money
    return c

def sel_isi(ws, row, col, val, fill=None, fmt=None, bold=False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name="Calibri", size=11, color=BLACK, bold=bold)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    c.border = border
    c.alignment = Alignment(vertical="center")
    if fmt:
        c.number_format = fmt
    return c

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-18 Office Quest"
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
c = ws["A1"]; c.value = "X-18 — Turnaround Retail yang Rugi: Cabang Mana Ditutup?"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-18"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Studi Kasus — Restrukturisasi Bisnis"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian) + EKS-14 Lencana Krisis Teratasi"),
    ("Syarat lulus", "Skor ≥ 80, termasuk rekomendasi yang konsisten dengan laba kontribusi hitungan sendiri"),
    ("Perkiraan", "Jebakan klasiknya nyata: cabang yang terlihat rugi setelah alokasi biaya pusat bisa jadi justru penopang laba."),
]
r = 4
for label, val in info:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    a = ws.cell(row=r, column=1, value=label); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    b = ws.cell(row=r, column=3, value=val); b.font = body_font; b.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 30 if r in (8, 9) else 18
    r += 1

r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Cerita"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Jaringan retail tempat Pak Bima bekerja merugi dua kuartal berturut-turut. Pemiliknya harus memutuskan sebelum kas habis: cabang mana yang ditutup, mana yang dipertahankan — dan mana yang masalahnya bukan di penjualan, tapi di biaya. Hati-hati: cabang yang terlihat rugi setelah dialokasikan biaya kantor pusat bisa jadi justru penopang laba perusahaan.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Analisis Turnaround”. Di sana ada 3 blok (Laba Kontribusi, Rekomendasi, Dampak); data mentahnya ada di sheet “Data Cabang” (8 cabang: penjualan, HPP, biaya langsung, dan alokasi biaya pusat per kuartal).",
    "2.  Isi Blok 1: Laba Kontribusi = Penjualan − HPP − Biaya Langsung — contoh untuk Jakarta Pusat (baris 7): =B7-C7-D7. Lalu Laba Setelah Alokasi = Laba Kontribusi − Biaya Pusat Dialokasikan — contoh: =E7-F7. Peringkat dari Laba Kontribusi (1 = tertinggi) — contoh: =RANK(E7,$E$7:$E$14,0).",
    "3.  Perhatikan: biaya bersama kantor pusat TIDAK HILANG walau cabang ditutup — jadi Laba Setelah Alokasi BUKAN patokan tutup. Cabang yang kontribusinya positif tetap menutup sebagian biaya pusat.",
    "4.  Isi Blok 2: Laba Kontribusi dirujuk dari Blok 1 — contoh untuk Jakarta Pusat (baris 18): =E7. Lalu Rekomendasi — contoh: =IF(B18<0,\"Tutup\",\"Pertahankan\") — “Tutup” HANYA bila Laba Kontribusi < 0.",
    "5.  Isi Blok 3: Total Laba Kontribusi Semua Cabang = SUM Laba Kontribusi 8 cabang — contoh: =SUM(E7:E14). Laba Perusahaan Saat Ini = Total Laba Kontribusi − Total Biaya Pusat — contoh: =E28-E29. Total Laba Kontribusi Cabang yang Dipertahankan = SUMIF atas Rekomendasi “Pertahankan” — contoh: =SUMIF($C$18:$C$25,\"Pertahankan\",$B$18:$B$25). Laba Perusahaan Sesudah Rekomendasi = Total Kontribusi Dipertahankan − Total Biaya Pusat — contoh: =E31-E29. Dampak ke Laba = Laba Sesudah − Laba Saat Ini — contoh: =E32-E30 (harus > 0).",
    "6.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 15.000 koin + EKS-14 Lencana Krisis Teratasi diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 42 if r in (18, 21) else 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning — laba kontribusi, laba setelah alokasi, dan peringkat 8 cabang; laba kontribusi rujukan dan rekomendasi 8 cabang; serta 5 angka dampak (total kontribusi, laba saat ini, total kontribusi dipertahankan, laba sesudah, dampak). Satu angka salah atau satu rekomendasi yang tidak sesuai laba kontribusinya mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Cabang ----------
ds = wb.create_sheet("Data Cabang")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:3"
for i, w in enumerate([24, 22, 20, 24, 26], 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "Data Cabang — 8 Cabang Retail (per Kuartal)"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "X-18  •  Turnaround Retail yang Rugi  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk menghitung di sheet Analisis Turnaround."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

judul_blok(ds, 5, 5, "Tabel Cabang — Penjualan, HPP, Biaya Langsung, dan Alokasi Biaya Pusat")
header_baris(ds, 6, ["Cabang", "Penjualan per Kuartal (Rp)", "HPP (Rp)", "Biaya Langsung Cabang (Rp)", "Biaya Pusat Dialokasikan (Rp)"])
for idx, ch in enumerate(cabang_harapan, 1):
    rr = 6 + idx
    fill = CREAM if idx % 2 == 1 else WHITE
    sel_isi(ds, rr, 1, ch["cabang"], fill=fill)
    sel_isi(ds, rr, 2, ch["penjualan"], fill=fill, fmt=money)
    sel_isi(ds, rr, 3, ch["hpp"], fill=fill, fmt=money)
    sel_isi(ds, rr, 4, ch["biaya_langsung"], fill=fill, fmt=money)
    sel_isi(ds, rr, 5, ch["alokasi_biaya_pusat"], fill=fill, fmt=money)
    ds.row_dimensions[rr].height = 16
ds.freeze_panes = "A7"

judul_blok(ds, 16, 5, "Total Biaya Bersama Kantor Pusat")
ds.merge_cells("A17:B17")
c = ds.cell(row=17, column=1, value="Total Biaya Bersama Kantor Pusat per Kuartal (Rp)")
c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
ds.cell(row=17, column=2).border = border
c = ds.cell(row=17, column=3, value=total_pusat); c.font = body_font; c.border = border
c.number_format = money; c.alignment = Alignment(vertical="center")
c = ds.cell(row=17, column=4, value="Jumlah alokasi 8 cabang di atas harus sama dengan angka ini.")
c.font = small_font; c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[17].height = 28

# ---------- Sheet 3: Analisis Turnaround ----------
an = wb.create_sheet("Analisis Turnaround")
an.sheet_properties.pageSetUpPr.fitToPage = True
an.page_setup.orientation = "landscape"; an.page_setup.paperSize = an.PAPERSIZE_A4
an.page_setup.fitToWidth = 1; an.page_setup.fitToHeight = 1
an.print_title_rows = "1:3"
for i, w in enumerate([22, 20, 18, 20, 20, 24, 20, 12], 1):
    an.column_dimensions[get_column_letter(i)].width = w

an.merge_cells("A1:H1")
c = an["A1"]; c.value = "Analisis Turnaround — Laba Kontribusi, Peringkat, dan Rekomendasi"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
an.row_dimensions[1].height = 30
an.merge_cells("A2:H2")
c = an["A2"]; c.value = "X-18  •  Turnaround Retail yang Rugi  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
an.row_dimensions[2].height = 18
an.merge_cells("A3:H3")
c = an["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Biaya pusat tidak hilang walau cabang ditutup — jangan jadikan Laba Setelah Alokasi patokan tutup."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
an.row_dimensions[3].height = 16

# ----- Blok 1: Laba Kontribusi (baris 7-14) -----
judul_blok(an, 5, 8, "Blok 1 — Laba Kontribusi per Cabang")
header_baris(an, 6, ["Cabang", "Penjualan (Rp)", "HPP (Rp)", "Biaya Langsung (Rp)",
                     "Laba Kontribusi (Rp)", "Biaya Pusat Dialokasikan (Rp)",
                     "Laba Setelah Alokasi (Rp)", "Peringkat"])
for idx, ch in enumerate(cabang_harapan, 1):
    rr = 6 + idx
    fill = CREAM if idx % 2 == 1 else WHITE
    sel_isi(an, rr, 1, ch["cabang"], fill=fill)
    sel_isi(an, rr, 2, ch["penjualan"], fill=fill, fmt=money)
    sel_isi(an, rr, 3, ch["hpp"], fill=fill, fmt=money)
    sel_isi(an, rr, 4, ch["biaya_langsung"], fill=fill, fmt=money)
    sel_kuning(an, rr, 5)  # Laba Kontribusi
    sel_isi(an, rr, 6, ch["alokasi_biaya_pusat"], fill=fill, fmt=money)
    sel_kuning(an, rr, 7)  # Laba Setelah Alokasi
    sel_kuning(an, rr, 8)  # Peringkat
    an.row_dimensions[rr].height = 16
an.freeze_panes = "A7"

# ----- Blok 2: Rekomendasi (baris 18-25) -----
judul_blok(an, 16, 8, "Blok 2 — Rekomendasi per Cabang")
header_baris(an, 17, ["Cabang", "Laba Kontribusi (Rp)", "Rekomendasi"])
for idx, ch in enumerate(cabang_harapan, 1):
    rr = 17 + idx
    fill = CREAM if idx % 2 == 1 else WHITE
    sel_isi(an, rr, 1, ch["cabang"], fill=fill)
    sel_kuning(an, rr, 2)  # Laba Kontribusi (rujukan Blok 1)
    sel_kuning(an, rr, 3)  # Rekomendasi
    an.cell(row=rr, column=3).number_format = "General"
    an.row_dimensions[rr].height = 16

# ----- Blok 3: Dampak (baris 28-33) -----
judul_blok(an, 27, 8, "Blok 3 — Dampak ke Laba Perusahaan")
blok3 = [
    (28, "Total Laba Kontribusi Semua Cabang (Rp)", "jawaban", "SUM Laba Kontribusi 8 cabang."),
    (29, "Total Biaya Bersama Kantor Pusat (Rp)", "terisi", "Menurut Data Cabang."),
    (30, "Laba Perusahaan Saat Ini (Rp)", "jawaban", "Total Kontribusi − Total Biaya Pusat."),
    (31, "Total Laba Kontribusi Cabang yang Dipertahankan (Rp)", "jawaban", "SUMIF Rekomendasi = “Pertahankan”."),
    (32, "Laba Perusahaan Sesudah Rekomendasi (Rp)", "jawaban", "Total Kontribusi Dipertahankan − Total Biaya Pusat."),
    (33, "Dampak ke Laba (Rp) — HARUS > 0", "jawaban", "Laba Sesudah − Laba Saat Ini."),
]
for rr, label, jenis, ket in blok3:
    an.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    c = an.cell(row=rr, column=1, value=label)
    c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2)
    c.alignment = Alignment(vertical="center"); c.border = border
    for col in (2, 3, 4):
        an.cell(row=rr, column=col).border = border
        an.cell(row=rr, column=col).fill = PatternFill("solid", fgColor=CREAM2)
    if jenis == "jawaban":
        sel_kuning(an, rr, 5)
    else:
        sel_isi(an, rr, 5, total_pusat, fmt=money)
    c = an.cell(row=rr, column=6, value=ket)
    c.font = small_font; c.alignment = Alignment(vertical="center", wrap_text=True)
    an.row_dimensions[rr].height = 18

wb.save(OUT)
print("Saved:", OUT)
print("Kontribusi:", {c["cabang"]: c["laba_kontribusi"] for c in cabang_harapan})
print("Jebakan:", [(c["cabang"], c["laba_kontribusi"], c["laba_setelah_alokasi"]) for c in jebakan])
print("Rekap:", rekap_harapan)
