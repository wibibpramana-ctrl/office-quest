#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-14 Office Quest (xlsx)."""
import json
import math
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-14-office-quest.xlsx")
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

# ---------- Data (satu sumber kebenaran) ----------
HARGA_JUAL = 15000
SEWA_BARU = 12000000
LABA_TARGET = 15000000

# Daftar biaya campuran: (nama, jumlah Rp, satuan, jenis).
# Urutan sengaja dicampur (tetap/variabel berselang) seperti daftar biaya nyata.
# Sewa tempat lama WAJIB baris pertama (C5) — dipakai contoh rumus Biaya Tetap sesudah.
BIAYA = [
    ("Sewa tempat lama", 6000000, "per bulan", "Tetap"),
    ("Tepung terigu", 1000, "per roti", "Variabel"),
    ("Gaji karyawan", 9000000, "per bulan", "Tetap"),
    ("Ragi", 500, "per roti", "Variabel"),
    ("Listrik & air", 1200000, "per bulan", "Tetap"),
    ("Mentega", 1000, "per roti", "Variabel"),
    ("Depresiasi oven", 1200000, "per bulan", "Tetap"),
    ("Gula pasir", 500, "per roti", "Variabel"),
    ("Iuran kebersihan", 200000, "per bulan", "Tetap"),
    ("Susu cair", 500, "per roti", "Variabel"),
    ("Biaya internet & telepon", 200000, "per bulan", "Tetap"),
    ("Telur", 500, "per roti", "Variabel"),
    ("Asuransi tempat", 100000, "per bulan", "Tetap"),
    ("Dus kemasan", 1000, "per roti", "Variabel"),
    ("Iuran keamanan", 100000, "per bulan", "Tetap"),
    ("Gas oven", 500, "per roti", "Variabel"),
    ("Cokelat meses", 500, "per roti", "Variabel"),
    ("Keju parut", 500, "per roti", "Variabel"),
    ("Plastik pembungkus", 500, "per roti", "Variabel"),
    ("Stiker label", 500, "per roti", "Variabel"),
]

SEWA_LAMA = BIAYA[0][1]
TETAP = sum(j for _, j, _, k in BIAYA if k == "Tetap")
VARIABEL = sum(j for _, j, _, k in BIAYA if k == "Variabel")
MARGIN = HARGA_JUAL - VARIABEL
TETAP_SESUDAH = TETAP - SEWA_LAMA + SEWA_BARU


def skenario(tetap):
    """Hitung margin, BEP unit, BEP rupiah, dan target unit untuk laba 15 juta."""
    bep_unit = Fraction(tetap, MARGIN)
    target = Fraction(tetap + LABA_TARGET, MARGIN)
    assert bep_unit.denominator == 1, f"BEP unit tidak bulat: {bep_unit}"
    assert target.denominator == 1, f"Target unit tidak bulat: {target}"
    return {
        "biaya_tetap": tetap,
        "biaya_variabel_per_roti": VARIABEL,
        "margin_kontribusi": MARGIN,
        "bep_unit": int(bep_unit),
        "bep_rupiah": int(bep_unit) * HARGA_JUAL,
        "target_unit_laba_15jt": int(target),
    }


SEBELUM = skenario(TETAP)
SESUDAH = skenario(TETAP_SESUDAH)
assert MARGIN > 0, "Margin kontribusi harus positif"
assert SESUDAH["bep_unit"] > SEBELUM["bep_unit"], "BEP sesudah harus lebih tinggi"
assert SESUDAH["target_unit_laba_15jt"] > SEBELUM["target_unit_laba_15jt"], "Target sesudah harus lebih tinggi"
assert all(j % 500 == 0 for _, j, _, _ in BIAYA), "Semua jumlah harus kelipatan 500"

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-14 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, per_baris=110):
    """Perkiraan tinggi baris (pt) untuk teks wrap di 6 kolom lebar 22."""
    return max(28, 14 * math.ceil(len(teks) / per_baris))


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
c = ws["A1"]; c.value = "U-14 — Titik Impas Pabrik Roti yang Mau Membesar"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-14"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Miko"),
    ("Jenis", "Analisis — studi kasus manufaktur kecil"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Keputusan pindah tempat bergantung penuh pada tabel ini."),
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
cerita = "Pabrik roti rumahan langganan kantor mau menyewa tempat yang lebih besar. Sewanya naik, tapi kapasitas produksinya juga naik. Miko minta dihitung: berapa roti yang wajib terjual tiap bulan hanya untuk tidak rugi — sebelum dan sesudah pindah tempat?"
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita); c.font = body_font; c.alignment = wrap
h = tinggi_teks(cerita); ws.row_dimensions[r].height = h // 2; ws.row_dimensions[r+1].height = h - h // 2
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Titik Impas”. Di sana ada daftar 20 biaya campuran (No, Biaya, Jumlah, Satuan) — Harga Jual per Roti dan Sewa Tempat Baru sudah terisi di bawah tabel.",
    "2.  Isi kolom “Jenis” (kuning) tiap baris: “Tetap” bila biayanya sama tiap bulan apa pun jumlah roti yang dibuat, “Variabel” bila biayanya berubah mengikuti jumlah roti — contoh: sewa dan gaji itu Tetap, tepung dan kemasan itu Variabel. Tulis tepat “Tetap” atau “Variabel”.",
    "3.  Isi blok “Sebelum Pindah”: “Biaya Tetap per Bulan” dengan SUMIF “Tetap” — contoh: =SUMIF(E5:E24,\"Tetap\",C5:C24); “Biaya Variabel per Roti” dengan SUMIF “Variabel” — contoh: =SUMIF(E5:E24,\"Variabel\",C5:C24); “Margin Kontribusi per Roti” = Harga Jual − Biaya Variabel — contoh: =E27-E32; “Titik Impas (unit)” = Biaya Tetap ÷ Margin — contoh: =E31/E33; “Titik Impas (Rp)” = unit × Harga Jual — contoh: =E34*E27; “Target Penjualan untuk Laba 15.000.000 (unit)” = (Biaya Tetap + 15.000.000) ÷ Margin — contoh: =(E31+15000000)/E33.",
    "4.  Isi blok “Sesudah Pindah”: “Biaya Tetap per Bulan” baru = Biaya Tetap lama − Sewa Lama + Sewa Baru — contoh: =E31-C5+E28 (Sewa Lama di C5, Sewa Baru di E28); “Biaya Variabel per Roti” dan “Margin Kontribusi per Roti” tidak berubah — contoh: =E32 dan =E33; lalu hitung ulang Titik Impas dan Target dengan rumus yang sama — contoh: =E39/E41, =E42*E27, =(E39+15000000)/E41.",
    "5.  Periksa: Titik Impas dan Target sesudah pindah harus lebih tinggi dari sebelum — bila tidak, ada yang salah. Semua jawaban harus bilangan bulat (tidak ada pecahan roti).",
    "6.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 70 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = tinggi_teks(s); r += 1
r += 1
catatan = "Catatan penilaian: yang diperiksa adalah kolom “Jenis” tiap baris biaya (tepat “Tetap” atau “Variabel”) serta kedua blok skenario — tiap SUMIF, margin, titik impas unit dan rupiah, dan target laba 15 juta harus tepat. Satu sel salah mengurangi skor; syarat lulus skor ≥ 70."
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan); c.font = small_font; c.alignment = wrap
h = tinggi_teks(catatan); ws.row_dimensions[r].height = h // 2; ws.row_dimensions[r+1].height = h - h // 2

# ---------- Sheet 2: Titik Impas ----------
ds = wb.create_sheet("Titik Impas")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
for i, w in enumerate([6, 32, 18, 14, 16], 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "Titik Impas — Pabrik Roti Rumahan"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "U-14  •  Titik Impas Pabrik Roti yang Mau Membesar  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Isi kolom “Jenis” (kuning) tiap baris biaya, lalu isi kedua blok skenario di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No", "Biaya", "Jumlah (Rp)", "Satuan", "Jenis"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(BIAYA)
for idx, (nama, jumlah, satuan, _jenis) in enumerate(BIAYA, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=idx); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=2, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ds.cell(row=rr, column=3, value=jumlah); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    c = ds.cell(row=rr, column=4, value=satuan); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    # Kolom Jenis: kosong, kuning — diisi pemain ("Tetap" atau "Variabel").
    c = ds.cell(row=rr, column=5, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:E{last}"


def blok_judul(row, teks):
    ds.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    c = ds.cell(row=row, column=1, value=teks)
    c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
    ds.row_dimensions[row].height = 20


def blok_baris(row, label, nilai=None, jawaban=False, tebal=False):
    ds.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    c = ds.cell(row=row, column=1, value=label)
    c.font = Font(name="Calibri", size=11, bold=tebal, color=BLACK) if tebal else body_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 5):
        cc = ds.cell(row=row, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    c = ds.cell(row=row, column=5, value=nilai)
    c.number_format = "#,##0"; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="right")
    if jawaban:
        c.fill = PatternFill("solid", fgColor=YELLOW)
    else:
        c.fill = PatternFill("solid", fgColor=CREAM)
    ds.row_dimensions[row].height = 16


# Blok Data: baris 25 pemisah, heading 26, Harga Jual 27, Sewa Baru 28.
blok_judul(26, "Data — Harga Jual dan Sewa Baru")
blok_baris(27, "Harga Jual per Roti", HARGA_JUAL, jawaban=False)
blok_baris(28, "Sewa Tempat Baru (per bulan)", SEWA_BARU, jawaban=False)

# Blok Sebelum Pindah: baris 29 pemisah, heading 30, jawaban 31-36.
blok_judul(30, "Sebelum Pindah — Tempat Lama")
blok_baris(31, "Biaya Tetap per Bulan", None, jawaban=True)
blok_baris(32, "Biaya Variabel per Roti", None, jawaban=True)
blok_baris(33, "Margin Kontribusi per Roti", None, jawaban=True)
blok_baris(34, "Titik Impas (unit)", None, jawaban=True)
blok_baris(35, "Titik Impas (Rp)", None, jawaban=True)
blok_baris(36, "Target Penjualan untuk Laba 15.000.000 (unit)", None, jawaban=True)

# Blok Sesudah Pindah: baris 37 pemisah, heading 38, jawaban 39-44.
blok_judul(38, "Sesudah Pindah — Tempat Baru")
blok_baris(39, "Biaya Tetap per Bulan", None, jawaban=True)
blok_baris(40, "Biaya Variabel per Roti", None, jawaban=True)
blok_baris(41, "Margin Kontribusi per Roti", None, jawaban=True)
blok_baris(42, "Titik Impas (unit)", None, jawaban=True)
blok_baris(43, "Titik Impas (Rp)", None, jawaban=True)
blok_baris(44, "Target Penjualan untuk Laba 15.000.000 (unit)", None, jawaban=True)

ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran dengan generator) ----------
biaya_harapan = [
    {"biaya": nama, "jumlah": jumlah, "satuan": satuan, "jenis": jenis}
    for nama, jumlah, satuan, jenis in BIAYA
]
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-14",
    "sheets": ["Instruksi", "Titik Impas"],
    "skor_minimum": 70,
    "slug": "tantangan-sulit-u-14-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-14",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-14 Office Quest",
    "type": "spreadsheet",
    "biaya_harapan": biaya_harapan,
    "harga_jual_per_roti": HARGA_JUAL,
    "sewa_lama": SEWA_LAMA,
    "sewa_baru": SEWA_BARU,
    "sebelum": SEBELUM,
    "sesudah": SESUDAH,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Biaya: {len(BIAYA)} baris, baris {first}..{last}; Tetap {sum(1 for x in BIAYA if x[3]=='Tetap')}, Variabel {sum(1 for x in BIAYA if x[3]=='Variabel')}")
print(f"Sebelum: {SEBELUM}")
print(f"Sesudah: {SESUDAH}")
print(f"BEP naik {SESUDAH['bep_unit'] - SEBELUM['bep_unit']} roti; target naik {SESUDAH['target_unit_laba_15jt'] - SEBELUM['target_unit_laba_15jt']} roti")
wb.save(OUT)
print("Saved:", OUT)
