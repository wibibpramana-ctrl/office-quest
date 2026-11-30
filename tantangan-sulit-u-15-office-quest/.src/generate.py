#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-15 Office Quest (xlsx).

Tiga sheet: "Instruksi", "Biaya Proyek" (120 baris biaya, 6 jenis biaya
bersama, tabel acuan dasar alokasi di kanan atas G:K), dan "Alokasi per
Blok" (tabel alokasi 6 jenis + blok Laba per Blok + Blok dengan Laba
Terbesar). Generator juga menulis meta.json dari data yang sama
(satu sumber kebenaran).
"""
import json
import os
import random
from datetime import date
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-15-office-quest.xlsx")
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
date_fmt = "DD/MM/YYYY"

# ---------- Data rancangan ----------
# (jenis biaya, dasar alokasi, total target, rentang per baris dalam unit 20.000)
JENIS = [
    ("Sewa crane", "Luas", 120_000_000, 100, 500),
    ("Upah mandor", "Jam kerja", 90_000_000, 75, 400),
    ("Listrik proyek", "Luas", 60_000_000, 50, 250),
    ("Material bersama", "Pemakaian material", 150_000_000, 150, 600),
    ("Biaya keamanan", "Jam kerja", 48_000_000, 40, 220),
    ("Sewa alat berat", "Pemakaian material", 72_000_000, 60, 300),
]
UNIT = 20_000  # semua jumlah kelipatan 20.000 -> semua alokasi bilangan bulat
DASAR = {  # dasar alokasi per blok (dari tugas)
    "Luas": {"A": 400, "B": 350, "C": 250, "total": 1000, "satuan": "m²"},
    "Jam kerja": {"A": 1200, "B": 900, "C": 900, "total": 3000, "satuan": "jam"},
    "Pemakaian material": {"A": 800, "B": 700, "C": 500, "total": 2000, "satuan": "kg"},
}
DASAR_URUT = ["Luas", "Jam kerja", "Pemakaian material"]
PENDAPATAN = {"A": 450_000_000, "B": 380_000_000, "C": 300_000_000}

KETERANGAN = {
    "Sewa crane": [
        "Sewa crane tower minggu ke-1", "Sewa crane mobile",
        "Sewa crane tower minggu ke-2", "Operator crane",
        "Sewa crane tower minggu ke-3", "Sewa crane mobile — angkut baja",
        "Sewa crane tower minggu ke-4", "Sewa crane — lembur akhir pekan",
    ],
    "Upah mandor": [
        "Upah mandor minggu ke-1", "Upah mandor — Blok A",
        "Upah mandor minggu ke-2", "Upah mandor — Blok B",
        "Upah mandor minggu ke-3", "Upah mandor — Blok C",
        "Upah mandor minggu ke-4", "Upah mandor — lembur",
    ],
    "Listrik proyek": [
        "Listrik proyek — lampu kerja", "Listrik proyek — genset",
        "Listrik proyek — pompa air", "Listrik proyek — alat las",
        "Listrik proyek — kantor proyek", "Listrik proyek — genset cadangan",
        "Listrik proyek — lampu malam", "Listrik proyek — alat potong",
    ],
    "Material bersama": [
        "Material bersama — semen", "Material bersama — pasir",
        "Material bersama — baja ringan", "Material bersama — cat dasar",
        "Material bersama — kerikil", "Material bersama — bata ringan",
        "Material bersama — pipa", "Material bersama — kayu bekisting",
    ],
    "Biaya keamanan": [
        "Biaya keamanan — satpam siang", "Biaya keamanan — satpam malam",
        "Biaya keamanan — CCTV", "Biaya keamanan — pagar sementara",
        "Biaya keamanan — satpam akhir pekan", "Biaya keamanan — lampu sorot",
        "Biaya keamanan — kunci gembok", "Biaya keamanan — patroli malam",
    ],
    "Sewa alat berat": [
        "Sewa alat berat — ekskavator", "Sewa alat berat — buldoser",
        "Sewa alat berat — truk molen", "Sewa alat berat — vibro roller",
        "Sewa alat berat — ekskavator mini", "Sewa alat berat — dump truck",
        "Sewa alat berat — forklift", "Sewa alat berat — genset besar",
    ],
}


def bangun_baris_jenis(nama, total, rendah, tinggi, seed_awal):
    """20 baris (unit 20.000) yang jumlahnya tepat total; baris terakhir
    harus tetap dalam rentang yang wajar, kalau tidak coba seed berikut."""
    target_unit = total // UNIT
    for seed in range(seed_awal, seed_awal + 500):
        rng = random.Random(seed)
        nilai = [rng.randint(rendah, tinggi) for _ in range(19)]
        terakhir = target_unit - sum(nilai)
        if rendah <= terakhir <= tinggi:
            return [v * UNIT for v in nilai] + [terakhir * UNIT]
    raise AssertionError(f"tidak ketemu baris untuk {nama}")


# 20 baris per jenis; tiap jenis seed sendiri supaya deterministik.
baris_biaya = []  # (jenis, tanggal, keterangan, jumlah)
for idx, (nama, dasar, total, rendah, tinggi) in enumerate(JENIS):
    jumlahs = bangun_baris_jenis(nama, total, rendah, tinggi, 100 + idx * 10)
    assert sum(jumlahs) == total, (nama, sum(jumlahs))
    assert all(j % UNIT == 0 for j in jumlahs)
    rng_ket = random.Random(900 + idx)
    for jml in jumlahs:
        baris_biaya.append((nama, rng_ket.choice(KETERANGAN[nama]), jml))
assert len(baris_biaya) == 120

# Tanggal acak November 2026, lalu semua baris diacak urutannya (SUMIF wajib).
rng_tgl = random.Random(500)
baris_biaya = [
    (nama, date(2026, 11, rng_tgl.randint(1, 30)), ket, jml)
    for nama, ket, jml in baris_biaya
]
random.Random(7).shuffle(baris_biaya)

# ---------- Jawaban harapan (dihitung dari data yang sama) ----------
def alokasi_jenis(total, dasar):
    d = DASAR[dasar]
    out = {}
    for blok in "ABC":
        v = Fraction(total * d[blok], d["total"])
        assert v.denominator == 1, (total, dasar, blok, v)
        out[blok] = int(v)
    return out


alokasi_harapan = []
total_biaya_blok = {"A": 0, "B": 0, "C": 0}
for nama, dasar, total, _, _ in JENIS:
    al = alokasi_jenis(total, dasar)
    alokasi_harapan.append({
        "jenis_biaya": nama,
        "dasar_alokasi": dasar,
        "total": total,
        "blok_a": al["A"],
        "blok_b": al["B"],
        "blok_c": al["C"],
    })
    for blok in "ABC":
        total_biaya_blok[blok] += al[blok]

laba_per_blok = []
for blok in "ABC":
    laba_per_blok.append({
        "blok": f"Blok {blok}",
        "total_biaya": total_biaya_blok[blok],
        "pendapatan": PENDAPATAN[blok],
        "laba": PENDAPATAN[blok] - total_biaya_blok[blok],
    })
laba_nilai = [e["laba"] for e in laba_per_blok]
assert len(set(laba_nilai)) == 3, "laba per blok harus berbeda"
assert all(v > 0 for v in laba_nilai), "semua laba harus positif"
blok_terbesar = max(laba_per_blok, key=lambda e: e["laba"])["blok"]
terurut = sorted(laba_nilai, reverse=True)
assert terurut[0] - terurut[1] >= 10_000_000, "blok terbesar harus unggul >= 10 juta"

# ---------- Workbook ----------
wb = Workbook()
wb.properties.title = "Tantangan Sulit U-15 Office Quest"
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
c = ws["A1"]; c.value = "U-15 — Alokasi Biaya Proyek Konstruksi per Blok"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-15"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Keuangan & Anggaran — studi kasus konstruksi"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Satu biaya, satu dasar alokasi — mencampur dasarnya membuat semua laba blok salah."),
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
    "Developer \u201cBangun Ruko Jaya\u201d membangun 3 blok ruko sekaligus \u2014 Blok A, Blok B, "
    "dan Blok C. Biaya bersama seperti sewa crane, upah mandor, dan listrik proyek selama ini "
    "dibebankan asal-asalan, jadi laba tiap blok tidak pernah jelas. Pak Bima minta semua biaya "
    "bersama dialokasikan ke tiap blok dengan dasar yang benar, supaya laba per blok bisa "
    "dipertanggungjawabkan."
)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita); c.font = body_font; c.alignment = wrap
h = tinggi_teks(cerita, chars_per_line=110)
ws.row_dimensions[r].height = -(-h // 2); ws.row_dimensions[r + 1].height = -(-h // 2)
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cBiaya Proyek\u201d. Di sana ada 120 baris biaya proyek (No, Tanggal, Jenis Biaya, Keterangan, Jumlah) untuk 3 blok ruko \u2014 Blok A, Blok B, dan Blok C. Di kanan atas sheet itu ada tabel acuan dasar alokasi per blok.",
    "2.  Isi kolom \u201cTotal Biaya\u201d di sheet \u201cAlokasi per Blok\u201d dengan SUMIF dari sheet \u201cBiaya Proyek\u201d \u2014 contoh untuk \u201cSewa crane\u201d (baris 5): =SUMIF('Biaya Proyek'!C5:C124,\"Sewa crane\",'Biaya Proyek'!E5:E124).",
    "3.  Isi alokasi Blok A/B/C tiap jenis dengan Total \u00d7 (dasar blok \u00f7 total dasar) dari tabel acuan di kanan atas sheet \u201cBiaya Proyek\u201d \u2014 contoh untuk \u201cSewa crane\u201d (dasar Luas) baris 5: Blok A =C5*'Biaya Proyek'!H$5/'Biaya Proyek'!K$5, Blok B =C5*'Biaya Proyek'!I$5/'Biaya Proyek'!K$5, Blok C =C5*'Biaya Proyek'!J$5/'Biaya Proyek'!K$5. PERHATIAN: tiap jenis biaya punya SATU dasar alokasi \u2014 Sewa crane \u2192 Luas, Upah mandor \u2192 Jam kerja, Listrik proyek \u2192 Luas, Material bersama \u2192 Pemakaian material, Biaya keamanan \u2192 Jam kerja, Sewa alat berat \u2192 Pemakaian material. Mencampur dasarnya membuat semua laba blok salah. Dasar acuannya: Luas A 400 / B 350 / C 250 m\u00b2 (total 1.000), Jam kerja A 1.200 / B 900 / C 900 jam (total 3.000), Pemakaian material A 800 / B 700 / C 500 kg (total 2.000).",
    "4.  Isi kolom \u201cTotal Biaya\u201d di blok \u201cLaba per Blok\u201d dengan SUM dari kolom alokasinya \u2014 contoh untuk Blok A: =SUM(D5:D10).",
    "5.  Isi kolom \u201cLaba\u201d tiap blok dengan Pendapatan dikurangi Total Biaya \u2014 contoh untuk Blok A: =C14-B14. Pendapatan tiap blok sudah terisi.",
    "6.  Isi \u201cBlok dengan Laba Terbesar\u201d dengan nama blok yang labanya paling besar (\u201cBlok A\u201d, \u201cBlok B\u201d, atau \u201cBlok C\u201d), lalu simpan dan unggah. Skor \u2265 80 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, tinggi_teks(s, chars_per_line=120) + 4); r += 1
r += 1
catatan = (
    "Catatan penilaian: yang diperiksa adalah Total Biaya tiap jenis (SUMIF dari sheet Biaya "
    "Proyek), alokasi Blok A/B/C tiap jenis (dasar alokasi harus benar untuk tiap jenis \u2014 "
    "Luas, Jam kerja, atau Pemakaian material), Total Biaya tiap blok, Laba tiap blok, dan nama "
    "Blok dengan Laba Terbesar. Satu sel salah mengurangi skor."
)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan); c.font = small_font; c.alignment = wrap
h = tinggi_teks(catatan, chars_per_line=100)  # sengaja konservatif (pelajaran U-13): teks merge tidak boleh terpotong
ws.row_dimensions[r].height = -(-h // 2); ws.row_dimensions[r + 1].height = -(-h // 2)

# ---------- Sheet 2: Biaya Proyek ----------
bp = wb.create_sheet("Biaya Proyek")
bp.sheet_properties.pageSetUpPr.fitToPage = True
bp.page_setup.orientation = "landscape"; bp.page_setup.paperSize = bp.PAPERSIZE_A4
bp.page_setup.fitToWidth = 1; bp.page_setup.fitToHeight = 0
bp.print_title_rows = "1:4"
widths_bp = {"A": 8, "B": 14, "C": 20, "D": 42, "E": 18, "F": 3, "G": 24, "H": 12, "I": 12, "J": 12, "K": 12}
for col, w in widths_bp.items():
    bp.column_dimensions[col].width = w

bp.merge_cells("A1:E1")
c = bp["A1"]; c.value = "Biaya Proyek — Pembangunan 3 Blok Ruko"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
bp.row_dimensions[1].height = 30
bp.merge_cells("A2:E2")
c = bp["A2"]; c.value = "U-15  •  Alokasi Biaya Proyek Konstruksi per Blok  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
bp.row_dimensions[2].height = 18
bp.merge_cells("A3:E3")
c = bp["A3"]; c.value = "120 baris biaya bersama. Jumlah tiap jenis dijumlahkan dengan SUMIF di sheet \u201cAlokasi per Blok\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
bp.row_dimensions[3].height = 16

# Tabel acuan dasar alokasi (kanan atas, kolom G:K) — pola tabel tarif U-02.
bp.merge_cells("G1:K1")
c = bp["G1"]; c.value = "Dasar Alokasi per Blok"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
bp.merge_cells("G2:K2")
c = bp["G2"]; c.value = "Acuan — berdasarkan jenis biaya"; c.font = sub_font
c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
bp.merge_cells("G3:K3")
c = bp["G3"]; c.value = "Pakai pembagian dari tabel ini untuk alokasi tiap jenis."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
for i, h in enumerate(["Dasar", "Blok A", "Blok B", "Blok C", "Total"], 7):
    c = bp.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
bp.row_dimensions[4].height = 22
for idx, dasar in enumerate(DASAR_URUT):
    rr = 5 + idx
    d = DASAR[dasar]
    label = f"{dasar} ({d['satuan']})"
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = bp.cell(row=rr, column=7, value=label); c.font = body_font; c.fill = fill; c.border = border
    for col, blok in zip((8, 9, 10), "ABC"):
        c = bp.cell(row=rr, column=col, value=d[blok]); c.font = body_font; c.fill = fill; c.border = border
        c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="center")
    c = bp.cell(row=rr, column=11, value=d["total"]); c.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
    c.fill = fill; c.border = border; c.number_format = "#,##0"
    c.alignment = Alignment(vertical="center", horizontal="center")
    bp.row_dimensions[rr].height = 16

headers_bp = ["No", "Tanggal", "Jenis Biaya", "Keterangan", "Jumlah (Rp)"]
for i, h in enumerate(headers_bp, 1):
    c = bp.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border

first, last = 5, 4 + len(baris_biaya)
for idx, (nama, tgl, ket, jml) in enumerate(baris_biaya, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = bp.cell(row=rr, column=1, value=idx); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = bp.cell(row=rr, column=2, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = date_fmt; c.alignment = Alignment(vertical="center", horizontal="center")
    c = bp.cell(row=rr, column=3, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = bp.cell(row=rr, column=4, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = bp.cell(row=rr, column=5, value=jml); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    bp.row_dimensions[rr].height = 16

bp.freeze_panes = "A5"
bp.auto_filter.ref = f"A4:E{last}"
bp.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Alokasi per Blok ----------
al = wb.create_sheet("Alokasi per Blok")
al.sheet_properties.pageSetUpPr.fitToPage = True
al.page_setup.orientation = "portrait"; al.page_setup.paperSize = al.PAPERSIZE_A4
al.page_setup.fitToWidth = 1; al.page_setup.fitToHeight = 1
al.print_title_rows = "1:4"
for i, w in enumerate([22, 20, 20, 20, 20, 20], 1):
    al.column_dimensions[get_column_letter(i)].width = w

al.merge_cells("A1:F1")
c = al["A1"]; c.value = "Alokasi Biaya per Blok"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
al.row_dimensions[1].height = 30
al.merge_cells("A2:F2")
c = al["A2"]; c.value = "U-15  •  Alokasi Biaya Proyek Konstruksi per Blok  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
al.row_dimensions[2].height = 18
al.merge_cells("A3:F3")
c = al["A3"]; c.value = "Isi sel kuning: Total Biaya dengan SUMIF dari sheet \u201cBiaya Proyek\u201d, alokasi Blok A/B/C dengan Total \u00d7 (dasar blok \u00f7 total dasar) sesuai Dasar Alokasi tiap jenis."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
al.row_dimensions[3].height = 28

headers_al = ["Jenis Biaya", "Dasar Alokasi", "Total Biaya (Rp)", "Blok A (Rp)", "Blok B (Rp)", "Blok C (Rp)"]
for i, h in enumerate(headers_al, 1):
    c = al.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
al.row_dimensions[4].height = 22

for idx, (nama, dasar, total, _, _) in enumerate(JENIS, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = al.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = al.cell(row=rr, column=2, value=dasar); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    # Kolom jawaban C–F: kosong + kuning.
    for col in range(3, 7):
        c = al.cell(row=rr, column=col)
        c.value = None
        c.fill = PatternFill("solid", fgColor=YELLOW)
        c.border = border
        c.number_format = money_fmt
        c.alignment = Alignment(vertical="center", horizontal="right")
    al.row_dimensions[rr].height = 16

# Blok "Laba per Blok" (baris 12 judul, 13 header, 14–16 blok, 17 total).
al.merge_cells("A12:F12")
c = al["A12"]; c.value = "Laba per Blok"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
al.row_dimensions[12].height = 20
for i, h in enumerate(["Blok", "Total Biaya (Rp)", "Pendapatan (Rp)", "Laba (Rp)"], 1):
    col = i if i < 4 else 4
    if i == 4:
        al.merge_cells("D13:F13")
    c = al.cell(row=13, column=col, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
al.row_dimensions[13].height = 22

for idx, e in enumerate(laba_per_blok, 1):
    rr = 13 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = al.cell(row=rr, column=1, value=e["blok"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    # B Total Biaya: kuning kosong; C Pendapatan: terisi; D–F Laba: kuning kosong (digabung).
    c = al.cell(row=rr, column=2); c.value = None
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    c = al.cell(row=rr, column=3, value=e["pendapatan"]); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    al.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=6)
    c = al.cell(row=rr, column=4); c.value = None
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    al.row_dimensions[rr].height = 16

# Baris total (terisi — jumlah dari baris blok; bukan sel jawaban).
rr = 17
c = al.cell(row=rr, column=1, value="Total"); c.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center")
c = al.cell(row=rr, column=2, value=sum(total_biaya_blok.values())); c.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
c = al.cell(row=rr, column=3, value=sum(PENDAPATAN.values())); c.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
al.merge_cells("D17:F17")
c = al.cell(row=rr, column=4, value=sum(laba_nilai)); c.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
al.row_dimensions[rr].height = 16

# Blok dengan Laba Terbesar (baris 19).
al.merge_cells("A19:C19")
c = al["A19"]; c.value = "Blok dengan Laba Terbesar"; c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
al.merge_cells("D19:F19")
c = al.cell(row=19, column=4); c.value = None
c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.font = body_font; c.alignment = Alignment(vertical="center", horizontal="center")
al.row_dimensions[19].height = 18

al.freeze_panes = "A5"
al.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "alokasi_harapan": alokasi_harapan,
    "blok_laba_terbesar": blok_terbesar,
    "dasar_alokasi": {
        "blok_a": {"luas_m2": 400, "jam_kerja": 1200, "material_kg": 800},
        "blok_b": {"luas_m2": 350, "jam_kerja": 900, "material_kg": 700},
        "blok_c": {"luas_m2": 250, "jam_kerja": 900, "material_kg": 500},
    },
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-15",
    "laba_per_blok": laba_per_blok,
    "pendapatan_per_blok": [
        {"blok": f"Blok {b}", "pendapatan": PENDAPATAN[b]} for b in "ABC"
    ],
    "sheets": ["Instruksi", "Biaya Proyek", "Alokasi per Blok"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-15-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-15",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-15 Office Quest",
    "total_biaya_per_blok": [
        {"blok": f"Blok {b}", "total_biaya": total_biaya_blok[b]} for b in "ABC"
    ],
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(baris_biaya)} baris biaya, baris {first}..{last}")
print(f"Total biaya per blok: A {total_biaya_blok['A']:,}  B {total_biaya_blok['B']:,}  C {total_biaya_blok['C']:,}")
print(f"Laba per blok: A {laba_per_blok[0]['laba']:,}  B {laba_per_blok[1]['laba']:,}  C {laba_per_blok[2]['laba']:,}  terbesar: {blok_terbesar}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
