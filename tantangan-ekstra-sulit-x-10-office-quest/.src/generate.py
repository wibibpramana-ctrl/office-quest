#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-10 Office Quest (xlsx).

Desain angka (dihitung dengan Fraction sebelum menulis generator):
- Total Utang Rp6.000.000.000; EBITDA Rp1.000.000.000; Batas Kovenan 4,0x.
  Rasio = 6,0x > 4,0x -> Status "Melanggar".
- Bunga pinjaman saat ini 12%/tahun; sisa tenor 3 tahun.
- Proyeksi Arus Kas Operasi Tahun 1-5: 2.000 / 2.100 / 2.200 / 2.300 / 2.400 jt.
- Skenario A - Perpanjangan Tenor: tenor 8 tahun, bunga tetap 12%.
  Cicilan pokok Rp750.000.000/tahun. Angsuran Tahun 1 Rp1.470.000.000
  <= AKO Tahun 1 Rp2.000.000.000; lolos di SEMUA tahun yang diuji (1-5).
  Tahun 6-8 tidak ada proyeksi -> Mampu? = "Tidak diuji".
  Total bunga A Rp3.240.000.000.
- Skenario B - Penurunan Bunga: tenor 3 tahun, bunga 6%.
  Cicilan pokok Rp2.000.000.000/tahun. Angsuran Tahun 1 Rp2.360.000.000
  > AKO Tahun 1 Rp2.000.000.000 -> GAGAL di Tahun 1 (dan Tahun 2).
  Total bunga B Rp720.000.000.
- Keputusan: "A" (satu-satunya yang lolos). Trade-off: total bunga A > B
  karena tenor lebih panjang, tetapi A satu-satunya yang mampu dibayar.
- Semua nilai uang kelipatan Rp1.000.000; bunga menurun tiap tahun di kedua
  skenario; Saldo Akhir tahun terakhir = 0 di kedua skenario.
"""
import json
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-10-office-quest.xlsx")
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
rasio_fmt = "0.0"

# ---------------- Desain (satu sumber kebenaran) ----------------
TOTAL_UTANG = 6_000_000_000
EBITDA = 1_000_000_000
BATAS_KOVENAN = Fraction(4, 1)
BUNGA_SAAT_INI = Fraction(12, 100)
SISA_TENOR = 3
AKO = [2_000_000_000, 2_100_000_000, 2_200_000_000, 2_300_000_000, 2_400_000_000]
SKENARIO = {
    "a": {"label": "A — Perpanjangan Tenor", "tenor": 8, "bunga_persen": 12},
    "b": {"label": "B — Penurunan Bunga", "tenor": 3, "bunga_persen": 6},
}
URUTAN = ["a", "b"]


def hitung_amortisasi(tenor, bunga_persen):
    """Jadwal amortisasi: cicilan pokok sama tiap tahun, bunga menurun."""
    bunga = Fraction(bunga_persen, 100)
    pokok = Fraction(TOTAL_UTANG, tenor)
    assert pokok.denominator == 1, "cicilan pokok bukan bilangan bulat"
    pokok = int(pokok)
    saldo = TOTAL_UTANG
    out = []
    for t in range(1, tenor + 1):
        b = saldo * bunga
        assert b.denominator == 1, "bunga bukan bilangan bulat"
        b = int(b)
        total = b + pokok
        akhir = saldo - pokok
        ak = AKO[t - 1] if t <= len(AKO) else None
        mampu = "Tidak diuji" if ak is None else ("Ya" if total <= ak else "Tidak")
        out.append({
            "tahun": t,
            "saldo_awal": saldo,
            "bunga": b,
            "cicilan_pokok": pokok,
            "total_angsuran": total,
            "saldo_akhir": akhir,
            "arus_kas_operasi": ak,
            "mampu": mampu,
        })
        saldo = akhir
    return out


RASIO = Fraction(TOTAL_UTANG, EBITDA)
STATUS = "Melanggar" if RASIO > BATAS_KOVENAN else "Aman"
HARAPAN = {}
for key in URUTAN:
    s = SKENARIO[key]
    rows = hitung_amortisasi(s["tenor"], s["bunga_persen"])
    diuji = [r for r in rows if r["mampu"] != "Tidak diuji"]
    HARAPAN[key] = {
        "label": s["label"],
        "tenor": s["tenor"],
        "bunga_persen": s["bunga_persen"],
        "cicilan_pokok": rows[0]["cicilan_pokok"],
        "tahun": rows,
        "total_bunga": sum(r["bunga"] for r in rows),
        "lolos": "Ya" if all(r["mampu"] == "Ya" for r in diuji) else "Tidak",
    }

# ---------------- Asersi rancangan ----------------
assert RASIO > BATAS_KOVENAN, "rasio harus melanggar batas"
assert STATUS == "Melanggar"
assert HARAPAN["a"]["lolos"] == "Ya", "Skenario A harus lolos semua tahun yang diuji"
assert HARAPAN["b"]["lolos"] == "Tidak", "Skenario B harus gagal"
assert HARAPAN["b"]["tahun"][0]["mampu"] == "Tidak", "Skenario B harus gagal Tahun 1"
assert HARAPAN["a"]["total_bunga"] > HARAPAN["b"]["total_bunga"], "total bunga A harus > B"
for key in URUTAN:
    rows = HARAPAN[key]["tahun"]
    assert all(rows[i]["bunga"] > rows[i + 1]["bunga"] for i in range(len(rows) - 1)), "bunga harus menurun"
    assert rows[-1]["saldo_akhir"] == 0, "saldo akhir tahun terakhir harus 0"
    for r in rows:
        for v in (r["saldo_awal"], r["bunga"], r["cicilan_pokok"], r["total_angsuran"], r["saldo_akhir"]):
            assert v % 1_000_000 == 0, "nilai uang harus kelipatan 1.000.000"

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-10 Office Quest"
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
c = ws["A1"]; c.value = "X-10 — Restrukturisasi Utang yang Melanggar Kovenan"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-10"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Studi Kasus — Restrukturisasi Keuangan"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 85"),
    ("Perkiraan", "Jadwal angsurannya harus benar secara bunga menurun, bukan dibagi rata."),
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
c = ws.cell(row=r, column=1, value="Perusahaan melanggar kovenan bank: rasio utang terhadap EBITDA melewati batas perjanjian, sehingga bank berhak menagih seluruh pinjaman sekaligus. Perusahaan harus mengajukan restrukturisasi dengan jadwal baru yang bisa dibuktikan mampu dibayar \u2014 bukan janji, tapi angka.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cLaporan & Proyeksi\u201d. Datanya sudah terisi: Total Utang Rp6.000.000.000, EBITDA Rp1.000.000.000, Batas Kovenan 4,0\u00d7, bunga pinjaman saat ini 12% per tahun, sisa tenor 3 tahun, dan Proyeksi Arus Kas Operasi Tahun 1\u20135 (Rp2.000.000.000 s.d. Rp2.400.000.000). Buka sheet \u201cRestrukturisasi\u201d dan isi Rasio Utang/EBITDA (baris 7) = Total Utang \u00f7 EBITDA \u2014 contoh: =C5/C6. Rasio di atas batas berarti kovenan dilanggar. Lalu isi Status (baris 9) \u2014 contoh: =IF(C7>C8,\"Melanggar\",\"Aman\").",
    "2.  Isi tabel amortisasi Skenario A (baris 13\u201320): Cicilan Pokok = Total Utang \u00f7 tenor baru (sama tiap tahun) \u2014 contoh: ='Laporan & Proyeksi'!$D$6/'Laporan & Proyeksi'!$D$19. Bunga = 12% \u00d7 Saldo Awal \u2014 contoh Tahun 1 (baris 13): ='Laporan & Proyeksi'!$D$20*B13. PERHATIAN: bunga MENURUN tiap tahun karena saldo pinjaman berkurang \u2014 jangan memakai bunga flat. Total Angsuran = Bunga + Cicilan Pokok \u2014 contoh: =C13+D13. Saldo Akhir = Saldo Awal \u2212 Cicilan Pokok \u2014 contoh: =B13-D13. Saldo Awal tahun berikut = Saldo Akhir tahun ini \u2014 contoh Tahun 2 (baris 14): =F13.",
    "3.  Isi tabel amortisasi Skenario B (baris 24\u201326) dengan cara yang sama: Cicilan Pokok = Total Utang \u00f7 3 \u2014 contoh: ='Laporan & Proyeksi'!$D$6/'Laporan & Proyeksi'!$D$21. Bunga = 6% \u00d7 Saldo Awal \u2014 contoh Tahun 1 (baris 24): ='Laporan & Proyeksi'!$D$22*B24.",
    "4.  Isi Mampu? tiap tahun: \u201cYa\u201d bila Total Angsuran \u2264 Arus Kas Operasi tahun itu, \u201cTidak\u201d bila lebih besar \u2014 contoh Skenario A Tahun 1 (baris 13): =IF(E13<=G13,\"Ya\",\"Tidak\"). Untuk Skenario A Tahun 6\u20138 tidak ada proyeksi arus kas (kolom G berisi \u201c\u2014\u201d), isi \u201cTidak diuji\u201d \u2014 tahun-tahun itu tidak dihitung dalam uji lolos.",
    "5.  Isi blok Ringkasan & Keputusan (baris 29\u201334): Total Bunga Skenario A = SUM kolom Bunga A \u2014 contoh: =SUM(C13:C20). Total Bunga Skenario B \u2014 contoh: =SUM(C24:C26). Lolos tiap skenario = \u201cYa\u201d bila Mampu? = \u201cYa\u201d di SEMUA tahun yang diuji \u2014 contoh Skenario A: =IF(COUNTIF(H13:H20,\"Tidak\")=0,\"Ya\",\"Tidak\").",
    "6.  Tulis Skenario yang diajukan ke bank (baris 33) = skenario yang LOLOS uji kemampuan, dan Alasan (baris 34) dengan menyebut angka: angsuran Tahun 1 vs Arus Kas Operasi Tahun 1 tiap skenario, total bunga tiap skenario, dan trade-off-nya (tenor lebih panjang = bunga total lebih besar, tapi harus mampu dibayar).",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 85 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    lines = max(1, -(-len(s) // 125))
    ws.row_dimensions[r].height = 15 * lines + 4
    r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah seluruh sel kuning \u2014 Rasio Utang/EBITDA dan Status di blok Kovenan; Saldo Awal, Bunga, Cicilan Pokok, Total Angsuran, Saldo Akhir, dan Mampu? tiap tahun di kedua tabel amortisasi; Total Bunga, Lolos, Skenario yang diajukan, dan Alasan di blok Ringkasan & Keputusan. Bunga harus menurun tiap tahun \u2014 bunga flat mengurangi skor. Skenario yang diajukan harus yang lolos uji kemampuan. Satu sel salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Laporan & Proyeksi ----------
ds = wb.create_sheet("Laporan & Proyeksi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:3"
widths = [14, 9, 17, 17, 17, 17, 19, 17, 17, 17, 19]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:K1")
c = ds["A1"]; c.value = "Laporan & Proyeksi — Utang, Kovenan, dan Arus Kas"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:K2")
c = ds["A2"]; c.value = "X-10  •  Restrukturisasi Utang yang Melanggar Kovenan  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:K3")
c = ds["A3"]; c.value = "Semua angka di bawah ini sudah terisi. Pakai untuk menghitung sheet \u201cRestrukturisasi\u201d. Jangan mengubahnya."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28


def section_header(ws_, row, text, last_col):
    ws_.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    c = ws_.cell(row=row, column=1, value=text); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center
    ws_.row_dimensions[row].height = 22


def item_header(ws_, row):
    ws_.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    c = ws_.cell(row=row, column=1, value="Item"); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    c = ws_.cell(row=row, column=4, value="Nilai"); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws_.merge_cells(start_row=row, start_column=5, end_row=row, end_column=11)
    c = ws_.cell(row=row, column=5, value="Keterangan"); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws_.row_dimensions[row].height = 22


def item_row(ws_, row, label, nilai, fmt, ket, idx):
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ws_.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    a = ws_.cell(row=row, column=1, value=label); a.font = body_font; a.fill = fill; a.border = border
    a.alignment = Alignment(vertical="center")
    b = ws_.cell(row=row, column=4, value=nilai); b.font = body_font; b.fill = fill; b.border = border
    b.alignment = Alignment(horizontal="right", vertical="center"); b.number_format = fmt
    ws_.merge_cells(start_row=row, start_column=5, end_row=row, end_column=11)
    d = ws_.cell(row=row, column=5, value=ket); d.font = body_font; d.fill = fill; d.border = border
    d.alignment = Alignment(vertical="center")
    ws_.row_dimensions[row].height = 16


section_header(ds, 4, "Kondisi Saat Ini", 11)
item_header(ds, 5)
kondisi = [
    ("Total Utang", TOTAL_UTANG, money_fmt, "utang bank yang tersisa; bank berhak menagih sekaligus bila kovenan dilanggar"),
    ("EBITDA", EBITDA, money_fmt, "laba sebelum bunga, pajak, depresiasi, dan amortisasi, tahun terakhir"),
    ("Batas Kovenan Utang/EBITDA", float(BATAS_KOVENAN), rasio_fmt, "maksimum yang diizinkan perjanjian pinjaman (\u00d7 EBITDA)"),
    ("Bunga pinjaman saat ini", float(BUNGA_SAAT_INI), pct_fmt, "per tahun, atas saldo pinjaman awal tahun"),
    ("Sisa tenor saat ini", SISA_TENOR, "0", "tahun; cicilan pokok sama tiap tahun (Rp2.000.000.000 per tahun)"),
]
for idx, (label, nilai, fmt, ket) in enumerate(kondisi):
    item_row(ds, 6 + idx, label, nilai, fmt, ket, idx)

section_header(ds, 11, "Proyeksi Arus Kas Operasi", 11)
for idx, ak in enumerate(AKO):
    item_row(ds, 12 + idx, f"Arus Kas Operasi \u2014 Tahun {idx + 1}", ak, money_fmt,
             "proyeksi, naik tiap tahun", idx)

section_header(ds, 17, "Skenario Restrukturisasi yang Ditawarkan", 11)
item_header(ds, 18)
tawaran = [
    ("Skenario A \u2014 Tenor baru", SKENARIO["a"]["tenor"], "0", "tahun; bunga tetap 12% per tahun"),
    ("Skenario A \u2014 Bunga", float(Fraction(SKENARIO["a"]["bunga_persen"], 100)), pct_fmt, "per tahun, atas saldo awal tahun"),
    ("Skenario B \u2014 Tenor", SKENARIO["b"]["tenor"], "0", "tahun; sama dengan sisa tenor saat ini"),
    ("Skenario B \u2014 Bunga baru", float(Fraction(SKENARIO["b"]["bunga_persen"], 100)), pct_fmt, "per tahun, atas saldo awal tahun"),
]
for idx, (label, nilai, fmt, ket) in enumerate(tawaran):
    item_row(ds, 19 + idx, label, nilai, fmt, ket, idx)

ds.freeze_panes = "A6"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Restrukturisasi ----------
rs = wb.create_sheet("Restrukturisasi")
rs.sheet_properties.pageSetUpPr.fitToPage = True
rs.page_setup.orientation = "landscape"; rs.page_setup.paperSize = rs.PAPERSIZE_A4
rs.page_setup.fitToWidth = 1; rs.page_setup.fitToHeight = 1
rs.print_title_rows = "1:3"
for col, w in zip("ABCDEFGH", [9, 19, 17, 17, 19, 19, 19, 13]):
    rs.column_dimensions[col].width = w

rs.merge_cells("A1:H1")
c = rs["A1"]; c.value = "Restrukturisasi — Jadwal Angsuran Baru"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
rs.row_dimensions[1].height = 30
rs.merge_cells("A2:H2")
c = rs["A2"]; c.value = "X-10  •  Restrukturisasi Utang yang Melanggar Kovenan  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
rs.row_dimensions[2].height = 18
rs.merge_cells("A3:H3")
c = rs["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Bunga menurun tiap tahun karena saldo berkurang \u2014 jangan memakai bunga flat. Untuk Skenario A Tahun 6\u20138 tidak ada proyeksi arus kas, jadi kolom Mampu? diisi \u201cTidak diuji\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
rs.row_dimensions[3].height = 28

# --- Blok Kovenan (baris 4-9): label digabung A:B, nilai/jawaban di C (digabung C:H) ---
section_header(rs, 4, "Kovenan Saat Ini", 8)


def kovenan_row(row, label, nilai, fmt, is_jawaban, idx, font=None):
    fill = PatternFill("solid", fgColor=YELLOW) if is_jawaban else (
        PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE))
    rs.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    a = rs.cell(row=row, column=1, value=label); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2)
    a.alignment = Alignment(vertical="center"); a.border = border
    rs.merge_cells(start_row=row, start_column=3, end_row=row, end_column=8)
    c = rs.cell(row=row, column=3, value=nilai); c.font = font or body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(horizontal="right" if fmt else "center", vertical="center")
    if fmt:
        c.number_format = fmt
    rs.row_dimensions[row].height = 16


kovenan_row(5, "Total Utang", TOTAL_UTANG, money_fmt, False, 0)
kovenan_row(6, "EBITDA", EBITDA, money_fmt, False, 1)
kovenan_row(7, "Rasio Utang/EBITDA", None, rasio_fmt, True, 2)
kovenan_row(8, "Batas Kovenan", float(BATAS_KOVENAN), rasio_fmt, False, 3)
kovenan_row(9, "Status", None, None, True, 4)
rs.row_dimensions[10].height = 8

# --- Tabel amortisasi ---
amort_headers = ["Tahun", "Saldo Awal (Rp)", "Bunga (Rp)", "Cicilan Pokok (Rp)",
                 "Total Angsuran (Rp)", "Saldo Akhir (Rp)", "Arus Kas Operasi (Rp)", "Mampu?"]


def amort_header(row):
    for i, h in enumerate(amort_headers, 1):
        c = rs.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    rs.row_dimensions[row].height = 32


def amort_row(row, t, saldo_awal_terisi, ak, idx):
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    yfill = PatternFill("solid", fgColor=YELLOW)
    a = rs.cell(row=row, column=1, value=t); a.font = body_font; a.fill = fill; a.border = border
    a.alignment = Alignment(horizontal="center", vertical="center")
    # B: Saldo Awal — Tahun 1 terisi, tahun berikut jawaban (= Saldo Akhir tahun ini)
    b = rs.cell(row=row, column=2, value=TOTAL_UTANG if saldo_awal_terisi else None)
    b.fill = fill if saldo_awal_terisi else yfill; b.border = border
    b.font = body_font; b.number_format = money_fmt
    b.alignment = Alignment(horizontal="right", vertical="center")
    # C-F: jawaban kuning
    for col in (3, 4, 5, 6):
        c = rs.cell(row=row, column=col, value=None); c.fill = yfill; c.border = border
        c.number_format = money_fmt
    # G: Arus Kas Operasi — terisi dari proyeksi, atau "—" bila tidak ada proyeksi
    g = rs.cell(row=row, column=7, value=ak if ak is not None else "\u2014")
    g.fill = fill; g.border = border; g.font = body_font; g.number_format = money_fmt
    g.alignment = Alignment(horizontal="center" if ak is None else "right", vertical="center")
    # H: Mampu? — jawaban kuning
    h = rs.cell(row=row, column=8, value=None); h.fill = yfill; h.border = border
    h.alignment = Alignment(horizontal="center", vertical="center")
    rs.row_dimensions[row].height = 16


section_header(rs, 11, "Skenario A \u2014 Perpanjangan Tenor (8 tahun, bunga 12%)", 8)
amort_header(12)
for idx, r in enumerate(HARAPAN["a"]["tahun"]):
    amort_row(13 + idx, r["tahun"], idx == 0, r["arus_kas_operasi"], idx)
rs.row_dimensions[21].height = 8

section_header(rs, 22, "Skenario B \u2014 Penurunan Bunga (3 tahun, bunga 6%)", 8)
amort_header(23)
for idx, r in enumerate(HARAPAN["b"]["tahun"]):
    amort_row(24 + idx, r["tahun"], idx == 0, r["arus_kas_operasi"], idx)
rs.row_dimensions[27].height = 8

# --- Blok Ringkasan & Keputusan (baris 28-34) ---
section_header(rs, 28, "Ringkasan & Keputusan", 8)
ringkasan = [
    (29, "Total Bunga Skenario A", money_fmt, 16, None),
    (30, "Total Bunga Skenario B", money_fmt, 16, None),
    (31, "Skenario A lolos uji kemampuan?", None, 16, None),
    (32, "Skenario B lolos uji kemampuan?", None, 16, None),
    (33, "Skenario yang diajukan ke bank", None, 20, Font(name="Calibri", size=12, bold=True, color=BLACK)),
    (34, "Alasan", None, 64, None),
]
for row, label, fmt, height, font in ringkasan:
    rs.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    a = rs.cell(row=row, column=1, value=label); a.font = label_font
    a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center" if row != 34 else "top"); a.border = border
    rs.merge_cells(start_row=row, start_column=3, end_row=row, end_column=8)
    c = rs.cell(row=row, column=3, value=None); c.font = font or body_font
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.alignment = Alignment(horizontal="center" if row != 34 else "left", vertical="center" if row != 34 else "top", wrap_text=True)
    if fmt:
        c.number_format = fmt
    rs.row_dimensions[row].height = height

rs.freeze_panes = "A13"
rs.sheet_properties.pageSetUpPr.fitToPage = True

wb.save(OUT)
print("Saved:", OUT)
print(f"Rasio = {float(RASIO):.1f}x, Status = {STATUS}")
for key in URUTAN:
    h = HARAPAN[key]
    print(f"Skenario {key.upper()}: total_bunga={h['total_bunga']:,} lolos={h['lolos']} "
          f"angsuran Thn1={h['tahun'][0]['total_angsuran']:,}")

# ---------------- meta.json ----------------
def fmt_rp(n):
    return "Rp" + f"{abs(n):,}".replace(",", ".")


alasan = (
    f"A, karena angsuran Tahun 1 Skenario A {fmt_rp(HARAPAN['a']['tahun'][0]['total_angsuran'])} "
    f"masih di bawah Arus Kas Operasi Tahun 1 {fmt_rp(AKO[0])} dan Skenario A lolos di semua "
    f"tahun yang diuji (Tahun 1\u20135); sebagai pembanding, Skenario B gagal di Tahun 1 karena "
    f"angsurannya {fmt_rp(HARAPAN['b']['tahun'][0]['total_angsuran'])} melebihi Arus Kas Operasi "
    f"{fmt_rp(AKO[0])}. Trade-off-nya: total bunga Skenario A {fmt_rp(HARAPAN['a']['total_bunga'])} "
    f"lebih besar dari Skenario B {fmt_rp(HARAPAN['b']['total_bunga'])} karena tenornya 8 tahun, "
    f"tetapi A satu-satunya skenario yang mampu dibayar."
)
meta = {
    "alasan_harapan": alasan,
    "format": "xlsx",
    "hadiah_koin": 15000,
    "keputusan": "A",
    "kode_tantangan": "X-10",
    "kovenan_harapan": {
        "batas": float(BATAS_KOVENAN),
        "ebitda": EBITDA,
        "rasio": float(RASIO),
        "status": STATUS,
        "total_utang": TOTAL_UTANG,
    },
    "sheets": ["Instruksi", "Laporan & Proyeksi", "Restrukturisasi"],
    "skenario_harapan": {
        key: {
            "bunga_persen": HARAPAN[key]["bunga_persen"],
            "cicilan_pokok": HARAPAN[key]["cicilan_pokok"],
            "label": HARAPAN[key]["label"],
            "lolos": HARAPAN[key]["lolos"],
            "tahun": HARAPAN[key]["tahun"],
            "tenor": HARAPAN[key]["tenor"],
            "total_bunga": HARAPAN[key]["total_bunga"],
        }
        for key in URUTAN
    },
    "skor_minimum": 85,
    "slug": "tantangan-ekstra-sulit-x-10-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-10",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-10 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print("Saved:", META)
