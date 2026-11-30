#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-19 Office Quest (xlsx).

Menulis workbook + meta.json dari data yang sama (satu sumber kebenaran,
pola M-09/M-13/S-04/S-21).

Depresiasi garis lurus per kendaraan: (Harga Perolehan - Nilai Residu) /
Umur Ekonomis. Beban 2026 prorata bulan untuk kendaraan yang dibeli tahun
2026. Akumulasi dibatasi maksimum Harga - Residu (kendaraan yang sudah
habis masa manfaatnya berhenti menyusut).
"""
import json
import math
import os
from datetime import date
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-19-office-quest.xlsx")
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

# (kendaraan, jenis, tanggal beli, harga perolehan, nilai residu, umur ekonomis)
# Harga dan residu kelipatan 1.000.000; (Harga - Residu) habis dibagi Umur.
# Kendaraan 2026: bulan beli berbeda-beda (Feb, Jun, Sep, Nov) -> prorata.
# Kendaraan 2 dan 5 tepat habis masa manfaatnya pada akhir 2026.
rows = [
    ("Truk Box B 1234 ABC", "Truk", date(2020, 3, 15), 360_000_000, 72_000_000, 8),
    ("Truk Engkel B 2345 BCD", "Truk", date(2021, 6, 10), 180_000_000, 36_000_000, 6),
    ("Mobil Box B 3456 CDE", "Mobil Box", date(2022, 1, 22), 90_000_000, 18_000_000, 6),
    ("Motor Kurir B 4567 DEF", "Motor", date(2023, 4, 8), 24_000_000, 4_000_000, 5),
    ("Truk Wing Box B 5678 EFG", "Truk", date(2020, 11, 19), 480_000_000, 60_000_000, 7),
    ("Mobil Box B 6789 FGH", "Mobil Box", date(2024, 2, 14), 120_000_000, 24_000_000, 8),
    ("Truk Box B 7890 GHI", "Truk", date(2025, 7, 3), 300_000_000, 60_000_000, 10),
    ("Motor Kurir B 8901 HIJ", "Motor", date(2025, 5, 27), 30_000_000, 6_000_000, 4),
    ("Truk Engkel B 9012 IJK", "Truk", date(2026, 2, 11), 240_000_000, 48_000_000, 8),
    ("Mobil Box B 1123 JKL", "Mobil Box", date(2026, 6, 20), 150_000_000, 30_000_000, 5),
    ("Truk Box B 2234 KLM", "Truk", date(2026, 9, 9), 420_000_000, 84_000_000, 7),
    ("Motor Kurir B 3345 LMN", "Motor", date(2026, 11, 25), 36_000_000, 6_000_000, 5),
    ("Truk Fuso B 4456 MNO", "Truk", date(2023, 8, 17), 600_000_000, 120_000_000, 10),
    ("Mobil Box B 5567 NOP", "Mobil Box", date(2022, 12, 6), 115_000_000, 25_000_000, 6),
    ("Truk Engkel B 6678 OPQ", "Truk", date(2024, 10, 30), 200_000_000, 40_000_000, 8),
]

TAHUN = 2026


def hitung(nama, jenis, tgl, harga, residu, umur):
    """Hitung jawaban harapan satu kendaraan (Fraction, lalu jadi int)."""
    selisih = harga - residu
    dep = Fraction(selisih, umur)
    assert dep.denominator == 1, f"{nama}: depresiasi/tahun {dep} bukan bulat"
    dep = int(dep)
    if tgl.year < TAHUN:
        bulan = 12
        tahun_sebelum = TAHUN - tgl.year
    else:
        bulan = 13 - tgl.month
        tahun_sebelum = 0
    beban = Fraction(dep * bulan, 12)
    assert beban.denominator == 1, f"{nama}: beban 2026 {beban} bukan bulat"
    beban = int(beban)
    akum = min(selisih, beban + tahun_sebelum * dep)
    nilai_buku = harga - akum
    return {
        "kendaraan": nama,
        "jenis": jenis,
        "tanggal_beli": tgl.isoformat(),
        "harga_perolehan": harga,
        "nilai_residu": residu,
        "umur_ekonomis": umur,
        "depresiasi_per_tahun": dep,
        "bulan_dipakai_2026": bulan,
        "beban_2026": beban,
        "akumulasi_sampai_2026": akum,
        "nilai_buku": nilai_buku,
    }


harapan = [hitung(*r) for r in rows]
assert len({h["kendaraan"] for h in harapan}) == 15, "nama kendaraan harus unik"
assert len({h["nilai_buku"] for h in harapan}) == 15, "nilai buku harus berbeda semua"
beli_2026 = [h for h in harapan if h["tanggal_beli"].startswith("2026")]
assert len(beli_2026) >= 3, "minimal 3 kendaraan dibeli 2026"
assert len({h["tanggal_beli"][5:7] for h in beli_2026}) == len(beli_2026), \
    "bulan beli kendaraan 2026 harus berbeda-beda"
habis = [h for h in harapan if h["nilai_buku"] == h["nilai_residu"]]
assert len(habis) >= 1, "minimal 1 kendaraan sudah habis masa manfaatnya"

total_harga = sum(h["harga_perolehan"] for h in harapan)
total_beban = sum(h["beban_2026"] for h in harapan)
total_nb = sum(h["nilai_buku"] for h in harapan)

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-19 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, karakter_per_baris, tinggi_baris=15):
    """Tinggi total (pt) yang dibutuhkan teks wrap."""
    baris = max(1, math.ceil(len(teks) / karakter_per_baris))
    return baris * tinggi_baris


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
c = ws["A1"]; c.value = "U-19 — Depresiasi Armada Logistik"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-19"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Jio"),
    ("Jenis", "Keuangan & Anggaran — studi kasus logistik"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Kendaraan yang dibeli tengah tahun adalah jebakan prorata yang nyata."),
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
cerita = ("Perusahaan ekspedisi tempat Jio bekerja punya 15 kendaraan dengan tahun beli dan harga "
          "perolehan yang berbeda-beda. Nilai buku armada di laporan selama ini dihitung manual dan "
          "sering salah — Jio minta dihitung ulang dengan depresiasi garis lurus sampai 31 Desember 2026.")
tinggi = tinggi_teks(cerita, 115)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita)
c.font = body_font; c.alignment = wrap
ws.row_dimensions[r].height = math.ceil(tinggi / 2)
ws.row_dimensions[r + 1].height = math.ceil(tinggi / 2)
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cDepresiasi Armada\u201d. Di sana ada 15 kendaraan dengan Tanggal Beli, Harga Perolehan, Nilai Residu, dan Umur Ekonomis. Lima kolom jawaban (H sampai L) masih kosong (sel kuning).",
    "2.  Isi kolom \u201cDepresiasi per Tahun\u201d (H) dengan rumus garis lurus \u2014 contoh untuk baris 5: =(E5-F5)/G5. Salin rumusnya ke baris-baris lain.",
    "3.  Isi kolom \u201cBulan Dipakai 2026\u201d (I) \u2014 contoh untuk baris 5: =IF(YEAR(D5)<2026,12,13-MONTH(D5)). Kendaraan yang dibeli sebelum 2026 dipakai penuh 12 bulan; yang dibeli tahun 2026 hanya dihitung dari bulan belinya sampai Desember (13 dikurangi bulan beli: beli Februari = 11 bulan, beli Juni = 7 bulan, beli September = 4 bulan, beli November = 2 bulan).",
    "4.  Isi kolom \u201cBeban Depresiasi 2026\u201d (J) \u2014 contoh untuk baris 5: =H5*I5/12. Beban tahun berjalan = Depresiasi per Tahun dikali Bulan Dipakai dibagi 12.",
    "5.  Isi kolom \u201cAkumulasi Depresiasi s.d. 2026\u201d (K) \u2014 contoh untuk baris 5: =MIN(E5-F5,J5+(2026-YEAR(D5))*H5). Akumulasi = Beban 2026 ditambah depresiasi tahun-tahun sebelumnya ((2026 dikurangi tahun beli) dikali Depresiasi per Tahun; untuk kendaraan yang dibeli tahun 2026, bagiannya nol karena Beban 2026-nya sudah mencakup tahun itu). PERHATIAN: akumulasi tidak boleh melebihi Harga Perolehan dikurangi Nilai Residu \u2014 bila kendaraan sudah habis masa manfaatnya, akumulasinya berhenti di angka itu dan Nilai Bukunya sama dengan Nilai Residu.",
    "6.  Isi kolom \u201cNilai Buku 31 Des 2026\u201d (L) \u2014 contoh untuk baris 5: =E5-K5. Lalu isi blok \u201cRekap Armada\u201d di bawah tabel dengan SUM \u2014 contoh: Total Harga Perolehan =SUM(E5:E19), Total Beban Depresiasi 2026 =SUM(J5:J19), Total Nilai Buku Armada =SUM(L5:L19). Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, tinggi_teks(s, 115))
    r += 1
r += 1
catatan = ("Catatan penilaian: yang diperiksa adalah Depresiasi per Tahun, Bulan Dipakai 2026, "
           "Beban Depresiasi 2026, Akumulasi Depresiasi s.d. 2026, dan Nilai Buku tiap kendaraan "
           "(15 baris) serta ketiga total di blok Rekap Armada. Satu sel salah mengurangi skor. "
           "Beban kendaraan yang dibeli tahun 2026 harus prorata bulan; akumulasi tidak boleh "
           "melebihi Harga Perolehan dikurangi Nilai Residu.")
tinggi = tinggi_teks(catatan, 115)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan)
c.font = small_font; c.alignment = wrap
ws.row_dimensions[r].height = math.ceil(tinggi / 2)
ws.row_dimensions[r + 1].height = math.ceil(tinggi / 2)

# ---------- Sheet 2: Depresiasi Armada ----------
ds = wb.create_sheet("Depresiasi Armada")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [6, 26, 12, 14, 18, 16, 12, 18, 12, 18, 18, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:L1")
c = ds["A1"]; c.value = "Depresiasi Armada — Garis Lurus sampai 31 Desember 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:L2")
c = ds["A2"]; c.value = "U-19  •  Depresiasi Armada Logistik  •  Pemberi: Jio"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:L3")
c = ds["A3"]; c.value = "Isi sel kuning: Depresiasi per Tahun, Bulan Dipakai 2026, Beban Depresiasi 2026, Akumulasi Depresiasi s.d. 2026, dan Nilai Buku 31 Des 2026. Lalu isi blok Rekap Armada di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No", "Kendaraan", "Jenis", "Tanggal Beli", "Harga Perolehan (Rp)",
           "Nilai Residu (Rp)", "Umur Ekonomis (tahun)", "Depresiasi per Tahun (Rp)",
           "Bulan Dipakai 2026", "Beban Depresiasi 2026 (Rp)",
           "Akumulasi Depresiasi s.d. 2026 (Rp)", "Nilai Buku 31 Des 2026 (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 30

first, last = 5, 4 + len(rows)
for idx, (nama, jenis, tgl, harga, residu, umur) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data = [idx, nama, jenis, tgl, harga, residu, umur]
    for col, v in enumerate(data, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col not in (2, 3) else "left")
        if col in (5, 6):
            c.number_format = money_fmt
        if col == 4:
            c.number_format = date_fmt
    # Kolom jawaban H-L: kosong, kuning — diisi pemain.
    for col in (8, 9, 10, 11, 12):
        c = ds.cell(row=rr, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col == 9 else "right")
        if col != 9:
            c.number_format = money_fmt
    ds.row_dimensions[rr].height = 16

# ---------- Blok Rekap Armada ----------
r = last + 2  # baris 21
ds.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
c = ds.cell(row=r, column=1, value="Rekap Armada"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
r += 1
rekap = [
    ("Total Harga Perolehan", "E", f"=SUM(E{first}:E{last})"),
    ("Total Beban Depresiasi 2026", "J", f"=SUM(J{first}:J{last})"),
    ("Total Nilai Buku Armada", "L", f"=SUM(L{first}:L{last})"),
]
for label, kolom, _rumus_contoh in rekap:
    col_idx = ord(kolom) - ord("A") + 1
    ds.merge_cells(start_row=r, start_column=1, end_row=r, end_column=col_idx - 1)
    a = ds.cell(row=r, column=1, value=label); a.font = label_font
    a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    for cc in range(2, col_idx):
        ds.cell(row=r, column=cc).fill = PatternFill("solid", fgColor=CREAM2)
    c = ds.cell(row=r, column=col_idx, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    ds.row_dimensions[r].height = 18
    r += 1

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:L{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True
print(f"Rows: {len(rows)} kendaraan, baris {first}..{last}")
print(f"Total Harga Perolehan: {total_harga:,}; Total Beban 2026: {total_beban:,}; "
      f"Total Nilai Buku: {total_nb:,}")
print(f"Kendaraan habis masa manfaat: {[h['kendaraan'] for h in habis]}")
wb.save(OUT)
print("Saved:", OUT)

# ---------- meta.json (satu sumber kebenaran dengan generator) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kendaraan_harapan": harapan,
    "kode_tantangan": "U-19",
    "sheets": ["Instruksi", "Depresiasi Armada"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-19-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-19",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-19 Office Quest",
    "total_beban_2026": total_beban,
    "total_harga_perolehan": total_harga,
    "total_nilai_buku": total_nb,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
print("Saved:", META)
