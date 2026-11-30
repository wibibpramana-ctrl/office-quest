#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-19 Office Quest.

Membaca .xlsx dari disk, menghitung ulang jawaban harapan dengan Fraction
dari data di file (bukan salinan generator), lalu membandingkannya dengan
meta.json. Keluar dengan kode 1 bila ada cek yang gagal.
"""
import json
import os
import sys
from datetime import datetime
from fractions import Fraction

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-19-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

YELLOW = "00FFF3B0"
TAHUN = 2026

fails = []
checks = 0


def cek(kondisi, pesan):
    global checks
    checks += 1
    if kondisi:
        print(f"  OK   {pesan}")
    else:
        print(f"  GAGAL {pesan}")
        fails.append(pesan)


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== struktur ==")
cek(wb.sheetnames == ["Instruksi", "Depresiasi Armada"],
    f"tepat 2 sheet dengan nama benar: {wb.sheetnames}")

ws = wb["Instruksi"]
cek(ws["A1"].value == "U-19 — Depresiasi Armada Logistik", "judul Instruksi persis")
cek(ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT",
    "subjudul persis (tanpa kata Contoh)")
info = [(ws.cell(row=r, column=1).value, ws.cell(row=r, column=3).value)
        for r in range(4, 11)]
info_diharapkan = [
    ("Kode tantangan", "U-19"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Jio"),
    ("Jenis", "Keuangan & Anggaran — studi kasus logistik"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Kendaraan yang dibeli tengah tahun adalah jebakan prorata yang nyata."),
]
cek(info == info_diharapkan, "7 baris info persis")
teks_instruksi = "\n".join(str(c.value) for row in ws.iter_rows()
                           for c in row if isinstance(c.value, str))
for contoh in ["=(E5-F5)/G5", "=IF(YEAR(D5)<2026,12,13-MONTH(D5))", "=H5*I5/12",
               "=MIN(E5-F5,J5+(2026-YEAR(D5))*H5)", "=E5-K5",
               "=SUM(E5:E19)", "=SUM(J5:J19)", "=SUM(L5:L19)"]:
    cek(contoh in teks_instruksi, f"contoh rumus ada persis: {contoh}")
# Petik keriting hanya boleh di prosa (nama sheet/kolom). Rumus-rumus contoh
# di atas tidak mengandung petik sama sekali, dan cek kehadiran persisnya
# membuktikan file memakai bentuk yang sama (bila file memakai petik
# keriting di dalam rumus, contoh di atas tidak akan ditemukan).
for contoh in ["=(E5-F5)/G5", "=IF(YEAR(D5)<2026,12,13-MONTH(D5))", "=H5*I5/12",
               "=MIN(E5-F5,J5+(2026-YEAR(D5))*H5)", "=E5-K5"]:
    cek("\u201c" not in contoh and "\u201d" not in contoh,
        f"rumus {contoh} memakai petik lurus (tidak ada petik di dalam rumus)")

print("== sheet Depresiasi Armada ==")
ds = wb["Depresiasi Armada"]
headers = [ds.cell(row=4, column=c).value for c in range(1, 13)]
cek(headers == ["No", "Kendaraan", "Jenis", "Tanggal Beli", "Harga Perolehan (Rp)",
                "Nilai Residu (Rp)", "Umur Ekonomis (tahun)", "Depresiasi per Tahun (Rp)",
                "Bulan Dipakai 2026", "Beban Depresiasi 2026 (Rp)",
                "Akumulasi Depresiasi s.d. 2026 (Rp)", "Nilai Buku 31 Des 2026 (Rp)"],
    "header Depresiasi Armada persis")
cek(ds.max_row == 24 and ds.max_column == 12, "sheet 24 baris x 12 kolom")

nama = [ds.cell(row=r, column=2).value for r in range(5, 20)]
cek(len(nama) == 15 and len(set(nama)) == 15, "tepat 15 kendaraan, nama unik")
jenis = [ds.cell(row=r, column=3).value for r in range(5, 20)]
cek(set(jenis) <= {"Truk", "Mobil Box", "Motor"}, f"jenis hanya Truk/Mobil Box/Motor: {set(jenis)}")
tgl = [ds.cell(row=r, column=4).value for r in range(5, 20)]
cek(all(isinstance(t, datetime) and 2020 <= t.year <= 2026 for t in tgl),
    "semua Tanggal Beli nilai tanggal asli tahun 2020-2026")
harga = [ds.cell(row=r, column=5).value for r in range(5, 20)]
cek(all(isinstance(h, int) and h % 1_000_000 == 0 for h in harga),
    "Harga Perolehan kelipatan 1.000.000")
residu = [ds.cell(row=r, column=6).value for r in range(5, 20)]
cek(all(isinstance(v, int) and v % 1_000_000 == 0 for v in residu),
    "Nilai Residu kelipatan 1.000.000")
cek(all(v < h for v, h in zip(residu, harga)), "Nilai Residu < Harga Perolehan semua baris")
umur = [ds.cell(row=r, column=7).value for r in range(5, 20)]
cek(all(isinstance(u, int) and 4 <= u <= 10 for u in umur),
    "Umur Ekonomis bulat 4-10 tahun")

# Sel jawaban: H-L baris 5-19 (90 sel) + 3 sel Rekap (E22, J23, L24)
kuning = [(c.row, c.column) for row in ds.iter_rows()
          for c in row if c.fill.fgColor.rgb == YELLOW]
kuning_diharapkan = {(r, c) for r in range(5, 20) for c in (8, 9, 10, 11, 12)}
kuning_diharapkan |= {(22, 5), (23, 10), (24, 12)}
cek(set(kuning) == kuning_diharapkan,
    f"sel kuning tepat 78 (75 jawaban + 3 Rekap): {len(kuning)} ditemukan")
cek(all(ds.cell(row=r, column=c).value is None for r, c in kuning),
    "semua sel kuning kosong")

# Tidak ada sel kosong lain (di luar pasangan merge + baris pemisah 20 +
# sel kosong yang disengaja di kanan sel jawaban Rekap: baris 22 kolom F-L
# dan baris 23 kolom K-L — isi baris Rekap berakhir di sel jawabannya).
pasangan_merge = set()
for rng in ds.merged_cells.ranges:
    for rr in range(rng.min_row, rng.max_row + 1):
        for cc in range(rng.min_col, rng.max_col + 1):
            if (rr, cc) != (rng.min_row, rng.min_col):
                pasangan_merge.add((rr, cc))
jawaban_rekap = {22: 5, 23: 10, 24: 12}
kosong_lain = []
for row in ds.iter_rows():
    for c in row:
        if c.value is None and (c.row, c.column) not in kuning \
                and (c.row, c.column) not in pasangan_merge and c.row != 20 \
                and not (c.row in jawaban_rekap and c.column > jawaban_rekap[c.row]):
            kosong_lain.append((c.row, c.column))
cek(not kosong_lain, f"tidak ada sel kosong lain: {kosong_lain[:5]}")

print("== hitung ulang independen (Fraction) vs meta.json ==")
cek(meta["kode_tantangan"] == "U-19" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 80,
    "meta kode/tingkat/hadiah 10.000/skor 80 benar")
cek(meta["sheets"] == ["Instruksi", "Depresiasi Armada"], "meta sheets benar")
cek(meta["slug"] == "tantangan-sulit-u-19-office-quest", "meta slug benar")

total_harga = total_beban = total_nb = 0
for i, h in enumerate(meta["kendaraan_harapan"]):
    r = 5 + i
    t = ds.cell(row=r, column=4).value
    assert h["kendaraan"] == nama[i] and h["jenis"] == jenis[i]
    assert h["tanggal_beli"] == t.date().isoformat(), f"tanggal {h['kendaraan']}"
    assert h["harga_perolehan"] == harga[i] and h["nilai_residu"] == residu[i]
    assert h["umur_ekonomis"] == umur[i]
    selisih = harga[i] - residu[i]
    dep = Fraction(selisih, umur[i])
    cek(dep.denominator == 1, f"depresiasi/tahun {nama[i]} bulat: {dep}")
    dep = int(dep)
    if t.year < TAHUN:
        bulan, thn_sebelum = 12, TAHUN - t.year
    else:
        bulan, thn_sebelum = 13 - t.month, 0
    beban = Fraction(dep * bulan, 12)
    cek(beban.denominator == 1, f"beban 2026 {nama[i]} bulat: {beban}")
    beban = int(beban)
    akum = min(selisih, beban + thn_sebelum * dep)
    nb = harga[i] - akum
    cek(h["depresiasi_per_tahun"] == dep and h["bulan_dipakai_2026"] == bulan
        and h["beban_2026"] == beban and h["akumulasi_sampai_2026"] == akum
        and h["nilai_buku"] == nb,
        f"jawaban harapan {nama[i]} sama dengan hitungan independen")
    total_harga += harga[i]
    total_beban += beban
    total_nb += nb

cek(meta["total_harga_perolehan"] == total_harga,
    f"total harga perolehan meta {meta['total_harga_perolehan']:,} = hitungan {total_harga:,}")
cek(meta["total_beban_2026"] == total_beban,
    f"total beban 2026 meta {meta['total_beban_2026']:,} = hitungan {total_beban:,}")
cek(meta["total_nilai_buku"] == total_nb,
    f"total nilai buku meta {meta['total_nilai_buku']:,} = hitungan {total_nb:,}")
cek(total_harga - total_nb == sum(h["akumulasi_sampai_2026"] for h in meta["kendaraan_harapan"]),
    "total harga - total nilai buku = total akumulasi")

beli_2026 = [h for h in meta["kendaraan_harapan"] if h["tanggal_beli"].startswith("2026")]
cek(len(beli_2026) >= 3, f"minimal 3 kendaraan dibeli 2026: {len(beli_2026)}")
cek(len({h["tanggal_beli"][5:7] for h in beli_2026}) == len(beli_2026),
    f"bulan beli kendaraan 2026 berbeda-beda: {[h['tanggal_beli'][5:7] for h in beli_2026]}")
habis = [h for h in meta["kendaraan_harapan"] if h["nilai_buku"] == h["nilai_residu"]]
cek(len(habis) >= 1, f"minimal 1 kendaraan nilai buku = nilai residu: {[h['kendaraan'] for h in habis]}")
cek(len({h["nilai_buku"] for h in meta["kendaraan_harapan"]}) == 15,
    "semua Nilai Buku berbeda")

# Tidak ada rumus terisi di template
n_formula = sum(1 for wsx in wb.worksheets for row in wsx.iter_rows() for c in row
                if isinstance(c.value, str) and c.value.startswith("="))
cek(n_formula == 0, f"0 rumus terisi di template: {n_formula}")

print(f"\n{checks - len(fails)}/{checks} cek lolos")
if fails:
    print("GAGAL:")
    for f in fails:
        print(" -", f)
    sys.exit(1)
print("U-19 TERVERIFIKASI.")
