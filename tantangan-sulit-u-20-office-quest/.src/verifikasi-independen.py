#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-20 Office Quest.

Membaca .xlsx dari disk dan meta.json, lalu menghitung ulang SEMUA jawaban
harapan dari data di file dengan Fraction (bukan menyalin dari generator).
Keluar non-nol bila ada cek gagal.
"""
import json
import os
import sys
from fractions import Fraction
from collections import Counter
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-20-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

checks = []
def cek(nama, ok, detail=""):
    checks.append((nama, bool(ok), detail))
    print(("LULUS " if ok else "GAGAL ") + nama + (f" — {detail}" if detail else ""))

wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

# --- Struktur ---
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Evaluasi Supplier"], str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-20 — Evaluasi Kinerja Supplier", repr(ws["A1"].value))
cek("subjudul Instruksi",
    ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT",
    repr(ws["A2"].value))
cek("subjudul tanpa kata 'Contoh'", "Contoh" not in (ws["A2"].value or ""))
info = [(ws.cell(row=r, column=1).value, ws.cell(row=r, column=3).value) for r in range(4, 11)]
info_diharap = [
    ("Kode tantangan", "U-20"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Dito"),
    ("Jenis", "Analisis — studi kasus pengadaan"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70, termasuk rekomendasi yang sesuai skor hitungan sendiri"),
    ("Perkiraan", "Skor cacat dan keterlambatan harus dibalik arahnya — makin kecil makin baik."),
]
cek("7 baris info persis", info == info_diharap, str(info))

# --- Contoh rumus di Instruksi: ada persis + petik lurus ---
teks_instruksi = "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
contoh_rumus = [
    '=AVERAGEIF($C$5:$C$124,$A128,$D$5:$D$124)',
    '=COUNTIFS($C$5:$C$124,$A128,$E$5:$E$124,"Ya")/COUNTIF($C$5:$C$124,$A128)',
    '=SUMIF($C$5:$C$124,$A128,$G$5:$G$124)/SUMIF($C$5:$C$124,$A128,$F$5:$F$124)',
    '=(MAX($C$128:$C$133)-C128)/(MAX($C$128:$C$133)-MIN($C$128:$C$133))*100',
    '=D128*100',
    '=(1-E128)*100',
    '=VLOOKUP($A128,$I$5:$J$10,2,FALSE)*10',
    '=F128*30%+G128*30%+H128*25%+I128*15%',
    '=RANK(J128,$J$128:$J$133,0)',
]
for rum in contoh_rumus:
    cek(f"contoh rumus ada: {rum}", rum in teks_instruksi)
# Petik keriting di dalam contoh rumus = cacat M-18.
for q in ("\u201c", "\u201d"):
    cek(f"tidak ada petik keriting {q!r} di contoh rumus",
        all(q not in rum for rum in contoh_rumus))

# --- Sheet data ---
ds = wb["Evaluasi Supplier"]
cek("header Data Pengiriman persis",
    [ds.cell(row=4, column=c).value for c in range(1, 8)] ==
    ["No", "Bulan", "Supplier", "Harga per Unit (Rp)", "Tepat Waktu", "Jumlah Unit", "Unit Cacat"])
data = []
for r in range(5, 125):
    data.append(tuple(ds.cell(row=r, column=c).value for c in range(1, 8)))
cek("tepat 120 baris data", len(data) == 120, str(len(data)))
cek("No 1..120 berurutan", [d[0] for d in data] == list(range(1, 121)))
cek("bulan hanya Juni-November 2026",
    set(d[1] for d in data) == {"Juni 2026", "Juli 2026", "Agustus 2026",
                                "September 2026", "Oktober 2026", "November 2026"})
cnt = Counter(d[2] for d in data)
cek("tiap supplier tepat 20 baris", all(v == 20 for v in cnt.values()) and len(cnt) == 6, str(dict(cnt)))
cek("harga kelipatan 100", all(d[3] % 100 == 0 for d in data))
cek("Tepat Waktu hanya Ya/Tidak", set(d[4] for d in data) == {"Ya", "Tidak"})
cek("Jumlah Unit >= 10", all(d[5] >= 10 for d in data))
cek("Unit Cacat <= Jumlah Unit", all(0 <= d[6] <= d[5] for d in data))
cek("Unit Cacat >= 0", all(d[6] >= 0 for d in data))

# --- Tabel acuan fleksibilitas ---
cek("header tabel acuan",
    ds.cell(row=4, column=9).value == "Supplier" and ds.cell(row=4, column=10).value == "Skor (1–10)")
acuan = {ds.cell(row=r, column=9).value: ds.cell(row=r, column=10).value for r in range(5, 11)}
cek("tabel acuan lengkap 6 supplier, skor 1-10",
    len(acuan) == 6 and all(isinstance(v, int) and 1 <= v <= 10 for v in acuan.values()),
    str(acuan))

# --- Blok Penilaian: sel kuning ---
def kuning(c):
    return c.fill.fgColor.rgb == "00FFF3B0"
cek("heading Penilaian", ds.cell(row=126, column=1).value == "Penilaian Supplier — Skor Tertimbang")
cek("header Penilaian persis",
    [ds.cell(row=127, column=c).value for c in (1, 3, 4, 5, 6, 7, 8, 9, 10, 11)] ==
    ["Supplier", "Harga Rata-rata (Rp)", "% Tepat Waktu", "% Cacat", "Skor Harga",
     "Skor Tepat Waktu", "Skor Cacat", "Skor Fleksibilitas", "Skor Akhir", "Peringkat"])
nama_penilaian = [ds.cell(row=r, column=1).value for r in range(128, 134)]
cek("nama supplier Penilaian = urutan PLAN",
    nama_penilaian == ["PT Sinar Abadi", "PT Berkah Jaya", "PT Makmur Sentosa",
                       "PT Cahaya Baru", "PT Rezeki Lancar", "PT Dewi Sartika"],
    str(nama_penilaian))
sel_jawab = [(r, c) for r in range(128, 134) for c in range(3, 12)]
cek("54 sel jawaban Penilaian kuning + kosong",
    len(sel_jawab) == 54 and all(kuning(ds.cell(row=r, column=c)) and
                                 ds.cell(row=r, column=c).value is None for r, c in sel_jawab),
    f"{len(sel_jawab)} sel")
cek("format % kolom D dan E = 0%",
    all(ds.cell(row=r, column=c).number_format == "0%" for r in range(128, 134) for c in (4, 5)))
cek("format angka kolom C,F-K = #,##0",
    all(ds.cell(row=r, column=c).number_format == "#,##0" for r in range(128, 134)
        for c in (3, 6, 7, 8, 9, 10, 11)))

# --- Blok Rekomendasi ---
cek("heading Rekomendasi", ds.cell(row=135, column=1).value == "Rekomendasi")
cek("label Rekomendasi",
    ds.cell(row=136, column=1).value == "Supplier Utama" and
    ds.cell(row=137, column=1).value == "Supplier Cadangan")
cek("2 sel jawaban Rekomendasi kuning + kosong",
    all(kuning(ds.cell(row=r, column=3)) and ds.cell(row=r, column=3).value is None
        for r in (136, 137)))

# --- Tidak ada rumus terisi ---
n_rumus = sum(1 for wsn in wb.sheetnames for row in wb[wsn].iter_rows() for c in row
              if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi di template", n_rumus == 0, str(n_rumus))

# --- Hitung ulang independen dari data file ---
agg = {}
for _no, _bulan, supplier, harga, tepat, unit, cacat in data:
    d = agg.setdefault(supplier, {"harga": [], "ya": 0, "n": 0, "unit": 0, "cacat": 0})
    d["harga"].append(harga)
    d["ya"] += 1 if tepat == "Ya" else 0
    d["n"] += 1
    d["unit"] += unit
    d["cacat"] += cacat
harga_min = min(sum(d["harga"]) // 20 for d in agg.values())
harga_max = max(sum(d["harga"]) // 20 for d in agg.values())
hitung = {}
for supplier, d in agg.items():
    harga_rata = Fraction(sum(d["harga"]), 20)
    p_tw = Fraction(d["ya"], 20)
    p_cacat = Fraction(d["cacat"], d["unit"])
    sh = (Fraction(harga_max) - harga_rata) / (harga_max - harga_min) * 100
    stw = p_tw * 100
    sc = (1 - p_cacat) * 100
    sf = acuan[supplier] * 10
    akhir = (sh * 30 + stw * 30 + sc * 25 + sf * 15) / 100
    hitung[supplier] = {
        "harga_rata_rata": harga_rata, "persen_tepat_waktu": p_tw,
        "persen_cacat": p_cacat, "skor_harga": sh, "skor_tepat_waktu": stw,
        "skor_cacat": sc, "skor_fleksibilitas": sf, "skor_akhir": akhir,
    }
peringkat_hit = sorted(hitung, key=lambda s: -hitung[s]["skor_akhir"])
for rank, supplier in enumerate(peringkat_hit, 1):
    hitung[supplier]["peringkat"] = rank

meta_map = {s["supplier"]: s for s in meta["supplier_harapan"]}
cek("supplier_harapan 6 entri", len(meta["supplier_harapan"]) == 6)
semua_cocok = True
for supplier, h in hitung.items():
    e = meta_map.get(supplier)
    if e is None:
        semua_cocok = False
        print("GAGAL meta hilang:", supplier)
        continue
    for kunci, nilai in h.items():
        if kunci in ("persen_tepat_waktu", "persen_cacat"):
            cocok = Fraction(str(e[kunci])) == nilai
        else:
            cocok = e[kunci] == int(nilai)
        if not cocok:
            semua_cocok = False
            print(f"GAGAL {supplier} {kunci}: meta {e[kunci]!r} != hitung {nilai}")
cek("supplier_harapan == hitungan independen (semua field, 6 supplier)", semua_cocok)

# --- Syarat desain ---
cek("semua % Tepat Waktu persen bulat",
    all(h["persen_tepat_waktu"] * 100 == int(h["persen_tepat_waktu"] * 100) for h in hitung.values()))
cek("semua % Cacat persen bulat",
    all(h["persen_cacat"] * 100 == int(h["persen_cacat"] * 100) for h in hitung.values()))
cek("semua skor komponen bilangan bulat",
    all(h[k].denominator == 1 for h in hitung.values()
        for k in ("skor_harga", "skor_tepat_waktu", "skor_cacat", "skor_fleksibilitas")))
cek("semua Skor Akhir bilangan bulat",
    all(h["skor_akhir"].denominator == 1 for h in hitung.values()))
cek("ke-6 Skor Akhir berbeda",
    len({h["skor_akhir"] for h in hitung.values()}) == 6)
termurah = min(hitung, key=lambda s: hitung[s]["harga_rata_rata"])
cek("supplier termurah peringkat >= 4",
    hitung[termurah]["peringkat"] >= 4, f"{termurah} peringkat {hitung[termurah]['peringkat']}")
cek("pemenang harga menengah (9500) peringkat 1",
    peringkat_hit[0] == "PT Makmur Sentosa", peringkat_hit[0])
cek("supplier_utama = peringkat 1", meta["supplier_utama"] == peringkat_hit[0], meta["supplier_utama"])
cek("supplier_cadangan = peringkat 2", meta["supplier_cadangan"] == peringkat_hit[1], meta["supplier_cadangan"])
cek("meta kode/tingkat/hadiah/skor/sheets/slug",
    meta["kode_tantangan"] == "U-20" and meta["tingkat"] == "Sulit" and
    meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 70 and
    meta["sheets"] == ["Instruksi", "Evaluasi Supplier"] and
    meta["slug"] == "tantangan-sulit-u-20-office-quest")

# --- Tidak ada sel kosong lain di wilayah terisi ---
# Pengecualian yang disengaja: baris pemisah 125 & 134, kolom pemisah H
# baris 1-124, kolom K baris 1-124 (Peringkat hanya dipakai di blok
# Penilaian), dan bayangan sel merge (semua sel di dalam merged range
# kecuali sudut kiri atas — dihitung dari ds.merged_cells, bukan daftar
# tangan).
from openpyxl.utils import get_column_letter
bayangan_merge = set()
for rng in ds.merged_cells.ranges:
    for r in range(rng.min_row, rng.max_row + 1):
        for c in range(rng.min_col, rng.max_col + 1):
            if (r, c) != (rng.min_row, rng.min_col):
                bayangan_merge.add((r, c))
wilayah_kosong = []
for r in range(1, 138):
    for c in range(1, 12):
        cell = ds.cell(row=r, column=c)
        if cell.value is None and not kuning(cell):
            if r in (125, 134):
                continue
            if r <= 124 and c in (8, 11):
                continue
            if 11 <= r <= 124 and c in (9, 10):
                continue  # di bawah tabel acuan (hanya baris 5-10)
            if (r, c) in bayangan_merge:
                continue
            wilayah_kosong.append(f"{get_column_letter(c)}{r}")
cek("tidak ada sel kosong lain di sheet Evaluasi Supplier", not wilayah_kosong,
    str(wilayah_kosong[:10]) if wilayah_kosong else "")

gagal = [n for n, ok, _ in checks if not ok]
print(f"\n{len(checks) - len(gagal)}/{len(checks)} cek lolos")
if gagal:
    print("GAGAL:", gagal)
    sys.exit(1)
print("SEMUA CEK LOLOS")
