#!/usr/bin/env python3
"""Verifikasi independen X-06 (TIDAK mengimpor generate.py).

Membaca .xlsx dari disk, menghitung ulang jawaban harapan dengan Fraction
dari sheet "Data Biaya & Volume", membandingkan dengan meta.json, dan
memeriksa struktur file (sheet, judul, subjudul, info, sel kuning kosong,
tidak ada rumus terisi, contoh rumus berpetik lurus, tidak ada sel kosong lain).
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-06-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")
YELLOW = "FFF3B0"

ok = 0
fail = 0


def cek(nama, syarat, detail=""):
    global ok, fail
    if syarat:
        ok += 1
        print(f"  LULUS {nama}")
    else:
        fail += 1
        print(f"  GAGAL {nama} :: {detail}")


def is_yellow(cell):
    try:
        return str(cell.fill.fgColor.rgb)[-6:].upper() == YELLOW
    except Exception:
        return False


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

cek("3 sheet dengan nama benar",
    wb.sheetnames == ["Instruksi", "Data Biaya & Volume", "Perbandingan Skenario"],
    str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul Instruksi",
    ws_i["A1"].value == "X-06 — Alokasi Biaya Antar Divisi dan Harga Transfer Internal",
    str(ws_i["A1"].value))
cek("subjudul Instruksi (tanpa kata Contoh)",
    ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("7 baris info persis",
    [ws_i.cell(r, 3).value for r in range(4, 11)] == [
        "X-06", "Ekstra Sulit", "Dito", "Studi Kasus — Akuntansi Manajemen",
        "15.000 koin  (tanpa XP — XP hanya dari tugas harian)",
        "Skor ≥ 80, termasuk rekomendasi yang konsisten dengan tabelnya",
        "Kesimpulan terpentingnya — laba perusahaan tetap, yang berpindah hanya laba antar divisi — harus terbukti dari angka.",
    ], str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode/tingkat/hadiah/skor/sheets/slug",
    meta.get("kode_tantangan") == "X-06" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 80
    and meta.get("sheets") == ["Instruksi", "Data Biaya & Volume", "Perbandingan Skenario"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-06-office-quest",
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum", "slug")}))

# --- 0 rumus terisi ---
n_rumus = sum(
    1 for ws in wb for row in ws.iter_rows() for c in row
    if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi di template", n_rumus == 0, f"rumus={n_rumus}")

# --- Contoh rumus berpetik lurus (hanya token mirip rumus; prosa boleh berpetik keriting) ---
bad = []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad.append(m.group(0)[:80])
cek("contoh rumus pakai petik lurus", not bad, str(bad[:3]))

# --- Data sheet: baca angka dari file ---
ds = wb["Data Biaya & Volume"]
bahan = Fraction(ds["B6"].value); tk = Fraction(ds["B7"].value); ov = Fraction(ds["B8"].value)
biaya = Fraction(ds["B9"].value)
vol_prod = Fraction(ds["B10"].value); internal = Fraction(ds["B11"].value)
eksternal = Fraction(ds["B12"].value); harga_ekst = Fraction(ds["B13"].value)
biaya_rakit = Fraction(ds["B15"].value); harga_akhir = Fraction(ds["B16"].value)
vol_akhir = Fraction(ds["B17"].value)
margin = Fraction(str(ds["B19"].value))
cek("biaya per unit = bahan + tenaga kerja + overhead",
    biaya == bahan + tk + ov, f"{biaya} vs {bahan}+{tk}+{ov}")
cek("internal + eksternal = volume produksi", internal + eksternal == vol_prod,
    f"{internal}+{eksternal} vs {vol_prod}")
cek("volume akhir = internal", vol_akhir == internal, f"{vol_akhir} vs {internal}")
cek("margin B = 20%", margin == Fraction(1, 5), str(margin))

# --- Hitung ulang independen ---
def hitung(ht):
    pend_prod = internal * ht + eksternal * harga_ekst
    biaya_prod = vol_prod * biaya
    laba_prod = pend_prod - biaya_prod
    pend_rakit = vol_akhir * harga_akhir
    biaya_rakit_tot = internal * ht + vol_akhir * biaya_rakit
    laba_rakit = pend_rakit - biaya_rakit_tot
    return {
        "harga_transfer": ht,
        "pendapatan_produksi": pend_prod,
        "biaya_produksi": biaya_prod,
        "laba_produksi": laba_prod,
        "pendapatan_perakitan": pend_rakit,
        "biaya_perakitan": biaya_rakit_tot,
        "laba_perakitan": laba_rakit,
        "laba_total": laba_prod + laba_rakit,
    }


harapan = {
    "a": hitung(biaya),
    "b": hitung(biaya * (1 + margin)),
    "c": hitung(harga_ekst),
}
cek("laba total sama persis di 3 skenario",
    len({harapan[k]["laba_total"] for k in harapan}) == 1,
    str({k: harapan[k]["laba_total"] for k in harapan}))
cek("laba Produksi naik A->B->C",
    harapan["a"]["laba_produksi"] < harapan["b"]["laba_produksi"] < harapan["c"]["laba_produksi"],
    str([harapan[k]["laba_produksi"] for k in ("a", "b", "c")]))
cek("laba Perakitan turun A->B->C",
    harapan["a"]["laba_perakitan"] > harapan["b"]["laba_perakitan"] > harapan["c"]["laba_perakitan"],
    str([harapan[k]["laba_perakitan"] for k in ("a", "b", "c")]))
cek("skenario A: laba Produksi dari transfer internal = 0",
    internal * (biaya - biaya) == 0 and harapan["a"]["laba_produksi"] == eksternal * (harga_ekst - biaya),
    str(harapan["a"]["laba_produksi"]))
cek("semua laba positif dan kelipatan 1.000.000",
    all(harapan[k][kk] > 0 and harapan[k][kk] % 1_000_000 == 0
        for k in harapan for kk in ("laba_produksi", "laba_perakitan", "laba_total")),
    "ada laba tidak positif/bukan kelipatan 1jt")

# --- Bandingkan dengan meta.json ---
sh = meta.get("skenario_harapan", {})
bad = []
for k in ("a", "b", "c"):
    for key, v in harapan[k].items():
        if Fraction(sh.get(k, {}).get(key, -1)) != v:
            bad.append((k, key))
cek("meta skenario_harapan = hitungan independen (3 x 8)", not bad, str(bad))
cek("meta pembuktian 0 dan 0",
    meta.get("pembuktian", {}) == {"selisih_a_b": 0, "selisih_a_c": 0},
    str(meta.get("pembuktian")))
cek("meta rekomendasi = C", meta.get("rekomendasi") == "C", str(meta.get("rekomendasi")))
alasan = meta.get("alasan_harapan", "")
cek("alasan menyebut fakta kunci",
    all(f in alasan for f in ["Rp80.000", "2.000 unit", "Rp60.000.000", "Rp300.000.000",
                               "Rp320.000.000", "Rp620.000.000"]),
    alasan[:100])

# --- Sel jawaban kuning kosong: 24 + 2 + 2 = 28 ---
ps = wb["Perbandingan Skenario"]
jawab = [(r, c) for r in range(5, 13) for c in (2, 3, 4)]
jawab += [(15, 2), (16, 2), (19, 3), (20, 3)]
cek("28 sel jawaban kuning kosong",
    len(jawab) == 28 and all(ps.cell(r, c).value is None and is_yellow(ps.cell(r, c)) for r, c in jawab),
    f"n={len(jawab)}")
cek("jawaban Pembuktian di B15/B16 (gabung ke D)",
    ps["B15"].value is None and ps["C15"].value is None and ps["D15"].value is None,
    "ada isi di B15:D16")
# Tidak ada sel kosong lain di Perbandingan Skenario (kecuali pengikut merge + baris pemisah 13, 17)
stray = []
for r in range(1, 21):
    if r in (13, 17):
        continue
    for c in range(1, 5):
        cell = ps.cell(r, c)
        if isinstance(cell, MergedCell):
            continue
        if cell.value is None and (r, c) not in jawab:
            stray.append(cell.coordinate)
cek("tidak ada sel kosong lain di Perbandingan Skenario", not stray, str(stray[:8]))
# Tidak ada sel kosong lain di Data Biaya & Volume (kecuali pengikut merge)
stray_d = []
for r in range(1, 20):
    for c in range(1, 4):
        cell = ds.cell(r, c)
        if isinstance(cell, MergedCell):
            continue
        if cell.value is None:
            stray_d.append(cell.coordinate)
cek("tidak ada sel kosong lain di Data Biaya & Volume", not stray_d, str(stray_d[:8]))

print(f"\nTOTAL: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
