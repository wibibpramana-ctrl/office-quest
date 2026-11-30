#!/usr/bin/env python3
"""Verifikasi independen S-22: buka .xlsx, hitung ulang jawaban dari data
di file, bandingkan dengan meta.json. Tidak memakai data dari generate.py."""
import datetime
import json
import os
import re
import sys
from collections import Counter

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sedang-s-22-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

ok = 0
fail = []

def cek(nama, benar):
    global ok
    if benar:
        ok += 1
        print(f"  LULUS  {nama}")
    else:
        fail.append(nama)
        print(f"  GAGAL  {nama}")

wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== Struktur ==")
cek("tepat 3 sheet", wb.sheetnames == ["Instruksi", "Mutasi Stok", "Daftar SKU"])
ins = wb["Instruksi"]
cek("judul A1 persis", ins["A1"].value == "S-22 — Stok Gudang Saat Promo 11.11")
cek("subjudul A2 persis",
    ins["A2"].value == "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT")
cek("subjudul tanpa kata Contoh", "Contoh" not in (ins["A2"].value or ""))
info = {ins.cell(row=r, column=1).value: ins.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info persis", info == {
    "Kode tantangan": "S-22",
    "Tingkat": "Sedang",
    "Pemberi": "Miko",
    "Jenis": "Stok & Inventaris",
    "Hadiah": "2.500 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 70",
    "Perkiraan": "Tiga sumber angka harus digabung per SKU, bukan per baris.",
})
teks_ins = "\n".join(str(c.value) for row in ins.iter_rows() for c in row if c.value)
cek("Instruksi sebut jebakan batas (TEPAT sama dengan Batas Aman)",
    "TEPAT sama dengan Batas Aman" in teks_ins)
cek("Instruksi sebut contoh SUMIFS sesuai rentang mutasi",
    "=SUMIFS('Mutasi Stok'!$D$5:$D$102" in teks_ins)
cek("Instruksi sebut contoh IF sesuai kolom Daftar SKU",
    '=IF(G5<C5,"Pesan Sekarang","Aman")' in teks_ins)
cek("Instruksi sebut contoh Sisa =D5-E5+F5", "=D5-E5+F5" in teks_ins)
# Petik keriting hanya boleh di prosa, TIDAK di dalam contoh rumus.
# (Regex =NAMA(...) tidak menangkap =D5-E5+F5 yang tanpa kurung, jadi
# ketiga contoh dicek sebagai string persis.)
contoh_rumus = [
    "=SUMIFS('Mutasi Stok'!$D$5:$D$102,'Mutasi Stok'!$B$5:$B$102,$A5,'Mutasi Stok'!$C$5:$C$102,\"Stok Awal\")",
    "=D5-E5+F5",
    '=IF(G5<C5,"Pesan Sekarang","Aman")',
]
cek("ketiga contoh rumus ada di Instruksi dan tanpa petik keriting",
    all(c in teks_ins for c in contoh_rumus)
    and all("\u201c" not in c and "\u201d" not in c and "\u2018" not in c and "\u2019" not in c
            for c in contoh_rumus))

print("== Mutasi Stok ==")
ms = wb["Mutasi Stok"]
cek("header Mutasi persis",
    [ms.cell(row=4, column=c).value for c in range(1, 5)] == ["Tanggal", "SKU", "Jenis", "Jumlah"])
rows = [[ms.cell(row=r, column=c).value for c in range(1, 5)] for r in range(5, 103)]
cek("tepat 98 baris mutasi", len(rows) == 98)
cek("semua Tanggal nilai tanggal asli 1-11 Nov 2026",
    all(isinstance(v[0], (datetime.date, datetime.datetime))
        and datetime.date(2026, 11, 1) <= (v[0].date() if isinstance(v[0], datetime.datetime) else v[0]) <= datetime.date(2026, 11, 11)
        for v in rows))
cek("SKU hanya 10 nilai SKU-01..SKU-10",
    {v[1] for v in rows} == {f"SKU-{i:02d}" for i in range(1, 11)})
cek("Jenis hanya 3 nilai yang ditentukan",
    set(v[2] for v in rows) == {"Stok Awal", "Penjualan Promo", "Barang Masuk"})
cek("Jumlah bilangan bulat 1-100",
    all(isinstance(v[3], int) and 1 <= v[3] <= 100 for v in rows))
hitung_jenis = Counter((v[1], v[2]) for v in rows)
cek("tepat 1 Stok Awal per SKU",
    all(hitung_jenis[(f"SKU-{i:02d}", "Stok Awal")] == 1 for i in range(1, 11)))
cek("tiap SKU >=1 Penjualan Promo dan >=1 Barang Masuk",
    all(hitung_jenis[(f"SKU-{i:02d}", "Penjualan Promo")] >= 1
        and hitung_jenis[(f"SKU-{i:02d}", "Barang Masuk")] >= 1 for i in range(1, 11)))
cek("tidak ada sel kosong di Mutasi Stok (baris 5-102, kolom A-D)",
    all(v is not None for baris in rows for v in baris))

print("== Daftar SKU ==")
dk = wb["Daftar SKU"]
cek("header Daftar SKU persis",
    [dk.cell(row=4, column=c).value for c in range(1, 9)] == [
        "SKU", "Nama Barang", "Batas Aman", "Stok Awal", "Penjualan Promo",
        "Barang Masuk", "Sisa Stok", "Status"])
cek("Daftar SKU tepat 10 baris (5-14)",
    all(dk.cell(row=r, column=1).value == f"SKU-{r - 4:02d}" for r in range(5, 15)))
cek("Batas Aman bilangan bulat 10-50",
    all(isinstance(dk.cell(row=r, column=3).value, int)
        and 10 <= dk.cell(row=r, column=3).value <= 50 for r in range(5, 15)))
kuning = all(
    dk.cell(row=r, column=c).value is None
    and str(dk.cell(row=r, column=c).fill.fgColor.rgb) == "00FFF3B0"
    for r in range(5, 15) for c in range(4, 9))
cek("kelima kolom jawaban (D-H) kosong dan kuning FFF3B0", kuning)
cek("tidak ada sel kosong lain di Daftar SKU (baris 5-14)",
    all(dk.cell(row=r, column=c).value is not None
        for r in range(5, 15) for c in range(1, 4)))

print("== Jawaban harapan (hitung independen dari file) ==")
hitung = {}
for sku in [f"SKU-{i:02d}" for i in range(1, 11)]:
    awal = sum(v[3] for v in rows if v[1] == sku and v[2] == "Stok Awal")
    jual = sum(v[3] for v in rows if v[1] == sku and v[2] == "Penjualan Promo")
    masuk = sum(v[3] for v in rows if v[1] == sku and v[2] == "Barang Masuk")
    batas = dk.cell(row=5 + int(sku[-2:]) - 1, column=3).value
    sisa = awal - jual + masuk
    hitung[sku] = {
        "sku": sku,
        "nama_barang": dk.cell(row=5 + int(sku[-2:]) - 1, column=2).value,
        "batas_aman": batas,
        "stok_awal": awal,
        "penjualan_promo": jual,
        "barang_masuk": masuk,
        "sisa_stok": sisa,
        "status": "Pesan Sekarang" if sisa < batas else "Aman",
    }
harapan_meta = {e["sku"]: e for e in meta["stok_harapan"]}
cek("stok_harapan meta sama persis dengan hitungan independen dari file",
    harapan_meta == hitung)
cek("tidak ada sisa negatif", all(h["sisa_stok"] >= 0 for h in hitung.values()))
cek("ada SKU Pesan Sekarang dan ada SKU Aman",
    {"Pesan Sekarang", "Aman"} <= {h["status"] for h in hitung.values()})
cek("tepat satu SKU sisa == batas aman dan berstatus Aman",
    sum(1 for h in hitung.values() if h["sisa_stok"] == h["batas_aman"]) == 1
    and all(h["status"] == "Aman" for h in hitung.values()
            if h["sisa_stok"] == h["batas_aman"]))
cek("SKU di batas adalah SKU-02 (Gula Pasir 1 kg, sisa 25 = batas 25)",
    hitung["SKU-02"]["sisa_stok"] == 25 and hitung["SKU-02"]["batas_aman"] == 25)

print("== Meta ==")
cek("meta kode/tingkat/hadiah/skor/sheets/slug benar",
    (meta["kode_tantangan"], meta["tingkat"], meta["hadiah_koin"],
     meta["skor_minimum"], meta["sheets"], meta["slug"]) == (
        "S-22", "Sedang", 2500, 70,
        ["Instruksi", "Mutasi Stok", "Daftar SKU"],
        "tantangan-sedang-s-22-office-quest"))
cek("0 rumus terisi di file",
    not any(isinstance(c.value, str) and c.value.startswith("=")
            for ws in wb.worksheets for row in ws.iter_rows() for c in row))

print(f"\n{ok} lolos, {len(fail)} gagal")
if fail:
    print("GAGAL:", fail)
    sys.exit(1)
print("Sisa stok per SKU:")
for sku, h in hitung.items():
    print(f"  {sku} {h['nama_barang']}: sisa {h['sisa_stok']} (batas {h['batas_aman']}) -> {h['status']}")
