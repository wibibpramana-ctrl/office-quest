#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-17 Office Quest.

Membaca .xlsx dari disk, menghitung ulang jawaban harapan dengan Fraction
dari data file (bukan dari generator), lalu membandingkannya dengan meta.json.
Juga memeriksa struktur sheet, sel kuning, dan syarat rancangan.
"""
import json
import os
from collections import Counter
from fractions import Fraction
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-17-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

YELLOW = "00FFF3B0"
lolos = []
gagal = []


def cek(nama, ok, detail=""):
    (lolos if ok else gagal).append(nama + (f" — {detail}" if detail and not ok else ""))


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

# ---------- 1. Struktur ----------
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Shrinkage"], str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-17 — Audit Stok dan Shrinkage Supermarket", repr(ws["A1"].value))
cek("subjudul Instruksi", ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT", repr(ws["A2"].value))
cek("subjudul tanpa kata Contoh", "Contoh" not in (ws["A2"].value or ""))
info = {}
for r in range(4, 11):
    info[ws.cell(row=r, column=1).value] = ws.cell(row=r, column=3).value
cek("info Kode", info.get("Kode tantangan") == "U-17", str(info))
cek("info Tingkat", info.get("Tingkat") == "Sulit")
cek("info Pemberi", info.get("Pemberi") == "Dito")
cek("info Jenis", info.get("Jenis") == "Audit — studi kasus supermarket", repr(info.get("Jenis")))
cek("info Hadiah", info.get("Hadiah") == "10.000 koin  (tanpa XP — XP hanya dari tugas harian)", repr(info.get("Hadiah")))
cek("info Syarat lulus", info.get("Syarat lulus") == "Skor ≥ 80", repr(info.get("Syarat lulus")))
cek("info Perkiraan", info.get("Perkiraan") == "Barang rusak yang tercatat tidak boleh ikut dihitung sebagai kehilangan.")

# Contoh rumus di Instruksi: petik lurus, sesuai kolom/baris sebenarnya.
teks_instruksi = "\n".join(
    str(ws.cell(row=r, column=1).value or "") for r in range(1, ws.max_row + 1)
)
for rumus in ("=E5-F5-G5", "=H5*D5", "=SUMIF($C$5:$C$204,$A208,$I$5:$I$204)",
              "=C208/B208", "=SUM(B208:B212)", "=SUM(C208:C212)",
              '=IF(D208>2%,"Investigasi","Wajar")'):
    cek(f"contoh rumus ada: {rumus}", rumus in teks_instruksi)
cek("rumus IF jebakan batas disebut", "TEPAT 2%" in teks_instruksi)
# Petik keriting di prosa boleh; di dalam contoh rumus harus petik lurus.
import re
for m in re.finditer(r"=[A-Z]+\([^)]*\)", teks_instruksi):
    cek(f"rumus tanpa petik keriting: {m.group(0)[:40]}",
        "“" not in m.group(0) and "”" not in m.group(0))

# ---------- 2. Sheet Shrinkage: struktur data ----------
ds = wb["Shrinkage"]
cek("header Shrinkage persis",
    [ds.cell(row=4, column=c).value for c in range(1, 10)] ==
    ["Kode SKU", "Nama Barang", "Kategori", "Harga Satuan (Rp)", "Stok Sistem",
     "Stok Fisik", "Barang Rusak Tercatat", "Shrinkage (unit)", "Shrinkage (Rp)"])

rows = []
for r in range(5, 205):
    rows.append(tuple(ds.cell(row=r, column=c).value for c in range(1, 10)))
cek("tepat 200 baris SKU", len(rows) == 200)
kode = [x[0] for x in rows]
cek("Kode SKU unik SKU-001..SKU-200",
    kode == [f"SKU-{i:03d}" for i in range(1, 201)])
nama = [x[1] for x in rows]
cek("Nama Barang unik", len(set(nama)) == 200)
kat = [x[2] for x in rows]
cek("5 kategori, 40 SKU tiap kategori",
    Counter(kat) == Counter({"Makanan Kering": 40, "Minuman": 40, "Perawatan Diri": 40,
                             "Rumah Tangga": 40, "Makanan Segar": 40}), str(Counter(kat)))
cek("Harga Satuan kelipatan 500", all(isinstance(x[3], int) and x[3] % 500 == 0 for x in rows))
cek("Stok Fisik <= Stok Sistem", all(x[5] <= x[4] for x in rows))
cek("Barang Rusak <= Sistem - Fisik", all(x[6] <= x[4] - x[5] for x in rows))
cek("semua stok bilangan bulat >= 0",
    all(isinstance(v, int) and v >= 0 for x in rows for v in x[4:7]))

# Sel jawaban H dan I: kosong dan kuning.
kuning_HI = [(r, c) for r in range(5, 205) for c in (8, 9)
             if ds.cell(row=r, column=c).fill.fgColor.rgb == YELLOW]
cek("400 sel jawaban H/I kuning", len(kuning_HI) == 400, str(len(kuning_HI)))
cek("sel jawaban H/I kosong",
    all(ds.cell(row=r, column=c).value is None for r, c in kuning_HI))

# ---------- 3. Blok Rekap ----------
cek("heading Rekap", ds.cell(row=206, column=1).value == "Rekap per Kategori")
cek("header Rekap persis",
    [ds.cell(row=207, column=c).value for c in range(1, 6)] ==
    ["Kategori", "Penjualan Kategori (Rp)", "Total Shrinkage (Rp)", "% Shrinkage", "Status"])
cek("label Total", ds.cell(row=213, column=1).value == "Total")
for r in range(208, 214):
    for c in (3, 4, 5) if r <= 212 else (2, 3):
        cell = ds.cell(row=r, column=c)
        cek(f"sel jawaban Rekap R{r}C{c} kuning+kosong",
            cell.fill.fgColor.rgb == YELLOW and cell.value is None)
for r in range(208, 213):
    cek(f"sel % Rekap R{r} format 0%",
        ds.cell(row=r, column=4).number_format == "0%")
cek("Penjualan Rekap terisi",
    all(isinstance(ds.cell(row=r, column=2).value, int) for r in range(208, 213)))

# Tidak ada sel kosong lain (di luar yang disengaja):
# - baris pemisah 205 (kosong), pasangan merge judul (A1:I1 dst.),
#   kolom F:I di blok Rekap (rekap hanya 5 kolom), D213/E213 (bukan jawaban).
disengaja = set()
for r in range(1, 5):
    pass  # baris judul: sel kanan merge
merge_kiri = set()
for m in ds.merged_cells.ranges:
    for rr in range(m.min_row, m.max_row + 1):
        for cc in range(m.min_col, m.max_col + 1):
            if (rr, cc) != (m.min_row, m.min_col):
                merge_kiri.add((rr, cc))
kosong_lain = []
for row in ds.iter_rows():
    for c in row:
        if c.value is None and c.fill.fgColor.rgb != YELLOW and (c.row, c.column) not in merge_kiri:
            if c.row == 205:
                continue
            if 206 <= c.row <= 213 and c.column >= 6:
                continue
            if (c.row, c.column) in ((213, 4), (213, 5)):
                continue
            kosong_lain.append((c.row, c.column))
cek("tidak ada sel kosong lain di Shrinkage", not kosong_lain, str(kosong_lain[:10]))

# ---------- 4. Hitung ulang independen vs meta ----------
# SKU
ok_sku = True
for i, x in enumerate(rows):
    kode_sku, nama_b, kategori, harga, sistem, fisik, rusak, _, _ = x
    shrink_u = sistem - fisik - rusak
    shrink_rp = shrink_u * harga
    e = meta["sku_harapan"][i]
    if not (e["kode_sku"] == kode_sku and e["nama_barang"] == nama_b
            and e["kategori"] == kategori and e["harga_satuan"] == harga
            and e["stok_sistem"] == sistem and e["stok_fisik"] == fisik
            and e["barang_rusak"] == rusak
            and e["shrinkage_unit"] == shrink_u and e["shrinkage_rp"] == shrink_rp):
        ok_sku = False
        print("  MISMATCH SKU", kode_sku, e, (shrink_u, shrink_rp))
        break
cek("sku_harapan == hitungan independen (200)", ok_sku)

# Rekap
for j, rek in enumerate(meta["rekap_harapan"]):
    kat_r = rek["kategori"]
    total = sum(s["shrinkage_rp"] for s in meta["sku_harapan"] if s["kategori"] == kat_r)
    persen = Fraction(total, rek["penjualan_kategori"])
    status = "Investigasi" if persen > Fraction(2, 100) else "Wajar"
    cek(f"rekap {kat_r}: total {total}", rek["total_shrinkage_rp"] == total,
        f"meta {rek['total_shrinkage_rp']} vs hitung {total}")
    cek(f"rekap {kat_r}: persen bulat {float(persen)}",
        persen * 100 == int(persen * 100) and rek["persen_shrinkage"] == float(persen))
    cek(f"rekap {kat_r}: status {status}", rek["status"] == status)
cek("Penjualan Rekap == meta",
    [ds.cell(row=r, column=2).value for r in range(208, 213)] ==
    [rek["penjualan_kategori"] for rek in meta["rekap_harapan"]])
tot_penj = sum(rek["penjualan_kategori"] for rek in meta["rekap_harapan"])
tot_shr = sum(rek["total_shrinkage_rp"] for rek in meta["rekap_harapan"])
cek("total_harapan == jumlah rekap",
    meta["total_harapan"] == {"total_penjualan": tot_penj, "total_shrinkage_rp": tot_shr},
    str(meta["total_harapan"]))

# ---------- 5. Syarat rancangan ----------
cek("minimal 2 Investigasi",
    sum(1 for r in meta["rekap_harapan"] if r["status"] == "Investigasi") >= 2)
cek("minimal 2 Wajar",
    sum(1 for r in meta["rekap_harapan"] if r["status"] == "Wajar") >= 2)
cek("tepat 1 kategori di 2% tepat",
    sum(1 for r in meta["rekap_harapan"] if r["persen_shrinkage"] == 0.02) == 1)
cek("total Shrinkage tiap kategori berbeda",
    len({r["total_shrinkage_rp"] for r in meta["rekap_harapan"]}) == 5)
cek("minimal 10 SKU shrinkage 0",
    sum(1 for s in meta["sku_harapan"] if s["shrinkage_unit"] == 0) >= 10,
    str(sum(1 for s in meta["sku_harapan"] if s["shrinkage_unit"] == 0)))
cek("minimal 20 SKU barang rusak > 0",
    sum(1 for s in meta["sku_harapan"] if s["barang_rusak"] > 0) >= 20,
    str(sum(1 for s in meta["sku_harapan"] if s["barang_rusak"] > 0)))

# ---------- 6. Meta ----------
cek("meta kode/tingkat/hadiah/skor",
    (meta["kode_tantangan"], meta["tingkat"], meta["hadiah_koin"], meta["skor_minimum"])
    == ("U-17", "Sulit", 10000, 80))
cek("meta sheets/slug", meta["sheets"] == ["Instruksi", "Shrinkage"]
    and meta["slug"] == "tantangan-sulit-u-17-office-quest")

# ---------- 7. Tidak ada rumus terisi ----------
n_formula = 0
for wsn in wb.sheetnames:
    for row in wb[wsn].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_formula += 1
cek("0 rumus terisi di template", n_formula == 0, str(n_formula))

print(f"\nLOLOS: {len(lolos)}")
for g in gagal:
    print("GAGAL:", g)
print(f"GAGAL: {len(gagal)}")
if gagal:
    raise SystemExit(1)
print("U-17 TERVERIFIKASI.")
