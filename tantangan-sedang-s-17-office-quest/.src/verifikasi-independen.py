#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sedang S-17 Office Quest (xlsx).

Membaca ulang .xlsx + meta.json dan menghitung jawaban harapan dari data
di file (Fraction) — bukan menyalin dari generator.
"""
import json
import os
from fractions import Fraction
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
wb = load_workbook(os.path.join(BASE, "tantangan-sedang-s-17-office-quest.xlsx"))
ok = []


def cek(nama, benar):
    ok.append(benar)
    print(("LOLOS " if benar else "GAGAL ") + nama)


cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "HPP Kopi"])
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "S-17 — Hitung HPP Warung Kopi")
cek("subjudul Instruksi", ws["A2"].value == "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
    and "Contoh" not in ws["A2"].value)
info = [(ws.cell(row=r, column=1).value, ws.cell(row=r, column=3).value) for r in range(4, 11)]
cek("7 baris info persis", info == [
    ("Kode tantangan", "S-17"), ("Tingkat", "Sedang"), ("Pemberi", "Miko"),
    ("Jenis", "Keuangan & Anggaran"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Pengenalan HPP yang jadi fondasi tantangan kuliner di tingkat Sulit."),
])
teks = " ".join(str(c.value) for row in ws.iter_rows() for c in row if isinstance(c.value, str))
for rumus in ["=B5*D5", "=SUM(E5:E9)", "=A16-$E$12", "=B16/A16"]:
    cek("contoh rumus ada: " + rumus, rumus in teks)
cek("contoh rumus tanpa petik keriting",
    all("\u201c" not in s and "\u201d" not in s for s in teks.split() if s.startswith("=")))
cek("Instruksi sebut HPP = JUMLAH kelima bahan", "JUMLAH biaya kelima bahan" in teks)

ds = wb["HPP Kopi"]
cek("judul sheet HPP", ds["A1"].value == "HPP Kopi — Warung Kopi Langganan Kantor")
cek("header bahan persis", [ds.cell(row=4, column=c).value for c in range(1, 6)] ==
    ["Bahan", "Pemakaian per Cangkir", "Satuan", "Harga per Satuan (Rp)", "Biaya per Cangkir (Rp)"])
bahan = [[ds.cell(row=r, column=c).value for c in range(1, 6)] for r in range(5, 10)]
cek("5 baris bahan persis", bahan == [
    ["Biji Kopi", 15, "gram", 200, None], ["Susu", 100, "ml", 25, None],
    ["Gula", 10, "gram", 15, None], ["Cup", 1, "buah", 1500, None],
    ["Sedotan", 1, "buah", 200, None]])
cek("Biaya per Cangkir kuning+kosong",
    all(ds.cell(row=r, column=5).value is None
        and ds.cell(row=r, column=5).fill.fgColor.rgb == "00FFF3B0" for r in range(5, 10)))
cek("baris 10 pemisah kosong", all(ds.cell(row=10, column=c).value is None for c in range(1, 6)))
cek("heading HPP baris 11", ds["A11"].value == "HPP — Harga Pokok per Cangkir")
cek("label HPP baris 12", ds["A12"].value == "HPP per Cangkir")
cek("sel HPP E12 kuning+kosong", ds["E12"].value is None and ds["E12"].fill.fgColor.rgb == "00FFF3B0")
cek("baris 13 pemisah kosong", all(ds.cell(row=13, column=c).value is None for c in range(1, 6)))
cek("heading Margin baris 14", ds["A14"].value == "Margin — 3 Skenario Harga Jual")
cek("header Margin persis", [ds.cell(row=15, column=c).value for c in range(1, 4)] ==
    ["Harga Jual (Rp)", "Margin per Cangkir (Rp)", "Margin %"])
sken = [[ds.cell(row=r, column=c).value for c in range(1, 4)] for r in range(16, 19)]
cek("3 skenario harga jual persis", [s[0] for s in sken] == [10500, 12250, 14700])
cek("sel Margin kuning+kosong",
    all(ds.cell(row=r, column=c).value is None
        and ds.cell(row=r, column=c).fill.fgColor.rgb == "00FFF3B0"
        for r in range(16, 19) for c in (2, 3)))
cek("format Margin % = 0%", all(ds.cell(row=r, column=3).number_format == "0%" for r in range(16, 19)))
cek("format Biaya/HPP/Margin Rp = #,##0",
    all(ds.cell(row=r, column=5).number_format == "#,##0" for r in range(5, 10))
    and ds["E12"].number_format == "#,##0"
    and all(ds.cell(row=r, column=2).number_format == "#,##0" for r in range(16, 19)))

# Sel kosong lain: hanya baris pemisah (10, 13), pasangan merge, sel jawaban
# kuning (E5:E9, E12, B16:C18 — memang harus kosong untuk diisi pemain),
# dan D/E blok Margin (baris 15-18 — tabel Margin hanya 3 kolom).
jawaban = {f"E{r}" for r in range(5, 10)} | {"E12"} | {f"{k}{r}" for r in range(16, 19) for k in "BC"}
kosong_lain = []
for row in ds.iter_rows():
    for c in row:
        if c.value is None and c.row not in (10, 13):
            kosong_lain.append(c.coordinate)
merged = set()
for rng in ds.merged_cells.ranges:
    for rr in range(rng.min_row, rng.max_row + 1):
        for cc in range(rng.min_col, rng.max_col + 1):
            if not (rr == rng.min_row and cc == rng.min_col):
                merged.add(f"{chr(64 + cc)}{rr}")
sisa = [k for k in kosong_lain if k not in merged and k not in jawaban
        and not (k[0] in "DE" and int(k[1:]) in (15, 16, 17, 18))]
cek("tidak ada sel kosong lain di HPP Kopi", sisa == [])

# Hitungan independen (Fraction, dari data file — bukan dari generator)
biaya = [Fraction(b[1]) * Fraction(b[3]) for b in bahan]
cek("biaya per bahan bulat", all(x.denominator == 1 for x in biaya))
hpp = sum(biaya)
cek("HPP = 7350", hpp == 7350)
margin = [(Fraction(s[0]) - hpp, (Fraction(s[0]) - hpp) / Fraction(s[0])) for s in sken]
cek("margin % bilangan bulat persen", all(m[1] * 100 == int(m[1] * 100) for m in margin))
meta = json.load(open(os.path.join(BASE, "meta.json")))
cek("meta biaya cocok",
    [e["biaya"] for e in meta["biaya_per_bahan_harapan"]] == [int(x) for x in biaya]
    and [e["bahan"] for e in meta["biaya_per_bahan_harapan"]] == [b[0] for b in bahan])
cek("meta HPP cocok", meta["hpp_per_cangkir"] == int(hpp))
cek("meta margin cocok",
    [(e["harga_jual"], e["margin"], e["margin_persen"]) for e in meta["margin_harapan"]] ==
    [(s[0], int(m[0]), float(m[1])) for s, m in zip(sken, margin)])
cek("meta kode/tingkat/hadiah/skor/sheets/slug",
    (meta["kode_tantangan"], meta["tingkat"], meta["hadiah_koin"], meta["skor_minimum"],
     meta["sheets"], meta["slug"]) ==
    ("S-17", "Sedang", 2500, 70, ["Instruksi", "HPP Kopi"], "tantangan-sedang-s-17-office-quest"))
v = json.load(open(os.path.join(BASE, ".src", "validate", "xlsx.json")))
cek("validasi: 0 rumus, 62 sel terisi", v["formulas"] == 0 and v["populated_cells"] == 62)
print("ukuran xlsx:", os.path.getsize(os.path.join(
    BASE, "tantangan-sedang-s-17-office-quest.xlsx")), "byte")
print(f"\n{sum(ok)}/{len(ok)} cek lolos")
