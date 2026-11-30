#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-14 Office Quest.

Membaca .xlsx dari disk, menghitung ulang jawaban dengan Fraction,
membandingkan dengan meta.json. Tidak memakai data generator.
"""
import json
import os
from fractions import Fraction

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-14-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

YELLOW = "00FFF3B0"
lolos = 0
gagal = []


def cek(nama, ok, detail=""):
    global lolos
    if ok:
        lolos += 1
        print(f"  LULUS  {nama}")
    else:
        gagal.append(nama)
        print(f"  GAGAL  {nama}  {detail}")


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== Struktur ==")
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Titik Impas"], str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-14 — Titik Impas Pabrik Roti yang Mau Membesar", repr(ws["A1"].value))
cek("subjudul Instruksi",
    ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT",
    repr(ws["A2"].value))
cek("subjudul tanpa kata Contoh", "Contoh" not in (ws["A2"].value or ""))
info = {}
for r in range(4, 11):
    info[ws.cell(row=r, column=1).value] = ws.cell(row=r, column=3).value
cek("7 baris info persis", info == {
    "Kode tantangan": "U-14",
    "Tingkat": "Sulit",
    "Pemberi": "Miko",
    "Jenis": "Analisis — studi kasus manufaktur kecil",
    "Hadiah": "10.000 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 70",
    "Perkiraan": "Keputusan pindah tempat bergantung penuh pada tabel ini.",
}, str(info))
cek("meta kode/tingkat/hadiah/skor",
    meta["kode_tantangan"] == "U-14" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 70)
cek("meta sheets/slug", meta["sheets"] == ["Instruksi", "Titik Impas"]
    and meta["slug"] == "tantangan-sulit-u-14-office-quest")

print("== Contoh rumus (petik lurus) ==")
teks_instruksi = "\n".join(
    str(ws.cell(row=r, column=1).value or "")
    for r in range(1, ws.max_row + 1)
)
contoh = [
    '=SUMIF(E5:E24,"Tetap",C5:C24)',
    '=SUMIF(E5:E24,"Variabel",C5:C24)',
    "=E27-E32",
    "=E31/E33",
    "=E34*E27",
    "=(E31+15000000)/E33",
    "=E31-C5+E28",
    "=E32",
    "=E33",
    "=E39/E41",
    "=E42*E27",
    "=(E39+15000000)/E41",
]
for rum in contoh:
    cek(f"contoh rumus {rum}", rum in teks_instruksi)
# Cek petik keriting hanya di dalam rumus (bukan prosa): cari semua "=..." di teks.
import re
for m in re.finditer(r"=[A-Z0-9$()+\-*/,\"]+", teks_instruksi):
    frag = m.group(0)
    cek(f"rumus tanpa petik keriting: {frag[:40]}", "\u201c" not in frag and "\u201d" not in frag)

print("== Sheet Titik Impas ==")
ds = wb["Titik Impas"]
cek("header persis", [ds.cell(row=4, column=c).value for c in range(1, 6)]
    == ["No", "Biaya", "Jumlah (Rp)", "Satuan", "Jenis"])
nama = [ds.cell(row=r, column=2).value for r in range(5, 25)]
jumlah = [ds.cell(row=r, column=3).value for r in range(5, 25)]
satuan = [ds.cell(row=r, column=4).value for r in range(5, 25)]
cek("tepat 20 baris biaya, nama unik", len(nama) == 20 and len(set(nama)) == 20, str(nama))
cek("Jumlah kelipatan 500", all(isinstance(v, int) and v % 500 == 0 for v in jumlah), str(jumlah))
cek("Satuan hanya per bulan/per roti", set(satuan) <= {"per bulan", "per roti"}, str(set(satuan)))
cek("kolom Jenis 20 sel kuning kosong",
    all(ds.cell(row=r, column=5).value is None
        and ds.cell(row=r, column=5).fill.fgColor.rgb == YELLOW for r in range(5, 25)))
cek("Harga Jual E27 terisi 15000", ds["E27"].value == 15000, repr(ds["E27"].value))
cek("Sewa Baru E28 terisi 12000000", ds["E28"].value == 12000000, repr(ds["E28"].value))
cek("Sewa Lama C5 terisi 6000000", ds["C5"].value == 6000000, repr(ds["C5"].value))
cek("label Harga Jual", ds["A27"].value == "Harga Jual per Roti", repr(ds["A27"].value))
cek("label Sewa Baru", ds["A28"].value == "Sewa Tempat Baru (per bulan)", repr(ds["A28"].value))
label_sebelum = [ds.cell(row=r, column=1).value for r in range(31, 37)]
label_sesudah = [ds.cell(row=r, column=1).value for r in range(39, 45)]
cek("label blok Sebelum", label_sebelum == [
    "Biaya Tetap per Bulan", "Biaya Variabel per Roti", "Margin Kontribusi per Roti",
    "Titik Impas (unit)", "Titik Impas (Rp)", "Target Penjualan untuk Laba 15.000.000 (unit)",
], str(label_sebelum))
cek("label blok Sesudah", label_sesudah == label_sebelum, str(label_sesudah))
cek("12 sel jawaban kuning kosong",
    all(ds.cell(row=r, column=5).value is None
        and ds.cell(row=r, column=5).fill.fgColor.rgb == YELLOW
        for r in list(range(31, 37)) + list(range(39, 45))))
# Hitung sel kosong yang bukan pemisah/jawaban secara eksplisit.
# Sel kanan merge (nilainya hidup di sel kiri atas merge) bukan sel kosong.
merge_kanan = set()
for mr in ds.merged_cells.ranges:
    for rr in range(mr.min_row, mr.max_row + 1):
        for cc in range(mr.min_col, mr.max_col + 1):
            if (rr, cc) != (mr.min_row, mr.min_col):
                merge_kanan.add((rr, cc))
kosong_tak_sengaja = []
for r in range(1, 45):
    for c in range(1, 6):
        cell = ds.cell(row=r, column=c)
        if cell.value is None:
            sengaja = r in (25, 29, 37)  # baris pemisah
            sengaja = sengaja or (5 <= r <= 24 and c == 5)  # kolom Jenis
            sengaja = sengaja or (r in list(range(31, 37)) + list(range(39, 45)) and c == 5)  # jawaban
            sengaja = sengaja or (r, c) in merge_kanan  # pasangan merge
            if not sengaja:
                kosong_tak_sengaja.append((r, c))
cek("tidak ada sel kosong tak disengaja", not kosong_tak_sengaja, str(kosong_tak_sengaja))

print("== Hitung ulang independen (Fraction) ==")
# Klasifikasi diambil dari meta (jawaban harapan), bukan dari generator.
jenis_meta = {e["biaya"]: e["jenis"] for e in meta["biaya_harapan"]}
cek("biaya_harapan cocok dengan file",
    all(e["biaya"] == n and e["jumlah"] == j and e["satuan"] == s
        for e, n, j, s in zip(meta["biaya_harapan"], nama, jumlah, satuan)))
tetap = sum(j for n, j, s in zip(nama, jumlah, satuan) if jenis_meta[n] == "Tetap")
variabel = sum(j for n, j, s in zip(nama, jumlah, satuan) if jenis_meta[n] == "Variabel")
cek("jumlah item Tetap 8", sum(1 for n in nama if jenis_meta[n] == "Tetap") == 8)
cek("jumlah item Variabel 12", sum(1 for n in nama if jenis_meta[n] == "Variabel") == 12)
cek("harga jual meta", meta["harga_jual_per_roti"] == 15000)
cek("sewa lama meta", meta["sewa_lama"] == 6000000)
cek("sewa baru meta", meta["sewa_baru"] == 12000000)
margin = meta["harga_jual_per_roti"] - variabel


def hitung_skenario(t):
    bu = Fraction(t, margin)
    tg = Fraction(t + 15000000, margin)
    return {
        "biaya_tetap": t,
        "biaya_variabel_per_roti": variabel,
        "margin_kontribusi": margin,
        "bep_unit": int(bu),
        "bep_rupiah": int(bu) * meta["harga_jual_per_roti"],
        "target_unit_laba_15jt": int(tg),
    }


sebelum = hitung_skenario(tetap)
sesudah = hitung_skenario(tetap - meta["sewa_lama"] + meta["sewa_baru"])
cek("sebelum == meta", sebelum == meta["sebelum"], f"{sebelum} vs {meta['sebelum']}")
cek("sesudah == meta", sesudah == meta["sesudah"], f"{sesudah} vs {meta['sesudah']}")
cek("semua 12 nilai bilangan bulat",
    all(isinstance(v, int) for d in (sebelum, sesudah) for v in d.values()))
cek("BEP sesudah > sebelum", sesudah["bep_unit"] > sebelum["bep_unit"])
cek("Target sesudah > sebelum",
    sesudah["target_unit_laba_15jt"] > sebelum["target_unit_laba_15jt"])
cek("selisih BEP 800", sesudah["bep_unit"] - sebelum["bep_unit"] == 800)
cek("margin positif", margin > 0, str(margin))

print("== Template tanpa rumus ==")
n_rumus = sum(
    1 for wsn in wb.sheetnames for row in wb[wsn].iter_rows() for c in row
    if isinstance(c.value, str) and c.value.startswith("=")
)
cek("0 rumus terisi", n_rumus == 0, str(n_rumus))

print(f"\n{lolos} LULUS, {len(gagal)} GAGAL")
if gagal:
    print("GAGAL:", gagal)
    raise SystemExit(1)
print("U-14 TERVERIFIKASI.")
