#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-05 Office Quest.

Membaca ulang .xlsx dari disk (bukan dari generator), menghitung jawaban
harapan secara independen, dan membandingkannya dengan meta.json.
Juga memeriksa struktur sheet, header, sel kuning, dan contoh rumus
di Instruksi (petik lurus di dalam rumus, bukan di prosa).
Keluar dengan kode 0 bila semua cek lolos, 1 bila ada yang gagal.
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-05-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

fails = []
passes = []


def cek(nama, ok, detail=""):
    (passes if ok else fails).append(nama + (f" — {detail}" if detail else ""))
    print(("LOLOS  " if ok else "GAGAL  ") + nama + (f" — {detail}" if detail else ""))


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

# --- Struktur ---
cek("2 sheet", wb.sheetnames == ["Instruksi", "Prediksi Stok"], str(wb.sheetnames))
ws = wb["Instruksi"]
cek("Judul Instruksi", ws["A1"].value == "U-05 — Prediksi Stok Tiga Bulan", repr(ws["A1"].value))
cek("Subjudul DRAFT", ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT", repr(ws["A2"].value))
cek("Subjudul tanpa 'Contoh'", "Contoh" not in (ws["A2"].value or ""))
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info", info == {
    "Kode tantangan": "U-05",
    "Tingkat": "Sulit",
    "Pemberi": "Miko",
    "Jenis": "Stok & Inventaris / Analisis",
    "Hadiah": "10.000 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 70",
    "Perkiraan": "Rumus tidak sulit, penalarannya yang diuji.",
}, str(info))
cek("Cerita", ws.cell(row=13, column=1).value == "Toko dua kali kehabisan barang terlaris. Miko minta perkiraan kebutuhan stok dari pola penjualan, bukan dari tebakan.")
instruksi_teks = "\n".join(str(ws.cell(row=r, column=1).value or "") for r in range(1, ws.max_row + 1))
cek("Instruksi sebut jebakan batas", "TEPAT SAMA" in instruksi_teks and "Cukup" in instruksi_teks)

# Contoh rumus: harus ada persis, petik lurus di DALAM rumus.
rumus_contoh = ["=AVERAGE(B5:D5)", "=E5*1,2", '=IF(G5<F5,"Pesan","Cukup")', '=COUNTIF(H5:H34,"Pesan")']
for rc in rumus_contoh:
    cek(f"Contoh rumus ada: {rc}", rc in instruksi_teks)
    # petik keriting tidak boleh ada di dalam substring rumus itu sendiri
    cek(f"Rumus {rc} tanpa petik keriting", "“" not in rc and "”" not in rc)

# --- Sheet Prediksi Stok ---
ds = wb["Prediksi Stok"]
cek("Header Prediksi Stok", [ds.cell(row=4, column=c).value for c in range(1, 9)] == [
    "Barang", "Penjualan Bulan 1", "Penjualan Bulan 2", "Penjualan Bulan 3",
    "Rata-Rata", "Stok Usulan", "Stok Saat Ini", "Status"])
cek("Tepat 30 baris barang", ds.max_row == 37 and all(ds.cell(row=r, column=1).value for r in range(5, 35)))
nama = [ds.cell(row=r, column=1).value for r in range(5, 35)]
cek("Nama barang unik", len(set(nama)) == 30, f"{len(set(nama))} unik")

# Data bulanan + stok saat ini
ok_range = ok_bagi3 = ok_kel5 = ok_variasi = True
for r in range(5, 35):
    b = [ds.cell(row=r, column=c).value for c in (2, 3, 4)]
    stok = ds.cell(row=r, column=7).value
    if not all(isinstance(v, int) and 10 <= v <= 200 for v in b):
        ok_range = False
    if sum(b) % 3 != 0:
        ok_bagi3 = False
    if (sum(b) // 3) % 5 != 0:
        ok_kel5 = False
    if len(set(b)) == 1:
        ok_variasi = False
    if not (isinstance(stok, int) and 0 <= stok <= 250):
        ok_range = False
cek("Penjualan bulanan 10-200 dan stok 0-250", ok_range)
cek("Jumlah 3 bulan habis dibagi 3", ok_bagi3)
cek("Rata-rata kelipatan 5", ok_kel5)
cek("Bulan tidak semuanya sama", ok_variasi)

# Sel jawaban kuning + kosong
YELLOW = "00FFF3B0"
buruk = []
for r in range(5, 35):
    for c in (5, 6, 8):
        cell = ds.cell(row=r, column=c)
        if cell.value is not None or (cell.fill.fgColor.rgb or "") != YELLOW:
            buruk.append((r, c, cell.value, cell.fill.fgColor.rgb))
cek("Kolom jawaban E/F/H kuning+kosong (90 sel)", not buruk, str(buruk[:5]))
rekap = ds.cell(row=37, column=8)
cek("Sel Rekap kuning+kosong", rekap.value is None and (rekap.fill.fgColor.rgb or "") == YELLOW)
cek("Label Rekap", ds.cell(row=37, column=1).value == "Jumlah Barang yang Perlu Dipesan")
# Tidak ada sel kosong lain di luar yang disengaja (baris pemisah 35, heading 36, sel jawaban,
# dan sel-sel di dalam merged range — nilainya hidup di sel kiri atas merge, seperti di M-04).
merged_lain = set()
for rng in ds.merged_cells.ranges:
    for r in range(rng.min_row, rng.max_row + 1):
        for c in range(rng.min_col, rng.max_col + 1):
            if (r, c) != (rng.min_row, rng.min_col):
                merged_lain.add((r, c))
kosong_lain = []
for r in range(1, 38):
    for c in range(1, 9):
        cell = ds.cell(row=r, column=c)
        if cell.value is None:
            if (r, c) in merged_lain:
                continue
            if r in (35, 36):
                continue
            if r == 37 and c > 1:
                continue
            if 5 <= r <= 34 and c in (5, 6, 8):
                continue
            kosong_lain.append((r, c))
cek("Tidak ada sel kosong lain di Prediksi Stok", not kosong_lain, str(kosong_lain[:8]))

# --- Hitungan independen vs meta ---
harapan = []
n_pesan = 0
for r in range(5, 35):
    barang = ds.cell(row=r, column=1).value
    b = [ds.cell(row=r, column=c).value for c in (2, 3, 4)]
    stok = ds.cell(row=r, column=7).value
    rata = Fraction(sum(b), 3)
    assert rata.denominator == 1, f"rata-rata {barang} tidak bulat: {rata}"
    rata = int(rata)
    usulan = Fraction(rata * 6, 5)
    assert usulan.denominator == 1, f"usulan {barang} tidak bulat: {usulan}"
    usulan = int(usulan)
    status = "Pesan" if stok < usulan else "Cukup"
    if status == "Pesan":
        n_pesan += 1
    harapan.append({"barang": barang, "rata_rata": rata, "stok_usulan": usulan, "status": status})
cek("barang_harapan meta = hitungan independen", meta.get("barang_harapan") == harapan)
cek("jumlah_pesan meta = hitungan independen", meta.get("jumlah_pesan") == n_pesan, f"meta={meta.get('jumlah_pesan')} hitung={n_pesan}")
n_cukup = sum(1 for h in harapan if h["status"] == "Cukup")
cek("Minimal 10 Pesan dan 10 Cukup", n_pesan >= 10 and n_cukup >= 10, f"Pesan={n_pesan} Cukup={n_cukup}")
batas = [h for h in harapan
         if next(ds.cell(row=r, column=7).value for r in range(5, 35)
                 if ds.cell(row=r, column=1).value == h["barang"]) == h["stok_usulan"]]
cek("Tepat 2 jebakan batas (stok = usulan, status Cukup)", len(batas) == 2 and all(h["status"] == "Cukup" for h in batas),
    str([(h["barang"], h["stok_usulan"]) for h in batas]))
cek("meta kode/tingkat/hadiah/skor", meta.get("kode_tantangan") == "U-05" and meta.get("tingkat") == "Sulit"
    and meta.get("hadiah_koin") == 10000 and meta.get("skor_minimum") == 70)
cek("meta sheets/slug", meta.get("sheets") == ["Instruksi", "Prediksi Stok"]
    and meta.get("slug") == "tantangan-sulit-u-05-office-quest")

# 0 rumus terisi di template
n_form = 0
for wsn in wb.sheetnames:
    for row in wb[wsn].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_form += 1
cek("0 rumus terisi di template", n_form == 0, f"ditemukan {n_form}")

print(f"\n{len(passes)} lolos, {len(fails)} gagal")
if fails:
    print("GAGAL:")
    for f in fails:
        print(" -", f)
    sys.exit(1)
