#!/usr/bin/env python3
"""Verifikasi independen S-23: hitung ulang dari file .xlsx, bandingkan dengan meta.json.
Bukan salinan generator: semua angka dihitung dari sel file yang dibaca ulang."""
import json
import os
from collections import Counter
from datetime import date, datetime
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sedang-s-23-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

ok = []
fail = []

def cek(nama, kondisi, detail=""):
    (ok if kondisi else fail).append(nama)
    print(("LOLOS " if kondisi else "GAGAL ") + nama + ((" — " + str(detail)) if detail else ""))

wb = load_workbook(XLSX)
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Penjualan Outlet"], wb.sheetnames)

ins = wb["Instruksi"]
cek("judul Instruksi", ins["A1"].value == "S-23 — Penjualan Franchise Minuman per Outlet", ins["A1"].value)
cek("subjudul Instruksi", ins["A2"].value == "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT", ins["A2"].value)
cek("subjudul tanpa kata Contoh", "Contoh" not in (ins["A2"].value or ""))
info = {ins.cell(row=r, column=1).value: ins.cell(row=r, column=3).value for r in range(4, 11)}
cek("info Kode", info.get("Kode tantangan") == "S-23", info.get("Kode tantangan"))
cek("info Tingkat", info.get("Tingkat") == "Sedang")
cek("info Pemberi", info.get("Pemberi") == "Rina")
cek("info Jenis", info.get("Jenis") == "Rekap & Laporan")
cek("info Hadiah", info.get("Hadiah") == "2.500 koin  (tanpa XP — XP hanya dari tugas harian)", info.get("Hadiah"))
cek("info Syarat lulus", info.get("Syarat lulus") == "Skor ≥ 70", info.get("Syarat lulus"))
cek("info Perkiraan", info.get("Perkiraan") == "Satu tabel ringkasan yang langsung dipakai untuk keputusan bisnis.")
teks_ins = " ".join(str(c.value) for row in ins.iter_rows() for c in row if c.value)
cek("Instruksi sebut SUMIF", "SUMIF" in teks_ins)
cek("Instruksi sebut royalti 4%", "4%" in teks_ins)
cek("Instruksi sebut laba bisa negatif", "negatif" in teks_ins.lower())
cek("Instruksi sebut terendah = laba paling kecil", "paling kecil" in teks_ins)
# contoh rumus memakai petik lurus (bukan keriting) — periksa hanya string rumusnya
cek("contoh SUMIF petik lurus", '=SUMIF($B$5:$B$64;"Outlet Gajah Mada";$C$5:$C$64)' in teks_ins)
cek("contoh royalti =B68*4%", "=B68*4%" in teks_ins)
cek("contoh laba =B68-C68-D68", "=B68-C68-D68" in teks_ins)
cek("tidak ada petik keriting di dalam contoh rumus",
    '=SUMIF($B$5:$B$64;\u201cOutlet Gajah Mada\u201d;$C$5:$C$64)' not in teks_ins)

ds = wb["Penjualan Outlet"]
cek("header tabel penjualan", [ds.cell(row=4, column=c).value for c in range(1, 4)] == ["Tanggal", "Outlet", "Penjualan (Rp)"])

def tgl(v):
    return v.date() if isinstance(v, datetime) else v

rows = [[ds.cell(row=r, column=c).value for c in range(1, 4)] for r in range(5, 65)]
cek("tepat 60 baris data", len(rows) == 60, len(rows))
cek("semua Tanggal nilai tanggal asli Nov 2026",
    all(isinstance(v[0], (date, datetime)) and str(tgl(v[0]))[:7] == "2026-11" for v in rows))
cek("tanggal hanya hari kerja 2-13 Nov 2026",
    sorted({tgl(v[0]) for v in rows}) == [date(2026, 11, d) for d in (2, 3, 4, 5, 6, 9, 10, 11, 12, 13)])
cek("Outlet hanya 6 nilai", set(v[1] for v in rows) == {
    "Outlet Gajah Mada", "Outlet Kuningan", "Outlet Senayan",
    "Outlet Sudirman", "Outlet Tebet", "Outlet Thamrin"})
cek("tiap outlet tepat 10 baris", Counter(v[1] for v in rows) == Counter({
    "Outlet Gajah Mada": 10, "Outlet Kuningan": 10, "Outlet Senayan": 10,
    "Outlet Sudirman": 10, "Outlet Tebet": 10, "Outlet Thamrin": 10}))
cek("Penjualan kelipatan 10.000, 500rb-3jt",
    all(isinstance(v[2], int) and 500000 <= v[2] <= 3000000 and v[2] % 10000 == 0 for v in rows))
cek("baris urut kronologis (tanggal menaik)",
    [tgl(v[0]) for v in rows] == sorted(tgl(v[0]) for v in rows))

cek("baris pemisah 65 kosong", all(ds.cell(row=65, column=c).value is None for c in range(1, 6)))
cek("heading Rekap baris 66", ds.cell(row=66, column=1).value == "Ringkasan — Laba per Outlet", ds.cell(row=66, column=1).value)
cek("header Rekap baris 67", [ds.cell(row=67, column=c).value for c in range(1, 6)] ==
    ["Outlet", "Penjualan Kotor (Rp)", "Royalti 4% (Rp)", "Sewa (Rp)", "Laba Bersih (Rp)"])
cek("Rekap tepat 6 baris, urut abjad",
    [ds.cell(row=r, column=1).value for r in range(68, 74)] == sorted({v[1] for v in rows}))
sewa_file = {ds.cell(row=r, column=1).value: ds.cell(row=r, column=4).value for r in range(68, 74)}
cek("Sewa terisi, kelipatan 100rb, 2jt-5jt, semua beda",
    all(isinstance(s, int) and 2000000 <= s <= 5000000 and s % 100000 == 0 for s in sewa_file.values())
    and len(set(sewa_file.values())) == 6, sewa_file)
for col, nama in ((2, "Penjualan Kotor"), (3, "Royalti"), (5, "Laba Bersih")):
    cek(f"kolom {nama} kuning+kosong",
        all(ds.cell(row=r, column=col).value is None
            and ds.cell(row=r, column=col).fill.fgColor.rgb == "00FFF3B0" for r in range(68, 74)))
cek("baris pemisah 74 kosong", all(ds.cell(row=74, column=c).value is None for c in range(1, 6)))
cek("label Tertinggi baris 75", ds.cell(row=75, column=1).value == "Outlet Laba Tertinggi")
cek("label Terendah baris 76", ds.cell(row=76, column=1).value == "Outlet Laba Terendah")
cek("sel jawaban Tertinggi kuning+kosong",
    ds.cell(row=75, column=4).value is None and ds.cell(row=75, column=4).fill.fgColor.rgb == "00FFF3B0")
cek("sel jawaban Terendah kuning+kosong",
    ds.cell(row=76, column=4).value is None and ds.cell(row=76, column=4).fill.fgColor.rgb == "00FFF3B0")

# tidak ada sel kosong lain di dalam area yang dipakai (merge diperhitungkan;
# D5:E64 sengaja kosong: tabel data hanya 3 kolom, Ringkasan 5 kolom — di luar area tabel)
merged = set()
for mr in ds.merged_cells.ranges:
    for rr in range(mr.min_row, mr.max_row + 1):
        for cc in range(mr.min_col, mr.max_col + 1):
            merged.add((rr, cc))
area_kosong_boleh = {(r, c) for r in (65, 74) for c in range(1, 6)}
area_kosong_boleh |= {(r, c) for r in range(4, 65) for c in (4, 5)}  # di samping tabel data (termasuk baris header 4)
area_kosong_boleh |= {(r, c) for r in range(68, 74) for c in (2, 3, 5)}  # sel jawaban kuning
area_kosong_boleh |= {(75, 4), (76, 4)}  # sel jawaban teks
area_kosong_boleh |= merged
kosong_lain = []
for r in range(1, 77):
    for c in range(1, 6):
        if ds.cell(row=r, column=c).value is None and (r, c) not in area_kosong_boleh:
            kosong_lain.append((r, c))
cek("tidak ada sel kosong lain", not kosong_lain, kosong_lain)

# hitung jawaban harapan independen dari file
kotor = {}
for _, outlet, jumlah in rows:
    kotor[outlet] = kotor.get(outlet, 0) + jumlah
hitung = []
for outlet in sorted(kotor):
    royalti = kotor[outlet] * 4 // 100
    laba = kotor[outlet] - royalti - sewa_file[outlet]
    hitung.append({"outlet": outlet, "penjualan_kotor": kotor[outlet],
                   "royalti": royalti, "sewa": sewa_file[outlet], "laba_bersih": laba})
meta = json.load(open(META, encoding="utf-8"))
cek("meta ringkasan_harapan sama persis", meta.get("ringkasan_harapan") == hitung)
cek("semua Laba Bersih berbeda", len({e["laba_bersih"] for e in hitung}) == 6)
cek("ada tepat 1 Laba Bersih negatif", sum(1 for e in hitung if e["laba_bersih"] < 0) == 1,
    [e["outlet"] for e in hitung if e["laba_bersih"] < 0])
cek("outlet rugi = Tebet", [e["outlet"] for e in hitung if e["laba_bersih"] < 0] == ["Outlet Tebet"])
cek("meta tertinggi benar", meta.get("outlet_laba_tertinggi") == "Outlet Sudirman", meta.get("outlet_laba_tertinggi"))
cek("meta terendah benar", meta.get("outlet_laba_terendah") == "Outlet Tebet", meta.get("outlet_laba_terendah"))
cek("meta kode/tingkat/hadiah/skor",
    (meta.get("kode_tantangan"), meta.get("tingkat"), meta.get("hadiah_koin"), meta.get("skor_minimum"))
    == ("S-23", "Sedang", 2500, 70))
cek("meta sheets/slug", meta.get("sheets") == ["Instruksi", "Penjualan Outlet"]
    and meta.get("slug") == "tantangan-sedang-s-23-office-quest")
cek("0 rumus terisi",
    not any(isinstance(c.value, str) and c.value.startswith("=") for ws2 in wb.worksheets for row in ws2.iter_rows() for c in row))
cek("0 grafik", not any(getattr(ws2, "_charts", None) for ws2 in wb.worksheets))

print()
print(f"HASIL: {len(ok)}/{len(ok) + len(fail)} lolos")
if fail:
    print("GAGAL:", fail)
