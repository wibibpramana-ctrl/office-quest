#!/usr/bin/env python3
"""Verifikasi independen S-08: baca .xlsx, hitung ulang dari file, bandingkan meta.json."""
import datetime
import json
import os
from collections import Counter

import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
wb = openpyxl.load_workbook(os.path.join(BASE, "tantangan-sedang-s-08-office-quest.xlsx"))
ok = []


def cek(nama, cond):
    ok.append(bool(cond))
    print(("LOLOS " if cond else "GAGAL ") + nama)


cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Jadwal Shift"])
ins = wb["Instruksi"]
cek("judul Instruksi", ins["A1"].value == "S-08 — Rekap Jam Shift yang Adil")
cek("subjudul Instruksi", ins["A2"].value == "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT")
info = {ins.cell(row=r, column=1).value: ins.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info", info == {
    "Kode tantangan": "S-08", "Tingkat": "Sedang", "Pemberi": "Bu Olla",
    "Jenis": "Absensi & HR", "Hadiah": "2.500 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 70", "Perkiraan": "Dua rekap dari satu tabel yang sama."})
teks = "\n".join(str(c.value) for row in ins.iter_rows() for c in row if c.value)
cek("contoh SUMIF sesuai sel", "=SUMIF($A$5:$A$124,$A128,$D$5:$D$124)" in teks)
cek("contoh SUMIFS sesuai sel", '=SUMIFS($D$5:$D$124,$A$5:$A$124,$A128,$C$5:$C$124,"Malam")' in teks)
import re
rumus_contoh = re.findall(r"=[A-Z]+\([^)]*\)", teks)
cek("contoh rumus tanpa petik keriting",
    len(rumus_contoh) == 2 and not any("“" in r or "”" in r for r in rumus_contoh))

ds = wb["Jadwal Shift"]
cek("header Jadwal Shift", [c.value for c in ds[4]] == ["Nama", "Tanggal", "Shift", "Jam"])
rows = [[ds.cell(row=r, column=c).value for c in range(1, 5)] for r in range(5, 125)]
cek("tepat 120 baris data", len(rows) == 120)
nama = [v[0] for v in rows]
cek("tepat 6 karyawan, nama unik", len(set(nama)) == 6)
cek("dikelompokkan per karyawan",
    [nama[i] for i in range(0, 120, 20)] == ["Dewi Lestari", "Andi Kurniawan", "Sari Handayani",
                                             "Budi Santosa", "Maya Putri", "Fajar Ramadhan"])
cek("tiap karyawan 20 baris", all(v == 20 for v in Counter(nama).values()))


def tgl(v):
    return v.date() if isinstance(v, datetime.datetime) else v


cek("semua Tanggal nilai tanggal asli",
    all(isinstance(v[1], (datetime.date, datetime.datetime)) for v in rows))
cek("semua Tanggal Nov 2026",
    all(tgl(v[1]).year == 2026 and tgl(v[1]).month == 11 for v in rows))
cek("semua Tanggal hari kerja", all(tgl(v[1]).weekday() < 5 for v in rows))
cek("tanggal menaik per karyawan",
    all([tgl(rows[i * 20 + k][1]) for k in range(20)] ==
        sorted(tgl(rows[i * 20 + k][1]) for k in range(20)) for i in range(6)))
cek("tanggal = 20 hari kerja 2-27 Nov",
    sorted(set(tgl(v[1]) for v in rows)) ==
    [datetime.date(2026, 11, d) for d in (2, 3, 4, 5, 6, 9, 10, 11, 12, 13, 16, 17, 18, 19, 20, 23, 24, 25, 26, 27)])
cek("Shift hanya Pagi/Malam", set(v[2] for v in rows) == {"Pagi", "Malam"})
cek("Jam angka 6-9 bulat/setengah",
    all(isinstance(v[3], (int, float)) and 6 <= v[3] <= 9 and (v[3] * 2) == int(v[3] * 2) for v in rows))
cek("format Jam 0.0", all(ds.cell(row=r, column=4).number_format == "0.0" for r in range(5, 125)))
cek("format Tanggal dd/mm/yyyy",
    all(ds.cell(row=r, column=2).number_format == "dd/mm/yyyy" for r in range(5, 125)))

cek("baris 125 kosong pemisah", all(ds.cell(row=125, column=c).value is None for c in range(1, 5)))
cek("heading Rekap", ds.cell(row=126, column=1).value == "Rekap — Jam Shift per Karyawan")
cek("header Rekap", ds.cell(row=127, column=1).value == "Nama"
    and ds.cell(row=127, column=3).value == "Total Jam"
    and ds.cell(row=127, column=4).value == "Total Jam Malam")
jawaban_ok = True
for r in range(128, 134):
    for col in (3, 4):
        c = ds.cell(row=r, column=col)
        if not (c.value is None and c.fill.fgColor.rgb == "00FFF3B0"):
            jawaban_ok = False
cek("12 sel jawaban Rekap kosong + kuning", jawaban_ok)
cek("label Rekap = 6 nama",
    [ds.cell(row=r, column=1).value for r in range(128, 134)] ==
    ["Dewi Lestari", "Andi Kurniawan", "Sari Handayani", "Budi Santosa", "Maya Putri", "Fajar Ramadhan"])

merge_cells = set()
for rng in ds.merged_cells.ranges:
    for rr in range(rng.min_row, rng.max_row + 1):
        for cc in range(rng.min_col, rng.max_col + 1):
            if (rr, cc) != (rng.min_row, rng.min_col):
                merge_cells.add((rr, cc))
sengaja_kosong = {(125, c) for c in range(1, 5)} | {(r, c) for r in range(128, 134) for c in (3, 4)}
lain = []
for row in ds.iter_rows():
    for c in row:
        if c.value is None and (c.row, c.column) not in merge_cells and (c.row, c.column) not in sengaja_kosong:
            lain.append((c.row, c.column))
cek("tidak ada sel kosong lain di Jadwal Shift", lain == [])

tot = {}
mlm = {}
for v in rows:
    tot[v[0]] = tot.get(v[0], 0) + v[3]
    if v[2] == "Malam":
        mlm[v[0]] = mlm.get(v[0], 0) + v[3]
for n in tot:
    mlm.setdefault(n, 0)
meta = json.load(open(os.path.join(BASE, "meta.json")))
cek("meta total_jam cocok", {e["nama"]: e["total_jam"] for e in meta["total_jam_harapan"]} == tot)
cek("meta total_jam_malam cocok", {e["nama"]: e["total_jam_malam"] for e in meta["total_jam_malam_harapan"]} == mlm)
cek("total jam semua berbeda", len(set(tot.values())) == 6)
cek("total jam malam semua berbeda", len(set(mlm.values())) == 6)
s = sorted(mlm.values(), reverse=True)
cek("jam malam terbanyak unggul >= 8", s[0] - s[1] >= 8)
cek("ada karyawan 0 jam malam", min(mlm.values()) == 0)
cek("meta kode/tingkat/hadiah/skor",
    (meta["kode_tantangan"], meta["tingkat"], meta["hadiah_koin"], meta["skor_minimum"]) == ("S-08", "Sedang", 2500, 70))
cek("meta sheets/slug",
    meta["sheets"] == ["Instruksi", "Jadwal Shift"] and meta["slug"] == "tantangan-sedang-s-08-office-quest")
val = json.load(open(os.path.join(BASE, ".src", "validate", "xlsx.json")))
cek("validasi: 0 rumus", val["formulas"] == 0 and all(p["formulas"] == 0 for p in val["per_sheet"]))

print()
print("TOTAL:", sum(ok), "/", len(ok), "lolos")
print("Total jam:", tot)
print("Total jam malam:", mlm)
print("Ukuran xlsx:", os.path.getsize(os.path.join(BASE, "tantangan-sedang-s-08-office-quest.xlsx")), "byte")
