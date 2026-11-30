#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-25 Office Quest.

Membaca .xlsx dari disk, menghitung ulang jawaban harapan dengan Fraction
(dari data transaksi di file, bukan dari generator), lalu membandingkan
dengan meta.json. Juga memeriksa struktur, sel kuning, contoh rumus,
dan syarat rancangan dari tugas.
"""
import json
import os
import re
from datetime import datetime, date
from fractions import Fraction
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-25-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

passed = []
failed = []


def cek(nama, ok, detail=""):
    (passed if ok else failed).append(nama)
    print(("OK   " if ok else "GAGAL") + " " + nama + ((" — " + str(detail)) if detail else ""))


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))
ws = wb["Instruksi"]
ds = wb["SHU Koperasi"]

# --- 1. Struktur ---
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "SHU Koperasi"], wb.sheetnames)
cek("judul Instruksi", ws["A1"].value == "U-25 — Laporan Akhir Tahun Koperasi Simpan Pinjam", ws["A1"].value)
cek("subjudul Instruksi", ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT", ws["A2"].value)
cek("tanpa kata Contoh di subjudul", "Contoh" not in (ws["A2"].value or ""))
info = {}
for r in range(4, 11):
    info[ws.cell(row=r, column=1).value] = ws.cell(row=r, column=3).value
cek("info Kode", info.get("Kode tantangan") == "U-25", info.get("Kode tantangan"))
cek("info Tingkat", info.get("Tingkat") == "Sulit", info.get("Tingkat"))
cek("info Pemberi", info.get("Pemberi") == "Bu Olla", info.get("Pemberi"))
cek("info Jenis", info.get("Jenis") == "Rekap & Laporan — studi kasus koperasi", info.get("Jenis"))
cek("info Hadiah", info.get("Hadiah") == "10.000 koin + EKS-11 Sepatu Oxford Eksklusif Cokelat Tua  (tanpa XP — XP hanya dari tugas harian)", info.get("Hadiah"))
cek("info Syarat lulus", info.get("Syarat lulus") == "Skor ≥ 80", info.get("Syarat lulus"))
cek("info Perkiraan", info.get("Perkiraan") == "Penutup tingkat Sulit; total pembagian harus pas, tidak boleh selisih pembulatan yang hilang.", info.get("Perkiraan"))

# --- 2. Contoh rumus di Instruksi: ada persis + petik lurus ---
teks_instruksi = "\n".join(
    str(c.value) for row in ws.iter_rows() for c in row if isinstance(c.value, str)
)
contoh_rumus = [
    '=SUMIFS($E$5:$E$152,$C$5:$C$152,$A156,$D$5:$D$152,"Simpanan")',
    '=SUMIFS($E$5:$E$152,$C$5:$C$152,$A156,$D$5:$D$152,"Pinjaman")',
    "=C156/SUM($C$156:$C$185)*($J$4*$J$5)",
    "=D156/SUM($D$156:$D$185)*($J$4*$J$6)",
    "=E156+F156",
    "=SUM(C156:C185)",
    "=G192-$J$4",
]
for rum in contoh_rumus:
    cek(f"contoh rumus ada: {rum}", rum in teks_instruksi)
cek("contoh rumus tanpa petik keriting",
    all("“" not in rum and "”" not in rum for rum in contoh_rumus))
# petik keriting hanya boleh di prosa, bukan di dalam contoh rumus
cek("tidak ada petik keriting di dalam contoh rumus",
    not re.search(r"=[^ \n]*[“”]", teks_instruksi))

# --- 3. Tabel transaksi ---
cek("header Transaksi", [ds.cell(row=4, column=c).value for c in range(1, 6)]
    == ["No", "Tanggal", "Anggota", "Jenis Transaksi", "Jumlah (Rp)"])
tgl = [ds.cell(row=r, column=2).value for r in range(5, 153)]
ang = [ds.cell(row=r, column=3).value for r in range(5, 153)]
jenis = [ds.cell(row=r, column=4).value for r in range(5, 153)]
jml = [ds.cell(row=r, column=5).value for r in range(5, 153)]
cek("tepat 148 baris transaksi", len(tgl) == 148, len(tgl))
cek("No 1..148 berurutan", [ds.cell(row=r, column=1).value for r in range(5, 153)] == list(range(1, 149)))
cek("tanggal nilai date 2026", all(isinstance(t, (datetime, date)) and t.year == 2026 for t in tgl))
cek("jenis hanya Simpanan/Pinjaman", set(jenis) <= {"Simpanan", "Pinjaman"}, set(jenis))
cek("jumlah kelipatan 1jt dan >= 1jt", all(isinstance(v, int) and v % 1_000_000 == 0 and v >= 1_000_000 for v in jml))
cek("30 anggota unik di transaksi", len(set(ang)) == 30, len(set(ang)))

# --- 4. Tabel acuan Aturan SHU ---
cek("acuan SHU dibagikan", ds["J4"].value == 300_000_000, ds["J4"].value)
cek("acuan Jasa Modal 40%", ds["J5"].value == 0.4, ds["J5"].value)
cek("acuan Jasa Pinjaman 60%", ds["J6"].value == 0.6, ds["J6"].value)
cek("acuan label", ds["I4"].value == "SHU yang Dibagikan (Rp)" and ds["I5"].value == "Jasa Modal" and ds["I6"].value == "Jasa Pinjaman")

# --- 5. Hitung independen dari data file ---
tot_s = {}
tot_p = {}
for a, j, v in zip(ang, jenis, jml):
    if j == "Simpanan":
        tot_s[a] = tot_s.get(a, 0) + v
    else:
        tot_p[a] = tot_p.get(a, 0) + v
for a in tot_s:
    tot_p.setdefault(a, 0)
for a in tot_p:
    tot_s.setdefault(a, 0)
TS = sum(tot_s.values())
TP = sum(tot_p.values())
SHU = ds["J4"].value
pool_m = Fraction(SHU) * Fraction(40, 100)
pool_p = Fraction(SHU) * Fraction(60, 100)
cek("total simpanan 1.200.000.000", TS == 1_200_000_000, TS)
cek("total pinjaman 1.800.000.000", TP == 1_800_000_000, TP)

harapan = []
for a in sorted(tot_s):
    jm = Fraction(tot_s[a], TS) * pool_m
    jp = Fraction(tot_p[a], TP) * pool_p
    harapan.append({"anggota": a, "total_simpanan": tot_s[a], "total_pinjaman": tot_p[a],
                    "jasa_modal": int(jm), "jasa_pinjaman": int(jp), "total_shu": int(jm + jp)})
    cek(f"jasa bulat: {a}", jm.denominator == 1 and jp.denominator == 1, (jm, jp))
cek("anggota_harapan == hitungan independen",
    meta["anggota_harapan"] == harapan)
cek("total jasa modal = 120.000.000", sum(h["jasa_modal"] for h in harapan) == 120_000_000)
cek("total jasa pinjaman = 180.000.000", sum(h["jasa_pinjaman"] for h in harapan) == 180_000_000)
cek("total SHU = SHU dibagikan (selisih 0)",
    sum(h["total_shu"] for h in harapan) == SHU, sum(h["total_shu"] for h in harapan))
cek("meta shu_dibagikan", meta["shu_dibagikan"] == 300_000_000)
cek("meta total_simpanan", meta["total_simpanan"] == 1_200_000_000)
cek("meta total_pinjaman", meta["total_pinjaman"] == 1_800_000_000)
cek("meta total_jasa_modal", meta["total_jasa_modal"] == 120_000_000)
cek("meta total_jasa_pinjaman", meta["total_jasa_pinjaman"] == 180_000_000)
cek("meta total_shu", meta["total_shu"] == 300_000_000)
cek("meta selisih 0", meta["selisih"] == 0)
cek("meta penerima terbesar", meta["penerima_shu_terbesar"] == "Agus Setiawan", meta["penerima_shu_terbesar"])
cek("meta jumlah_transaksi 148", meta["jumlah_transaksi"] == 148)
cek("meta kode/tingkat/hadiah/skor",
    (meta["kode_tantangan"], meta["tingkat"], meta["hadiah_koin"], meta["skor_minimum"])
    == ("U-25", "Sulit", 10000, 80))
cek("meta item eksklusif", meta["hadiah_item_eksklusif"] == "EKS-11 Sepatu Oxford Eksklusif Cokelat Tua")
cek("meta sheets", meta["sheets"] == ["Instruksi", "SHU Koperasi"])
cek("meta slug", meta["slug"] == "tantangan-sulit-u-25-office-quest")

# --- 6. Syarat rancangan ---
cek("minimal 1 anggota pinjaman 0", sum(1 for h in harapan if h["total_pinjaman"] == 0) == 1)
cek("semua anggota simpanan > 0", all(h["total_simpanan"] > 0 for h in harapan))
cek("penerima SHU terbesar tunggal",
    [h["total_shu"] for h in harapan].count(max(h["total_shu"] for h in harapan)) == 1)
cek("ada anggota P>S", any(h["total_pinjaman"] > h["total_simpanan"] for h in harapan))
cek("ada anggota S>P", any(h["total_simpanan"] > h["total_pinjaman"] for h in harapan))

# --- 7. Blok SHU per Anggota + Rekap: sel kuning kosong ---
cek("header blok SHU", [ds.cell(row=155, column=c).value for c in (1, 3, 4, 5, 6, 7)]
    == ["Anggota", "Total Simpanan (Rp)", "Total Pinjaman (Rp)", "Jasa Modal (Rp)", "Jasa Pinjaman (Rp)", "Total SHU (Rp)"])
cek("nama blok urut abjad", [ds.cell(row=r, column=1).value for r in range(156, 186)]
    == sorted(a for a in tot_s))
yellow_blok = [(r, c) for r in range(156, 186) for c in range(3, 8)
               if ds.cell(row=r, column=c).fill.fgColor.rgb == "00FFF3B0"]
cek("150 sel kuning blok SHU", len(yellow_blok) == 150, len(yellow_blok))
cek("sel kuning blok kosong", all(ds.cell(row=r, column=c).value is None for r, c in yellow_blok))
rekap_labels = [ds.cell(row=r, column=1).value for r in range(188, 194)]
cek("label Rekap", rekap_labels == [
    "Total Simpanan (Rp)", "Total Pinjaman (Rp)", "Total Jasa Modal (Rp)",
    "Total Jasa Pinjaman (Rp)", "Total SHU per Anggota (Rp)",
    "Selisih (Total SHU − SHU Dibagikan) (Rp)"], rekap_labels)
yellow_rekap = [(r, 7) for r in range(188, 194)
                if ds.cell(row=r, column=7).fill.fgColor.rgb == "00FFF3B0"]
cek("6 sel kuning Rekap", len(yellow_rekap) == 6, len(yellow_rekap))
cek("sel kuning Rekap kosong", all(ds.cell(row=r, column=7).value is None for r, _ in yellow_rekap))
cek("format uang sel jawaban", all(
    ds.cell(row=r, column=c).number_format == "#,##0"
    for r, c in yellow_blok + yellow_rekap))

# tidak ada sel kosong lain di luar yang disengaja:
# - baris pemisah 153 & 186, - kolom H spacer, - sel pengikut merge (judul/subjudul/label),
# - kolom I:J di bawah tabel acuan (baris 7+), - kolom F:G di baris 5-152 (lebar blok),
#   kecuali baris 5-152 kolom F/G memang kosong karena tabel transaksi hanya A-E.
merged = set()
for mr in ds.merged_cells.ranges:
    for rr in range(mr.min_row, mr.max_row + 1):
        for cc in range(mr.min_col, mr.max_col + 1):
            if (rr, cc) != (mr.min_row, mr.min_col):
                merged.add((rr, cc))
kosong_lain = []
for row in ds.iter_rows():
    for c in row:
        if c.value is None and (c.row, c.column) not in merged:
            if c.fill.fgColor.rgb == "00FFF3B0":  # sel jawaban kuning memang sengaja kosong
                continue
            if c.row in (153, 186):
                continue
            if c.column == 8:  # spacer H
                continue
            if c.column in (9, 10) and c.row >= 7:  # di bawah tabel acuan
                continue
            if c.column in (6, 7) and 5 <= c.row <= 152:  # tabel transaksi hanya A-E
                continue
            if c.row == 4 and c.column in (6, 7):  # header tabel hanya A-E
                continue
            kosong_lain.append((c.row, c.column))
cek("tidak ada sel kosong lain", not kosong_lain, kosong_lain[:10])

# --- 8. Template 0 rumus ---
n_formula = 0
for wsn in wb.sheetnames:
    for row in wb[wsn].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_formula += 1
cek("0 rumus terisi di template", n_formula == 0, n_formula)

print()
print(f"HASIL: {len(passed)} lolos, {len(failed)} gagal")
if failed:
    print("GAGAL:", failed)
    raise SystemExit(1)
