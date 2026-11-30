#!/usr/bin/env python3
"""Verifikasi independen U-13: baca .xlsx + meta.json dari disk, hitung ulang
dari file (BUKAN dari generator), bandingkan dengan meta.json.

Jalankan: python3 .src/verifikasi-independen.py
Keluar 0 bila semua cek lolos.
"""
import json
import os
import re
import sys
from collections import Counter, defaultdict
from datetime import date

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-13-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")
ACUAN = date(2026, 11, 30)
BUCKETS = ["Lancar", "1–30 hari", "31–60 hari", "61–90 hari", ">90 hari"]
YELLOW = "00FFF3B0"

checks = []


def cek(nama, ok, detail=""):
    checks.append((nama, bool(ok), detail))
    print(("LOLOS " if ok else "GAGAL ") + nama + (f" — {detail}" if detail else ""))


def bucket_of(umur):
    if umur <= 0:
        return "Lancar"
    if umur <= 30:
        return "1–30 hari"
    if umur <= 60:
        return "31–60 hari"
    if umur <= 90:
        return "61–90 hari"
    return ">90 hari"


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

# --- 1. Struktur ---
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Umur Piutang"], str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-13 — Analisis Umur Piutang Perusahaan Dagang", repr(ws["A1"].value))
cek("subjudul Status: DRAFT, tanpa kata Contoh",
    ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
    and "Contoh" not in ws["A2"].value, repr(ws["A2"].value))
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info persis", info == {
    "Kode tantangan": "U-13", "Tingkat": "Sulit", "Pemberi": "Rina",
    "Jenis": "Keuangan & Anggaran — studi kasus piutang",
    "Hadiah": "10.000 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 80",
    "Perkiraan": "Aging schedule adalah laporan standar yang diminta bank saat pengajuan kredit.",
}, str(info))
cek("meta kode/tingkat/hadiah/skor/sheets/slug",
    meta["kode_tantangan"] == "U-13" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 80
    and meta["sheets"] == ["Instruksi", "Umur Piutang"]
    and meta["slug"] == "tantangan-sulit-u-13-office-quest",
    f"{meta['kode_tantangan']}/{meta['tingkat']}/{meta['hadiah_koin']}/{meta['skor_minimum']}")

# --- 2. Contoh rumus di Instruksi: petik lurus di dalam rumus ---
teks_instruksi = "\n".join(str(ws.cell(row=r, column=1).value or "")
                            for r in range(1, ws.max_row + 1))
rumus_contoh = ["=$G$3-D5",
                '=IF(F5<=0,"Lancar",IF(F5<=30,"1–30 hari",IF(F5<=60,"31–60 hari",IF(F5<=90,"61–90 hari",">90 hari"))))',
                "=SUMIF($G$5:$G$64,$A67,$E$5:$E$64)", "=SUM(E5:E64)"]
for rc in rumus_contoh:
    cek(f"contoh rumus ada persis: {rc[:40]}...", rc in teks_instruksi)
    cek(f"  petik lurus (tanpa petik keriting) di: {rc[:40]}...",
        "“" not in rc and "”" not in rc)
cek("Instruksi menyebut keempat jebakan batas",
    all(s in teks_instruksi for s in ["TEPAT 0", "TEPAT 30", "TEPAT 60", "TEPAT 90"]))
cek("Instruksi menyebut sel tanggal acuan G3", "sel G3" in teks_instruksi)

# --- 3. Sheet Umur Piutang: header + data ---
ds = wb["Umur Piutang"]
cek("header Umur Piutang persis",
    [ds.cell(row=4, column=c).value for c in range(1, 8)] ==
    ["No. Faktur", "Pelanggan", "Tanggal Faktur", "Tanggal Jatuh Tempo",
     "Jumlah Piutang (Rp)", "Umur (hari)", "Bucket"])
cek("sel tanggal acuan G3 = 30 Nov 2026",
    ds["G3"].value is not None and ds["G3"].value.date() == ACUAN
    and ds["F3"].value == "Tanggal Acuan:", f"{ds['F3'].value!r} {ds['G3'].value!r}")

faktur = []
for r in range(5, 65):
    no = ds.cell(row=r, column=1).value
    pel = ds.cell(row=r, column=2).value
    tf = ds.cell(row=r, column=3).value
    jt = ds.cell(row=r, column=4).value
    jml = ds.cell(row=r, column=5).value
    faktur.append((no, pel, tf, jt, jml))
cek("tepat 60 baris faktur", len(faktur) == 60)
cek("No. Faktur unik INV-001..INV-060",
    [f[0] for f in faktur] == [f"INV-{i:03d}" for i in range(1, 61)])
cust = Counter(f[1] for f in faktur)
cek("tepat 40 pelanggan unik (20 x 2 faktur, 20 x 1 faktur)",
    len(cust) == 40 and sorted(cust.values()) == [1] * 20 + [2] * 20,
    f"{len(cust)} pelanggan")
cek("semua tanggal nilai tanggal asli",
    all(hasattr(f[2], "date") and hasattr(f[3], "date") for f in faktur))
cek("Tanggal Jatuh Tempo selalu sesudah Tanggal Faktur",
    all(f[3].date() > f[2].date() for f in faktur))
cek("jatuh tempo = faktur + 14..120 hari",
    all(14 <= (f[3].date() - f[2].date()).days <= 120 for f in faktur))
cek("Jumlah Piutang kelipatan 10.000 dalam 1.000.000–25.000.000",
    all(isinstance(f[4], int) and f[4] % 10000 == 0 and 1000000 <= f[4] <= 25000000
        for f in faktur))

# --- 4. Sel jawaban kuning + kosong ---
def kuning_kosong(cell):
    return cell.value is None and cell.fill.fgColor.rgb == YELLOW


bad = []
for r in range(5, 65):
    for c in (6, 7):
        if not kuning_kosong(ds.cell(row=r, column=c)):
            bad.append((r, c))
cek("120 sel Umur+Bucket kosong dan kuning", not bad, str(bad[:5]))
bad = []
for r in range(67, 73):  # 67-71 bucket + 72 total
    if not kuning_kosong(ds.cell(row=r, column=6)):
        bad.append((r, 6))
cek("5 sel total per bucket + 1 sel Total Piutang kosong dan kuning", not bad, str(bad))
cek("label rekap bucket persis",
    [ds.cell(row=r, column=1).value for r in range(67, 72)] == BUCKETS)
cek("label Total Piutang", ds.cell(row=72, column=1).value == "Total Piutang")
bad = []
for r in range(76, 81):
    for c in (2, 5):
        if not kuning_kosong(ds.cell(row=r, column=c)):
            bad.append((r, c))
cek("10 sel top-5 (nama + jumlah) kosong dan kuning", not bad, str(bad))
cek("peringkat top-5 terisi 1..5",
    [ds.cell(row=r, column=1).value for r in range(76, 81)] == [1, 2, 3, 4, 5])
# Tidak ada sel kosong lain di luar: baris pemisah (65, 73), pasangan merge,
# dan sel jawaban kuning yang memang kosong.
kosong_lain = []
for row in ds.iter_rows():
    for c in row:
        if c.value is None:
            if c.row in (65, 73):
                continue
            if c.fill.fgColor.rgb == YELLOW:
                continue
            # pasangan merge: sel kanan dari merge yang nilainya di sel kiri
            merged = False
            for rng in ds.merged_cells.ranges:
                if c.coordinate in rng and (c.row, c.column) != (rng.min_row, rng.min_col):
                    merged = True
            if merged:
                continue
            kosong_lain.append(c.coordinate)
cek("tidak ada sel kosong lain di Umur Piutang", not kosong_lain, str(kosong_lain[:10]))

# --- 5. Hitungan independen dari file vs meta.json ---
harapan = []
for no, pel, tf, jt, jml in faktur:
    umur = (ACUAN - jt.date()).days
    harapan.append({"no_faktur": no, "pelanggan": pel,
                    "tanggal_faktur": tf.date().isoformat(),
                    "tanggal_jatuh_tempo": jt.date().isoformat(),
                    "jumlah_piutang": jml, "umur": umur, "bucket": bucket_of(umur)})
cek("faktur_harapan == hitungan independen dari file",
    meta["faktur_harapan"] == harapan)
bc = Counter(h["bucket"] for h in harapan)
cek("distribusi bucket 12/14/12/10/12 (tiap bucket >= 8)",
    dict(bc) == {"Lancar": 12, "1–30 hari": 14, "31–60 hari": 12,
                 "61–90 hari": 10, ">90 hari": 12}, str(dict(bc)))
for trap_umur, b in [(0, "Lancar"), (30, "1–30 hari"), (60, "31–60 hari"), (90, "61–90 hari")]:
    n = sum(1 for h in harapan if h["umur"] == trap_umur)
    cek(f"jebakan umur tepat {trap_umur} -> {b}: tepat 1 faktur", n == 1, f"ada {n}")
    h = next(h for h in harapan if h["umur"] == trap_umur)
    cek(f"  bucket jebakan {trap_umur} benar di meta", h["bucket"] == b,
        f"{h['no_faktur']} {h['pelanggan']}")
tot_bucket = [{"bucket": b,
               "total": sum(h["jumlah_piutang"] for h in harapan if h["bucket"] == b)}
              for b in BUCKETS]
cek("total_per_bucket == hitungan independen", meta["total_per_bucket"] == tot_bucket,
    str(tot_bucket))
cek("total_piutang == hitungan independen",
    meta["total_piutang"] == sum(h["jumlah_piutang"] for h in harapan),
    str(meta["total_piutang"]))
tunggak = defaultdict(int)
for h in harapan:
    if h["umur"] > 0:
        tunggak[h["pelanggan"]] += h["jumlah_piutang"]
top = sorted(tunggak.items(), key=lambda kv: -kv[1])
top5 = [{"pelanggan": n, "total_tunggakan": t} for n, t in top[:5]]
cek("pelanggan_tunggakan_terbesar == hitungan independen",
    meta["pelanggan_tunggakan_terbesar"] == top5, str(top5))
cek("peringkat 1 unggul >= 5.000.000 dari peringkat 2",
    top[0][1] - top[1][1] >= 5000000, f"{top[0][1]-top[1][1]:,}")
cek("peringkat 5 unggul >= 1.000.000 dari peringkat 6",
    top[4][1] - top[5][1] >= 1000000, f"{top[4][1]-top[5][1]:,}")

# --- 6. Template tanpa rumus ---
n_form = 0
for wsn in wb.sheetnames:
    for row in wb[wsn].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_form += 1
cek("0 rumus terisi di template", n_form == 0, f"ada {n_form}")

gagal = [n for n, ok, _ in checks if not ok]
print(f"\n{len(checks) - len(gagal)}/{len(checks)} cek lolos")
if gagal:
    print("GAGAL:", gagal)
    sys.exit(1)
print("SEMUA LOLOS")
