#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-18 Office Quest (xlsx).

Baca .xlsx dari disk, hitung ulang jawaban harapan dari data file
(dengan Fraction, bukan salinan generator), bandingkan dengan meta.json.
Juga periksa struktur: sheet, header, sel kuning kosong, 0 rumus, 0 grafik,
contoh rumus di Instruksi memakai petik lurus.
Keluar 0 bila semua cek lolos, 1 bila ada yang gagal.
"""
import json
import os
import re
import sys
from collections import Counter
from fractions import Fraction

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-18-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

GAGAL = []
LOLOS = []


def cek(nama, kondisi, detail=""):
    if kondisi:
        LOLOS.append(nama)
    else:
        GAGAL.append(f"{nama} {detail}")


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

# ---------- 1. Struktur ----------
cek("tepat 3 sheet", wb.sheetnames == ["Instruksi", "Data Penjualan", "Dashboard"], str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-18 — Dashboard Penjualan Regional", str(ws["A1"].value))
cek("subjudul Instruksi", ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT", str(ws["A2"].value))
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek("info Kode", info.get("Kode tantangan") == "U-18", str(info))
cek("info Tingkat", info.get("Tingkat") == "Sulit")
cek("info Pemberi", info.get("Pemberi") == "Rina")
cek("info Jenis", info.get("Jenis") == "Dashboard — studi kasus distribusi regional")
cek("info Hadiah", info.get("Hadiah") == "10.000 koin + EKS-10 Lencana Analis Data  (tanpa XP — XP hanya dari tugas harian)", str(info.get("Hadiah")))
cek("info Syarat lulus", info.get("Syarat lulus") == "Skor ≥ 80, termasuk grafik yang benar datanya")
cek("info Perkiraan", info.get("Perkiraan") == "Dashboard kedua di katalog, jauh lebih besar dari U-07.")
cek("meta kode/tingkat/hadiah/skor",
    meta["kode_tantangan"] == "U-18" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 80
    and meta["hadiah_item_eksklusif"] == "EKS-10 Lencana Analis Data"
    and meta["memerlukan_grafik"] is True
    and meta["sheets"] == ["Instruksi", "Data Penjualan", "Dashboard"]
    and meta["slug"] == "tantangan-sulit-u-18-office-quest")

# ---------- 2. Contoh rumus di Instruksi (petik lurus) ----------
teks_instruksi = "\n".join(
    str(ws.cell(row=r, column=1).value or "")
    for r in range(1, ws.max_row + 1)
)
contoh = [
    "=SUMIF('Data Penjualan'!C5:C292,\"Jakarta\",'Data Penjualan'!F5:F292)",
    "=SUMIF($H$6:$H$17,\"Jakarta\",$J$6:$J$17)*6",
    "=B6/C6",
    "=IF(D6>=1,\"Di atas target\",\"Di bawah target\")",
    "=SUMIFS('Data Penjualan'!$F$5:$F$292,'Data Penjualan'!$B$5:$B$292,$A13,'Data Penjualan'!$C$5:$C$292,\"Jakarta\")",
    "=SUM(B13:E13)",
    "=SUMIF('Data Penjualan'!D5:D292,A22,'Data Penjualan'!F5:F292)",
    "=C22/(VLOOKUP(A22,$I$6:$J$17,2,FALSE)*6)",
    "=RANK(D22,$D$22:$D$33,0)",
]
for cth in contoh:
    cek(f"contoh rumus ada: {cth[:40]}...", cth in teks_instruksi)
# Petik keriting tidak boleh muncul DI DALAM rumus contoh (di prosa boleh).
for m in re.finditer(r"=[A-Z]+\([^)\n]*\)", teks_instruksi):
    rumus = m.group(0)
    cek(f"petik lurus dalam rumus: {rumus[:50]}",
        "“" not in rumus and "”" not in rumus, rumus)

# ---------- 3. Data Penjualan ----------
ds = wb["Data Penjualan"]
cek("header Data Penjualan",
    [ds.cell(row=4, column=c).value for c in range(1, 7)]
    == ["No", "Bulan", "Wilayah", "Sales", "Produk", "Penjualan (Rp)"])
rows = [(ds.cell(row=r, column=1).value, ds.cell(row=r, column=2).value,
         ds.cell(row=r, column=3).value, ds.cell(row=r, column=4).value,
         ds.cell(row=r, column=5).value, ds.cell(row=r, column=6).value)
        for r in range(5, 293)]
cek("tepat 288 baris data", len(rows) == 288, str(len(rows)))
cek("No berurutan 1-288", [r[0] for r in rows] == list(range(1, 289)))
cek("tiap kombinasi sales×bulan×produk tepat 1",
    len(set((r[1], r[2], r[3], r[4]) for r in rows)) == 288)
WILAYAH = ["Jakarta", "Bandung", "Surabaya", "Medan"]
SALES_WIL = {
    "Budi Santoso": "Jakarta", "Maya Kusuma": "Jakarta", "Andi Wijaya": "Jakarta",
    "Dewi Anggraini": "Bandung", "Rizal Ramadhan": "Bandung", "Sari Handayani": "Bandung",
    "Eko Prasetyo": "Surabaya", "Ratna Dewi": "Surabaya", "Fajar Nugroho": "Surabaya",
    "Dedi Kurniawan": "Medan", "Lina Marlina": "Medan", "Agus Setiawan": "Medan",
}
cek("wilayah dan sales konsisten",
    all(r[2] in WILAYAH and SALES_WIL.get(r[3]) == r[2] for r in rows))
BULAN = ["Juni 2026", "Juli 2026", "Agustus 2026", "September 2026",
         "Oktober 2026", "November 2026"]
cek("bulan hanya Juni-November 2026", set(r[1] for r in rows) == set(BULAN))
cek("produk hanya 4", set(r[4] for r in rows) == {"Kopi", "Teh", "Gula", "Biskuit"})
cek("penjualan kelipatan 10.000", all(r[5] % 10000 == 0 for r in rows))
cek("penjualan positif", all(r[5] > 0 for r in rows))

# ---------- 4. Hitung ulang independen ----------
tot_sales = Counter()
tot_wil = Counter()
tren = {b: Counter() for b in BULAN}
for _, bln, wil, nama, _, nilai in rows:
    tot_sales[nama] += nilai
    tot_wil[wil] += nilai
    tren[bln][wil] += nilai

TARGET = {
    "Budi Santoso": 1500000, "Maya Kusuma": 1200000, "Andi Wijaya": 1000000,
    "Dewi Anggraini": 1400000, "Rizal Ramadhan": 1100000, "Sari Handayani": 900000,
    "Eko Prasetyo": 1300000, "Ratna Dewi": 1000000, "Fajar Nugroho": 800000,
    "Dedi Kurniawan": 1200000, "Lina Marlina": 900000, "Agus Setiawan": 700000,
}
cek("total penjualan ke-12 sales berbeda", len(set(tot_sales.values())) == 12)
# Peringkat dari pencapaian (menurun, 1 = tertinggi).
cap_sales = {}
for nama in tot_sales:
    cap = Fraction(tot_sales[nama], 6 * TARGET[nama])
    cap_sales[nama] = cap
    cek(f"pencapaian {nama} persen bulat", (cap * 100).denominator == 1, str(cap))
cek("pencapaian ke-12 sales berbeda", len(set(cap_sales.values())) == 12)
urut = sorted(cap_sales, key=lambda n: -cap_sales[n])
peringkat = {n: i + 1 for i, n in enumerate(urut)}
cek("gap pencapaian terbaik-terburuk >= 20 poin",
    (max(cap_sales.values()) - min(cap_sales.values())) * 100 >= 20)
for e in meta["sales_harapan"]:
    n = e["sales"]
    cek(f"meta sales {n}",
        e["wilayah"] == SALES_WIL[n]
        and e["target_per_bulan"] == TARGET[n]
        and e["total_penjualan"] == tot_sales[n]
        and e["total_target"] == 6 * TARGET[n]
        and abs(e["pencapaian"] - float(cap_sales[n])) < 1e-9
        and e["peringkat"] == peringkat[n], str(e))
for e in meta["wilayah_harapan"]:
    w = e["wilayah"]
    tot_target = sum(6 * TARGET[s] for s in SALES_WIL if SALES_WIL[s] == w)
    cap = Fraction(tot_wil[w], tot_target)
    cek(f"meta wilayah {w}",
        e["total_penjualan"] == tot_wil[w]
        and e["total_target"] == tot_target
        and abs(e["pencapaian"] - float(cap)) < 1e-9
        and e["status"] == ("Di atas target" if cap >= 1 else "Di bawah target"), str(e))
    cek(f"pencapaian wilayah {w} persen bulat", (cap * 100).denominator == 1)
caps_w = [Fraction(e["total_penjualan"], e["total_target"]) for e in meta["wilayah_harapan"]]
cek("pencapaian ke-4 wilayah berbeda", len(set(caps_w)) == 4)
cek("tepat 1 wilayah di bawah target", sum(1 for c in caps_w if c < 1) == 1)
for e in meta["tren_harapan"]:
    b = e["bulan"]
    ok = all(e[w] == tren[b][w] for w in WILAYAH) and e["total"] == sum(tren[b].values())
    cek(f"meta tren {b}", ok, str(e))
for w in WILAYAH:
    vals = [t[w] for t in meta["tren_harapan"]]
    cek(f"tren {w} ada naik dan turun",
        any(y > x for x, y in zip(vals, vals[1:])) and any(y < x for x, y in zip(vals, vals[1:])), str(vals))

# ---------- 5. Dashboard: sel kuning, 0 rumus, 0 grafik ----------
db = wb["Dashboard"]


def kuning(baris, kolom):
    c = db.cell(row=baris, column=kolom)
    return c.value is None and c.fill.fgColor.rgb == "00FFF3B0"


cek("judul Dashboard", db["A1"].value == "Dashboard Penjualan Regional — Juni–November 2026")
cek("subjudul Dashboard", db["A2"].value == "U-18  •  Dashboard Penjualan Regional  •  Pemberi: Rina")
# Blok A: baris 6-9, kolom B-E.
cek("blok A 16 sel kuning kosong",
    all(kuning(r, c) for r in range(6, 10) for c in range(2, 6)))
cek("blok A sel Pencapaian format 0%",
    all(db.cell(row=r, column=4).number_format == "0%" for r in range(6, 10)))
# Tabel Target: H6:J17 terisi.
cek("tabel Target 12 sales terisi",
    [db.cell(row=r, column=9).value for r in range(6, 18)]
    == ["Budi Santoso", "Maya Kusuma", "Andi Wijaya", "Dewi Anggraini",
        "Rizal Ramadhan", "Sari Handayani", "Eko Prasetyo", "Ratna Dewi",
        "Fajar Nugroho", "Dedi Kurniawan", "Lina Marlina", "Agus Setiawan"])
cek("tabel Target kelipatan 100.000",
    all(db.cell(row=r, column=10).value % 100000 == 0 for r in range(6, 18)))
# Blok B: baris 13-18, kolom B-F.
cek("blok B 30 sel kuning kosong",
    all(kuning(r, c) for r in range(13, 19) for c in range(2, 7)))
# Blok C: baris 22-33, kolom C-E.
cek("blok C 36 sel kuning kosong",
    all(kuning(r, c) for r in range(22, 34) for c in range(3, 6)))
cek("blok C sel Pencapaian format 0%",
    all(db.cell(row=r, column=4).number_format == "0%" for r in range(22, 34)))
# Area grafik berlabel.
cek("label area Grafik", db["A35"].value == "Grafik — Pencapaian Target per Wilayah (Juni–November 2026)", str(db["A35"].value))
cek("petunjuk grafik BATANG + judul",
    "BATANG" in str(db["A36"].value) and "Pencapaian Target per Wilayah — 2026" in str(db["A36"].value))
# Tidak ada sel kosong lain di Dashboard (di luar yang disengaja:
# baris pemisah 10/19/34, pasangan merge judul/petunjuk, area grafik 37-46).
kuning_semua = [(c.row, c.column) for row in db.iter_rows() for c in row
                if c.fill.fgColor.rgb == "00FFF3B0"]
cek("jumlah sel kuning Dashboard = 82 (16+30+36)",
    len(kuning_semua) == 82, str(len(kuning_semua)))
# Tidak ada rumus terisi dan tidak ada grafik di file mana pun.
n_rumus = 0
n_grafik = 0
for wsn in wb.sheetnames:
    for row in wb[wsn].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
    n_grafik += len(getattr(wb[wsn], "_charts", []))
cek("0 rumus terisi di template", n_rumus == 0, str(n_rumus))
cek("0 grafik di template", n_grafik == 0, str(n_grafik))
# Tidak ada sel kosong lain di sheet Data Penjualan.
kosong_data = [(c.row, c.column) for row in ds.iter_rows() for c in row
               if c.value is None and c.row >= 5 and c.row <= 292]
cek("tidak ada sel kosong di tabel Data (baris 5-292)", len(kosong_data) == 0, str(kosong_data[:5]))

print(f"LOLOS: {len(LOLOS)}")
if GAGAL:
    print(f"GAGAL: {len(GAGAL)}")
    for g in GAGAL:
        print(" -", g)
    sys.exit(1)
print("U-18 TERVERIFIKASI.")
