#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sedang S-19 Office Quest (xlsx).

Menghitung ulang jawaban dari file .xlsx TANPA memakai generator
maupun meta.json sebagai sumber; meta.json hanya dibandingkan di akhir.
"""
import json
import os
from fractions import Fraction
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sedang-s-19-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

ok = []
gagal = []

def cek(nama, kondisi, detail=""):
    (ok if kondisi else gagal).append(nama + (f" — {detail}" if detail and not kondisi else ""))

wb = load_workbook(XLSX)
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Retur"], str(wb.sheetnames))
ws = wb["Instruksi"]
ds = wb["Retur"]

# --- Instruksi ---
cek("judul Instruksi", ws["A1"].value == "S-19 — Rekap Retur Barang E-Commerce", repr(ws["A1"].value))
cek("subjudul Instruksi", ws["A2"].value == "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT", repr(ws["A2"].value))
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek("info Kode", info.get("Kode tantangan") == "S-19", repr(info.get("Kode tantangan")))
cek("info Tingkat", info.get("Tingkat") == "Sedang")
cek("info Pemberi", info.get("Pemberi") == "Jio")
cek("info Jenis", info.get("Jenis") == "Logistik")
cek("info Hadiah", info.get("Hadiah") == "2.500 koin  (tanpa XP — XP hanya dari tugas harian)", repr(info.get("Hadiah")))
cek("info Syarat lulus", info.get("Syarat lulus") == "Skor ≥ 70")
cek("info Perkiraan", info.get("Perkiraan") == "Persen retur adalah angka yang benar-benar dipakai tim e-commerce.")
teks_instruksi = "\n".join(str(c.value) for row in ws.iter_rows() for c in row if isinstance(c.value, str))
# Contoh rumus tersisip di dalam teks langkah (bukan nilai sel utuh),
# jadi dicari sebagai substring — bukan sebagai nilai sel diawali "=".
CONTOH = [
    '=COUNTIF($B$5:$B$124,$A128)',
    '=COUNTIFS($B$5:$B$124,$A128,$C$5:$C$124,"Retur")',
    "=D128/C128",
    '=IF(E128>10%,"Periksa","Aman")',
]
rumus_contoh = [s for s in CONTOH if s in teks_instruksi]
cek("ada 4 contoh rumus", len(rumus_contoh) == 4, str(rumus_contoh))
cek("contoh rumus COUNTIF", '=COUNTIF($B$5:$B$124,$A128)' in rumus_contoh, str(rumus_contoh))
cek("contoh rumus COUNTIFS", '=COUNTIFS($B$5:$B$124,$A128,$C$5:$C$124,"Retur")' in rumus_contoh, str(rumus_contoh))
cek("contoh rumus persen", "=D128/C128" in rumus_contoh, str(rumus_contoh))
cek("contoh rumus IF status", '=IF(E128>10%,"Periksa","Aman")' in rumus_contoh, str(rumus_contoh))
keriting = [s for s in rumus_contoh if any(ch in s for ch in "\u201c\u201d\u2018\u2019")]
cek("contoh rumus tanpa petik keriting", not keriting, str(keriting))
cek("Instruksi sebut jebakan batas 10%", "TEPAT 10% TIDAK ditandai" in teks_instruksi)

# --- Sheet Retur: struktur ---
cek("header Retur", [ds.cell(row=4, column=c).value for c in range(1, 5)] == ["No Pesanan", "Produk", "Status", "Alasan Retur"])
rows = [[ds.cell(row=r, column=c).value for c in range(1, 5)] for r in range(5, 125)]
cek("tepat 120 baris data", len(rows) == 120, str(len(rows)))
cek("No Pesanan unik berurutan", [v[0] for v in rows] == [f"ORD-{i:03d}" for i in range(1, 121)])
from collections import Counter
cnt_produk = Counter(v[1] for v in rows)
cek("tepat 8 produk", len(cnt_produk) == 8, str(sorted(cnt_produk)))
cek("tiap produk 10-20 kali", all(10 <= n <= 20 for n in cnt_produk.values()), str(dict(cnt_produk)))
cek("Status hanya Terkirim/Retur", set(v[2] for v in rows) == {"Terkirim", "Retur"})
alasan_retur = [v[3] for v in rows if v[2] == "Retur"]
cek("alasan retur hanya 4 nilai", set(alasan_retur) <= {"Rusak", "Salah ukuran", "Tidak sesuai deskripsi", "Terlambat"}, str(set(alasan_retur)))
cek("alasan retur kosong bila Terkirim", all(v[3] is None for v in rows if v[2] == "Terkirim"))
cek("alasan terisi bila Retur", all(v[3] is not None for v in rows if v[2] == "Retur"))

# --- Rekap ---
cek("heading Rekap", ds.cell(row=126, column=1).value == "Rekap — Retur per Produk", repr(ds.cell(row=126, column=1).value))
cek("header Rekap", [ds.cell(row=127, column=c).value for c in (1, 3, 4, 5, 6)] == ["Produk", "Total Penjualan", "Jumlah Retur", "% Retur", "Status"])
cek("baris 125 pemisah kosong", all(ds.cell(row=125, column=c).value is None for c in range(1, 7)))
produk_rekap = [ds.cell(row=r, column=1).value for r in range(128, 136)]
cek("Rekap 8 produk urutan abjad", produk_rekap == sorted(cnt_produk), str(produk_rekap))
kuning = "00FFF3B0"
semua_kuning = True
for r in range(128, 136):
    for c in (3, 4, 5, 6):
        sel = ds.cell(row=r, column=c)
        if sel.value is not None or sel.fill.fgColor.rgb != kuning:
            semua_kuning = False
cek("sel jawaban Rekap kosong + kuning", semua_kuning)
cek("format Total/Jumlah #,##0", ds.cell(row=128, column=3).number_format == "#,##0" and ds.cell(row=128, column=4).number_format == "#,##0")
cek("format % Retur 0%", ds.cell(row=128, column=5).number_format == "0%")
cek("label Alasan Terbanyak", ds.cell(row=136, column=1).value == "Alasan Retur Terbanyak")
sel_alasan = ds.cell(row=136, column=6)
cek("sel Alasan Terbanyak kosong + kuning", sel_alasan.value is None and sel_alasan.fill.fgColor.rgb == kuning)

# Sel kosong lain: kecualikan sel hasil merge, kolom Alasan Retur (D)
# untuk baris Terkirim, baris pemisah 125, dan sel jawaban Rekap (128-136).
merged = set()
for rng in ds.merged_cells.ranges:
    for r in range(rng.min_row, rng.max_row + 1):
        for c in range(rng.min_col, rng.max_col + 1):
            if (r, c) != (rng.min_row, rng.min_col):
                merged.add((r, c))
kosong_lain = []
for r in range(1, ds.max_row + 1):
    for c in range(1, ds.max_column + 1):
        sel = ds.cell(row=r, column=c)
        if sel.value is None and (r, c) not in merged:
            if 5 <= r <= 124 and c == 4 and rows[r - 5][2] == "Terkirim":
                continue
            if 4 <= r <= 124 and c in (5, 6):
                # Kolom E/F di area tabel data memang tidak dipakai:
                # tabel data hanya 4 kolom (A-D); E/F baru dipakai blok Rekap.
                continue
            if r == 125:
                continue
            if 128 <= r <= 135 and c in (3, 4, 5, 6):
                continue
            if r == 136 and c == 6:
                continue
            kosong_lain.append((r, c))
cek("tidak ada sel kosong lain", not kosong_lain, str(kosong_lain[:10]))

# --- Hitung jawaban independen dari file ---
totals, returs = {}, {}
for _, produk, status, _ in rows:
    totals[produk] = totals.get(produk, 0) + 1
    if status == "Retur":
        returs[produk] = returs.get(produk, 0) + 1
for p in totals:
    returs.setdefault(p, 0)
harapan = []
for p in sorted(totals):
    persen = Fraction(returs[p], totals[p])
    harapan.append({
        "produk": p,
        "total_penjualan": totals[p],
        "jumlah_retur": returs[p],
        "persen_retur": float(persen),
        "status": "Periksa" if persen > Fraction(1, 10) else "Aman",
    })
cek("semua persen bilangan bulat", all(h["persen_retur"] * 100 == int(h["persen_retur"] * 100) for h in harapan))
cek("ada produk di atas 10%", any(h["persen_retur"] > 0.1 for h in harapan))
cek("ada produk di bawah 10%", any(h["persen_retur"] < 0.1 for h in harapan))
tepat_10 = [h for h in harapan if h["persen_retur"] == 0.1]
cek("tepat satu produk = 10%", len(tepat_10) == 1, str(tepat_10))
cek("produk 10% berstatus Aman", tepat_10 and tepat_10[0]["status"] == "Aman" and tepat_10[0]["produk"] == "Tas Selempang Kanvas", str(tepat_10))
cek("produk Periksa", sorted(h["produk"] for h in harapan if h["status"] == "Periksa") == ["Hoodie Polos Abu", "Kaos Polos Hitam", "Kemeja Flanel Kotak", "Topi Baseball Hitam"])
alasan_hitung = Counter(alasan_retur)
terbanyak = alasan_hitung.most_common()
cek("alasan terbanyak Salah ukuran 6", terbanyak[0] == ("Salah ukuran", 6), str(terbanyak))
cek("alasan terbanyak unggul >=2", terbanyak[0][1] - terbanyak[1][1] >= 2, str(terbanyak))

# --- Bandingkan dengan meta.json ---
meta = json.load(open(META))
cek("meta retur_harapan cocok", meta.get("retur_harapan") == harapan, f"meta={meta.get('retur_harapan')} vs hitung={harapan}")
cek("meta alasan terbanyak cocok", meta.get("alasan_retur_terbanyak") == "Salah ukuran", repr(meta.get("alasan_retur_terbanyak")))
cek("meta jumlah alasan cocok", meta.get("jumlah_alasan_harapan") == [{"alasan": a, "jumlah": n} for a, n in terbanyak], str(meta.get("jumlah_alasan_harapan")))
cek("meta kode/tingkat/hadiah/skor", (meta.get("kode_tantangan"), meta.get("tingkat"), meta.get("hadiah_koin"), meta.get("skor_minimum")) == ("S-19", "Sedang", 2500, 70))
cek("meta sheets/slug", meta.get("sheets") == ["Instruksi", "Retur"] and meta.get("slug") == "tantangan-sedang-s-19-office-quest")

# --- Validasi: 0 rumus terisi ---
ada_rumus = [c.coordinate for row in ds.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=")]
ada_rumus += [c.coordinate for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=")]
cek("0 rumus terisi di template", not ada_rumus, str(ada_rumus))

print(f"LOLOS: {len(ok)}/{len(ok) + len(gagal)}")
for g in gagal:
    print("GAGAL:", g)
print("Ukuran xlsx:", os.path.getsize(XLSX), "byte")
