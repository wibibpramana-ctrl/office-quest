#!/usr/bin/env python3
"""Verifikasi independen U-07 — membaca file .xlsx segar dan menghitung
ulang jawaban dari data di file (bukan dari generator)."""
import json
import re
from datetime import date
from fractions import Fraction
from openpyxl import load_workbook

BASE = "/home/hatch/workspace/goals/office-quest/files/tantangan-sulit-u-07-office-quest"
XLSX = BASE + "/tantangan-sulit-u-07-office-quest.xlsx"

ok = 0
fail = []

def cek(nama, kond, detail=""):
    global ok
    if kond:
        ok += 1
        print(f"  OK   {nama}")
    else:
        fail.append(nama)
        print(f"  GAGAL {nama} {detail}")

wb = load_workbook(XLSX)
meta = json.load(open(BASE + "/meta.json"))

print("== struktur ==")
cek("tepat 3 sheet", wb.sheetnames == ["Instruksi", "Data Bulanan", "Dashboard"], wb.sheetnames)
cek("0 grafik di semua sheet", all(len(getattr(ws, "_charts", [])) == 0 for ws in wb.worksheets))
n_form = sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row
             if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi di template", n_form == 0, f"ada {n_form}")

print("== Instruksi ==")
ins = wb["Instruksi"]
cek("judul", ins["A1"].value == "U-07 — Dashboard Direktur Satu Halaman", repr(ins["A1"].value))
cek("subjudul DRAFT", ins["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT")
cek("tanpa kata Contoh di subjudul", "Contoh" not in (ins["A2"].value or ""))
info = {ins.cell(row=r, column=1).value: ins.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info", info == {
    "Kode tantangan": "U-07", "Tingkat": "Sulit", "Pemberi": "Pak Bima",
    "Jenis": "Dashboard / Rekap & Laporan",
    "Hadiah": "10.000 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 80, termasuk kedua grafik yang benar datanya",
    "Perkiraan": "Puncak tantangan penyajian; dinilai angka dan grafiknya.",
}, str(info))
teks_instruksi = "\n".join(str(c.value) for row in ins.iter_rows() for c in row if c.value)
# Contoh rumus harus ada persis; petik di DALAM rumus harus lurus.
# (Petik keriting di prosa diizinkan aturan M-18.)
rumus = [
    "=SUM('Data Bulanan'!B14:B43)",
    "=SUM('Data Bulanan'!C47:C51)",
    "=B6-B7",
    "=SUM('Data Bulanan'!C14:C43)",
    "=B6/30",
    "=(B6-SUM('Data Bulanan'!B6:B10))/SUM('Data Bulanan'!B6:B10)",
    "=(B7-SUM('Data Bulanan'!B47:B51))/SUM('Data Bulanan'!B47:B51)",
    "=(B8-(SUM('Data Bulanan'!B6:B10)-SUM('Data Bulanan'!B47:B51)))/(SUM('Data Bulanan'!B6:B10)-SUM('Data Bulanan'!B47:B51))",
]
for rm in rumus:
    cek(f"contoh rumus ada: {rm[:45]}...", rm in teks_instruksi)
for rm in rumus:
    cek(f"rumus petik lurus: {rm[:30]}...", "“" not in rm and "”" not in rm)
cek("Instruksi sebut grafik dinilai", "dinilai angka DAN grafiknya" in teks_instruksi)
cek("Instruksi sebut periksa silang A vs B", "harus sama dengan total dari Tabel A" in teks_instruksi)

print("== Data Bulanan: Tabel A ==")
ds = wb["Data Bulanan"]
cek("judul Tabel A", ds["A4"].value == "Tabel A — Penjualan per Cabang — November 2026")
cek("header Tabel A", [ds.cell(row=5, column=c).value for c in (1, 2, 3)] ==
    ["Cabang", "Bulan Lalu (Rp)", "Bulan Ini (Rp)"])
cabang = [(ds.cell(row=r, column=1).value, ds.cell(row=r, column=2).value, ds.cell(row=r, column=3).value)
         for r in range(6, 11)]
cek("Tabel A 5 baris, cabang benar",
    [c[0] for c in cabang] == ["Jakarta Pusat", "Jakarta Selatan", "Bandung", "Surabaya", "Medan"])
cek("Tabel A kelipatan 100.000",
    all(v % 100000 == 0 for _, a, b in cabang for v in (a, b)))
cek("Tabel A Bulan Ini semua berbeda", len({c[2] for c in cabang}) == 5)

print("== Data Bulanan: Tabel B ==")
cek("judul Tabel B", ds["A12"].value == "Tabel B — Penjualan Harian — November 2026")
cek("header Tabel B", [ds.cell(row=13, column=c).value for c in (1, 2, 3)] ==
    ["Tanggal", "Penjualan (Rp)", "Jumlah Transaksi"])
harian = [(ds.cell(row=r, column=1).value, ds.cell(row=r, column=2).value, ds.cell(row=r, column=3).value)
          for r in range(14, 44)]
cek("Tabel B 30 baris", len(harian) == 30)
tgl_ok = all(isinstance(t, date) and t.year == 2026 and t.month == 11 and t.day == i + 1
             for i, (t, _, _) in enumerate(harian))
cek("Tabel B tanggal 1-30 Nov 2026 asli", tgl_ok)
cek("Tabel B penjualan kelipatan 10.000", all(v % 10000 == 0 for _, v, _ in harian))
cek("Tabel B transaksi 20-45", all(20 <= t <= 45 for _, _, t in harian))
nilai_harian = [v for _, v, _ in harian]
cek("Tabel B hari tertinggi unik", nilai_harian.count(max(nilai_harian)) == 1)
cek("Tabel B hari tertinggi 26 Nov 3.900.000",
    max(nilai_harian) == 3900000 and harian[nilai_harian.index(max(nilai_harian))][0].date() == date(2026, 11, 26))

print("== Data Bulanan: Tabel C ==")
cek("judul Tabel C", ds["A45"].value == "Tabel C — Biaya Bulanan — November 2026")
cek("header Tabel C", [ds.cell(row=46, column=c).value for c in (1, 2, 3)] ==
    ["Kategori", "Bulan Lalu (Rp)", "Bulan Ini (Rp)"])
biaya = [(ds.cell(row=r, column=1).value, ds.cell(row=r, column=2).value, ds.cell(row=r, column=3).value)
         for r in range(47, 52)]
cek("Tabel C 5 kategori", [b[0] for b in biaya] == ["Gaji", "Sewa", "Operasional", "Marketing", "Lainnya"])
cek("Tabel C kelipatan 100.000",
    all(v % 100000 == 0 for _, a, b in biaya for v in (a, b)))

print("== Dashboard ==")
db = wb["Dashboard"]
cek("judul Dashboard", db["A1"].value == "Dashboard Direktur — November 2026")
cek("heading Angka Kunci", db["A4"].value == "Angka Kunci — November 2026")
cek("heading Perubahan", db["A12"].value == "Perubahan vs Bulan Lalu")
cek("label Angka Kunci", [db.cell(row=r, column=1).value for r in range(6, 11)] ==
    ["Total Penjualan", "Total Biaya", "Laba", "Total Transaksi", "Rata-Rata Harian"])
cek("label Perubahan", [db.cell(row=r, column=1).value for r in range(14, 17)] ==
    ["Penjualan", "Biaya", "Laba"])
kunci_ok = all(db.cell(row=r, column=2).value is None and
               db.cell(row=r, column=2).fill.fgColor.rgb == "00FFF3B0" and
               db.cell(row=r, column=2).number_format == "#,##0"
               for r in range(6, 11))
cek("5 sel angka kunci kosong+kuning+format #,##0", kunci_ok)
perub_ok = all(db.cell(row=r, column=2).value is None and
               db.cell(row=r, column=2).fill.fgColor.rgb == "00FFF3B0" and
               db.cell(row=r, column=2).number_format == "0%"
               for r in range(14, 17))
cek("3 sel perubahan kosong+kuning+format 0%", perub_ok)
cek("label Grafik 1", db["A18"].value == "Grafik 1 — Penjualan per Cabang (Bulan Ini)")
cek("petunjuk Grafik 1 sebut BATANG + Tabel A",
    "BATANG" in (db["A19"].value or "") and "Tabel A" in (db["A19"].value or ""))
cek("label Grafik 2", db["A31"].value == "Grafik 2 — Penjualan Harian (November 2026)")
cek("petunjuk Grafik 2 sebut GARIS + Tabel B",
    "GARIS" in (db["A32"].value or "") and "Tabel B" in (db["A32"].value or ""))
# Sel kosong di luar yang disengaja: sel jawaban (8) + area grafik (20+20) + baris pemisah.
kosong_tak_sengaja = []
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.value is None and c.fill.fgColor.rgb == "00FFF3B0":
                kosong_tak_sengaja.append((ws.title, c.coordinate))
cek("sel kuning kosong = tepat 8 sel jawaban", len(kosong_tak_sengaja) == 8, str(kosong_tak_sengaja))

print("== jawaban harapan (hitung ulang dari file) ==")
tot_b = sum(v for _, v, _ in harian)
tot_a = sum(c[2] for c in cabang)
cek("total penjualan Tabel B = Tabel A", tot_b == tot_a, f"{tot_b} vs {tot_a}")
tot_biaya = sum(c[2] for c in biaya)
laba = tot_b - tot_biaya
tot_trans = sum(t for _, _, t in harian)
rata = Fraction(tot_b, 30)
cek("rata-rata harian bilangan bulat", rata.denominator == 1)
penj_lalu = sum(c[1] for c in cabang)
biaya_lalu = sum(c[1] for c in biaya)
laba_lalu = penj_lalu - biaya_lalu
p_penj = Fraction(tot_b - penj_lalu, penj_lalu)
p_biaya = Fraction(tot_biaya - biaya_lalu, biaya_lalu)
p_laba = Fraction(laba - laba_lalu, laba_lalu)
for nm, p in (("penjualan", p_penj), ("biaya", p_biaya), ("laba", p_laba)):
    cek(f"perubahan {nm} persen bulat", (p * 100).denominator == 1, str(p))
ak = meta["angka_kunci"]
cek("meta angka_kunci sama", ak == {
    "total_penjualan": tot_b, "total_biaya": tot_biaya, "laba": laba,
    "total_transaksi": tot_trans, "rata_rata_harian": int(rata)}, str(ak))
pb = meta["perubahan_vs_bulan_lalu"]
cek("meta perubahan sama", pb == {
    "penjualan": float(p_penj), "biaya": float(p_biaya), "laba": float(p_laba)}, str(pb))
cek("meta penjualan_per_cabang sama",
    meta["penjualan_per_cabang"] == [
        {"cabang": c, "bulan_lalu": a, "bulan_ini": b} for c, a, b in cabang])
cek("meta penjualan_harian sama",
    meta["penjualan_harian"] == [
        {"tanggal": t.date().isoformat(), "penjualan": v} for t, v, _ in harian])
cek("meta hari_terbaik sama",
    meta["hari_terbaik"] == {"tanggal": "2026-11-26", "penjualan": 3900000}, str(meta.get("hari_terbaik")))
cek("meta memerlukan_grafik true", meta.get("memerlukan_grafik") is True)
cek("meta kode/tingkat/hadiah/skor",
    (meta["kode_tantangan"], meta["tingkat"], meta["hadiah_koin"], meta["skor_minimum"]) ==
    ("U-07", "Sulit", 10000, 80))
cek("meta sheets/slug", meta["sheets"] == ["Instruksi", "Data Bulanan", "Dashboard"] and
    meta["slug"] == "tantangan-sulit-u-07-office-quest")

print(f"\n{ok} cek lolos, {len(fail)} gagal: {fail if fail else '-'}")
print(f"Angka kunci: penjualan {tot_b}, biaya {tot_biaya}, laba {laba}, transaksi {tot_trans}, rata-rata {int(rata)}")
print(f"Perubahan: penjualan {p_penj} ({float(p_penj):.0%}), biaya {p_biaya} ({float(p_biaya):.0%}), laba {p_laba} ({float(p_laba):.0%})")
print(f"Hari tertinggi: 2026-11-26 = 3.900.000")
raise SystemExit(1 if fail else 0)
