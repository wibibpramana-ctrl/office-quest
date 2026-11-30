#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-21 Office Quest.

Baca .xlsx dari disk, hitung ulang jawaban dengan Fraction dari data di file,
bandingkan dengan meta.json. Tidak memakai angka dari generate.py.
"""
import json
import os
from datetime import date, datetime
from fractions import Fraction

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-21-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")
YELLOW = "00FFF3B0"

checks = []


def cek(nama, ok, detail=""):
    checks.append((nama, bool(ok), detail))
    print(("LOLOS  " if ok else "GAGAL  ") + nama + (f" — {detail}" if detail else ""))


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

# --- Struktur ---
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Arus Kas"], str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-21 — Forecast Arus Kas Tiga Bulan UMKM Ekspor", str(ws["A1"].value))
cek("subjudul Instruksi", ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT", str(ws["A2"].value))
cek("subjudul tanpa kata Contoh", "Contoh" not in (ws["A2"].value or ""))
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek("info Kode", info.get("Kode tantangan") == "U-21")
cek("info Tingkat", info.get("Tingkat") == "Sulit")
cek("info Pemberi", info.get("Pemberi") == "Rina")
cek("info Jenis", info.get("Jenis") == "Keuangan & Anggaran — studi kasus ekspor")
cek("info Hadiah", info.get("Hadiah") == "10.000 koin  (tanpa XP — XP hanya dari tugas harian)")
cek("info Syarat lulus", info.get("Syarat lulus") == "Skor ≥ 80")
cek("info Perkiraan", info.get("Perkiraan") == "Intinya di waktu pembayaran, bukan di besarnya laba.")
teks_instruksi = " ".join(str(c.value) for row in ws.iter_rows() for c in row if isinstance(c.value, str))
for contoh in ["=SUM(D5:F5)", "=C5-G5", "=$C$3+H5", "=I5+H6",
               '=IF(I5<0,"Butuh Talangan","Aman")', "=-MIN(I5:I17)",
               '=COUNTIF(J5:J17,"Butuh Talangan")']:
    cek(f"contoh rumus ada: {contoh}", contoh in teks_instruksi)
import re
rumus_contoh = re.findall(r"=[A-Z$0-9():,<>\"+*/%-]+", teks_instruksi)
cek("contoh rumus ditemukan", len(rumus_contoh) >= 7, f"{len(rumus_contoh)} contoh: {rumus_contoh}")
cek("contoh rumus petik lurus (tidak ada petik keriting di dalam rumus)",
    all("\u201c" not in r and "\u201d" not in r for r in rumus_contoh), str(rumus_contoh))
# --- Sheet Arus Kas ---
ak = wb["Arus Kas"]
cek("judul Arus Kas", ak["A1"].value == "Arus Kas — Forecast Tiga Bulan UMKM Ekspor")
cek("subjudul Arus Kas", ak["A2"].value == "U-21  •  Forecast Arus Kas Tiga Bulan UMKM Ekspor  •  Pemberi: Rina")
cek("label Saldo Awal", ak["A3"].value == "Saldo Awal Kas (Rp)")
cek("Saldo Awal terisi 50.000.000", ak["C3"].value == 50_000_000, str(ak["C3"].value))
header = [ak.cell(row=4, column=c).value for c in range(1, 11)]
cek("header Arus Kas persis", header == ["Minggu", "Tanggal Mulai", "Kas Masuk — Piutang (Rp)",
     "Kas Keluar — Bahan Baku (Rp)", "Kas Keluar — Gaji (Rp)", "Kas Keluar — Ongkir Ekspor (Rp)",
     "Total Kas Keluar (Rp)", "Arus Kas Bersih (Rp)", "Saldo Kas (Rp)", "Status"], str(header))

# --- Data 13 minggu ---
def tgl(v):
    return v.date() if isinstance(v, datetime) else v

minggu_ok = True
saldo = Fraction(meta["saldo_awal"])
saldo_list = []
for i in range(1, 14):
    rr = 4 + i
    label = ak.cell(row=rr, column=1).value
    d = tgl(ak.cell(row=rr, column=2).value)
    masuk = ak.cell(row=rr, column=3).value
    bahan = ak.cell(row=rr, column=4).value
    gaji = ak.cell(row=rr, column=5).value
    ongkir = ak.cell(row=rr, column=6).value
    if label != f"Minggu {i}":
        minggu_ok = False; print(f"  label baris {rr}: {label!r}")
    if d != date(2027, 1, 4) + __import__("datetime").timedelta(days=7 * (i - 1)):
        minggu_ok = False; print(f"  tanggal baris {rr}: {d}")
    if d.weekday() != 0:
        minggu_ok = False; print(f"  tanggal baris {rr} bukan Senin: {d}")
    for nama, v in [("masuk", masuk), ("bahan", bahan), ("gaji", gaji), ("ongkir", ongkir)]:
        if not isinstance(v, int) or v < 0 or v % 1_000_000 != 0:
            minggu_ok = False; print(f"  {nama} baris {rr}: {v!r}")
    total = bahan + gaji + ongkir
    bersih = masuk - total
    saldo = saldo + bersih
    saldo_list.append(int(saldo))
    e = meta["minggu_harapan"][i - 1]
    if not (e["minggu"] == f"Minggu {i}" and e["total_kas_keluar"] == total
            and e["arus_kas_bersih"] == bersih and e["saldo_kas"] == int(saldo)
            and e["status"] == ("Butuh Talangan" if saldo < 0 else "Aman")):
        minggu_ok = False; print(f"  meta minggu {i}: {e} vs hitungan {total}/{bersih}/{int(saldo)}")
    if total % 1_000_000 != 0 or bersih % 1_000_000 != 0 or saldo % 1_000_000 != 0:
        minggu_ok = False; print(f"  bukan kelipatan 1jt minggu {i}")
cek("13 baris minggu: label, tanggal Senin berurutan, data kelipatan 1jt ≥ 0, meta cocok", minggu_ok)

jumlah_negatif = sum(1 for s in saldo_list if s < 0)
saldo_min = min(saldo_list)
cek("minimal 3 minggu negatif", jumlah_negatif >= 3, f"{jumlah_negatif} minggu")
cek("jumlah minggu negatif meta cocok", meta["jumlah_minggu_negatif"] == jumlah_negatif)
pernah_negatif = False
pulih = False
for s in saldo_list:
    if s < 0:
        pernah_negatif = True
    elif pernah_negatif and s > 0:
        pulih = True
cek("minimal 1 minggu pulih ke positif sesudah negatif", pulih)
cek("saldo akhir positif", saldo_list[-1] > 0, f"{saldo_list[-1]:,}")
cek("saldo akhir meta cocok", meta["saldo_akhir"] == saldo_list[-1])
cek("minggu saldo terendah tunggal", saldo_list.count(saldo_min) == 1, f"min {saldo_min:,}")
cek("minggu terendah meta cocok", meta["minggu_saldo_terendah"] == f"Minggu {saldo_list.index(saldo_min) + 1}")
cek("dana talangan meta cocok", meta["dana_talangan"] == -saldo_min, f"{meta['dana_talangan']:,}")

# --- Sel jawaban kuning ---
yellow = [(c.row, c.column) for row in ak.iter_rows() for c in row
          if c.fill and c.fill.fgColor and c.fill.fgColor.rgb == YELLOW]
cek("sel kuning = 55 (52 tabel + 3 Rekap)", len(yellow) == 55, f"{len(yellow)} sel")
cek("semua sel kuning kosong", all(ak.cell(row=r, column=c).value is None for r, c in yellow))
tabel_kuning = [(r, c) for r, c in yellow if 5 <= r <= 17]
cek("sel kuning tabel = 52 (4 kolom x 13 baris)", len(tabel_kuning) == 52)
cek("sel kuning tabel di kolom G-J", all(c in (7, 8, 9, 10) for _, c in tabel_kuning))
rekap_kuning = [(r, c) for r, c in yellow if r in (20, 21, 22)]
cek("sel kuning Rekap = 3 di kolom I", rekap_kuning == [(20, 9), (21, 9), (22, 9)], str(rekap_kuning))
cek("format uang sel jawaban G-I", all(ak.cell(row=r, column=c).number_format == "#,##0"
    for r in range(5, 18) for c in (7, 8, 9)))
cek("format tanggal kolom B", all(ak.cell(row=r, column=2).number_format == "DD/MM/YYYY"
    for r in range(5, 18)))

# --- Tidak ada sel kosong lain (di luar yang disengaja) ---
# Sel kosong yang disengaja: baris pemisah 18 (A-J), kolom J baris 20-22 (di kanan
# jawaban Rekap, pola U-12), dan sel gabungan label (B3, B19-J19, B20-F20 dst).
sengaja = {(18, c) for c in range(1, 11)} | {(20, 10), (21, 10), (22, 10)}
# Sel pengikut merge (judul, subjudul, label gabung) memang kosong di openpyxl.
for rng in ak.merged_cells.ranges:
    for rr in range(rng.min_row, rng.max_row + 1):
        for cc in range(rng.min_col, rng.max_col + 1):
            if (rr, cc) != (rng.min_row, rng.min_col):
                sengaja.add((rr, cc))
for r in (3,):
    sengaja.add((r, 2))
sengaja.add((19, 2))
for r in (19,):
    for c in range(3, 11):
        sengaja.add((r, c))
for r in (20, 21, 22):
    for c in range(2, 7):
        sengaja.add((r, c))
    for c in (7, 8):
        sengaja.add((r, c))
kosong_lain = []
for row in ak.iter_rows():
    for c in row:
        if c.value is None and (c.row, c.column) not in sengaja and c.fill.fgColor.rgb != YELLOW:
            kosong_lain.append((c.row, c.column))
cek("tidak ada sel kosong lain di Arus Kas", not kosong_lain, str(kosong_lain[:10]))

# --- Template tanpa rumus ---
n_rumus = sum(1 for wsn in wb.sheetnames for row in wb[wsn].iter_rows() for c in row
              if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi di template", n_rumus == 0, f"{n_rumus} rumus")

# --- Meta ---
cek("meta kode/tingkat/hadiah/skor", meta["kode_tantangan"] == "U-21" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 80)
cek("meta sheets/slug", meta["sheets"] == ["Instruksi", "Arus Kas"]
    and meta["slug"] == "tantangan-sulit-u-21-office-quest")
cek("meta saldo_awal", meta["saldo_awal"] == 50_000_000)

gagal = [n for n, ok, _ in checks if not ok]
print(f"\n{len(checks) - len(gagal)}/{len(checks)} cek lolos")
if gagal:
    print("GAGAL:", gagal)
    raise SystemExit(1)
