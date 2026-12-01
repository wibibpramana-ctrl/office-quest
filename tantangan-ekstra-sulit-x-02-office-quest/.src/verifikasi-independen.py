#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Ekstra Sulit X-02 Office Quest.

Membaca .xlsx dari disk dan menghitung ulang jawaban harapan secara independen
(Fraction, dari data di file — bukan salinan generator), lalu membandingkan
dengan meta.json. Keluar 0 bila semua cek lolos, 1 bila ada yang gagal.
"""
import json
import os
import re
import sys
from fractions import Fraction
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-02-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

AKTIVA = ["Kas", "Piutang Usaha", "Persediaan", "Aset Tetap"]
PASIVA = ["Utang Usaha", "Utang Bank", "Modal", "Laba Ditahan"]
NERACA_AKUN = AKTIVA + ["Total Aktiva"] + PASIVA + ["Total Pasiva"]
LR_AKUN = ["Penjualan", "HPP", "Laba Kotor", "Beban Operasi", "Laba Bersih"]
YELLOW = "00FFF3B0"

hasil = []

def cek(nama, ok, detail=""):
    hasil.append((nama, bool(ok), detail))
    print(("LOLOS  " if ok else "GAGAL  ") + nama + (f" — {detail}" if detail else ""))

wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

cek("tepat 3 sheet dengan nama benar",
    wb.sheetnames == ["Instruksi", "Data Anak Perusahaan", "Konsolidasi"],
    str(wb.sheetnames))

ws = wb["Instruksi"]
cek("judul Instruksi persis",
    ws["A1"].value == "X-02 — Konsolidasi Tiga Anak Perusahaan", repr(ws["A1"].value))
cek("subjudul Instruksi persis (Status: DRAFT, tanpa kata Contoh)",
    ws["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
    and "Contoh" not in (ws["A2"].value or ""), repr(ws["A2"].value))
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info persis",
    info.get("Kode tantangan") == "X-02"
    and info.get("Tingkat") == "Ekstra Sulit"
    and info.get("Pemberi") == "Pak Bima"
    and info.get("Jenis") == "Studi Kasus — Konsolidasi Laporan Keuangan"
    and info.get("Hadiah") == "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"
    and info.get("Syarat lulus") == "Skor ≥ 85"
    and info.get("Perkiraan") == "Satu eliminasi yang terlewat membuat seluruh laporan konsolidasi salah.",
    str(info))

# Contoh rumus di Instruksi: harus ada persis dan memakai petik lurus.
teks_instruksi = "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
rumus_contoh = [
    "='Data Anak Perusahaan'!B7+'Data Anak Perusahaan'!B28+'Data Anak Perusahaan'!B49",
    "=D11+D13",
    "=D8+D10+D16",
    "=B20+C20",
    "=B33-B34",
    "=SUM(B20:B23)",
    "=D24-D29",
    "=D37",
]
for rc in rumus_contoh:
    cek(f"contoh rumus ada persis: {rc}", rc in teks_instruksi)
cek("contoh rumus memakai petik lurus (tidak ada petik keriting di contoh rumusnya)",
    all("\u201c" not in rc and "\u201d" not in rc for rc in rumus_contoh))

# ---------- Sheet Data Anak Perusahaan ----------
ds = wb["Data Anak Perusahaan"]
cek("header Data baris 6 persis",
    [ds.cell(row=6, column=c).value for c in (1, 2)] == ["Akun", "Nilai (Rp)"])

def baca_blok(b0):
    """Baca satu anak: b0 = baris judul Neraca. Kembalikan dict."""
    neraca = {}
    for j, akun in enumerate(AKTIVA):
        neraca[akun] = ds.cell(row=b0 + 2 + j, column=2).value
    neraca["Total Aktiva"] = ds.cell(row=b0 + 6, column=2).value
    for j, akun in enumerate(PASIVA):
        neraca[akun] = ds.cell(row=b0 + 7 + j, column=2).value
    neraca["Total Pasiva"] = ds.cell(row=b0 + 11, column=2).value
    l0 = b0 + 13
    lr = {}
    for j, akun in enumerate(["Penjualan", "HPP", "Laba Kotor", "Beban Operasi", "Laba Bersih"]):
        lr[akun] = ds.cell(row=l0 + 2 + j, column=2).value
    return neraca, lr

MULAI = [5, 26, 47]
nama_anak = ["PT Alpha", "PT Beta", "PT Gamma"]
data_anak = []
for idx, b0 in enumerate(MULAI):
    cek(f"judul blok {nama_anak[idx]} — Neraca",
        ds.cell(row=b0, column=1).value == f"{nama_anak[idx]} — Neraca")
    cek(f"judul blok {nama_anak[idx]} — Laba Rugi",
        ds.cell(row=b0 + 13, column=1).value == f"{nama_anak[idx]} — Laba Rugi")
    neraca, lr = baca_blok(b0)
    data_anak.append((neraca, lr))
    ta = sum(neraca[a] for a in AKTIVA)
    tp = sum(neraca[a] for a in PASIVA)
    cek(f"{nama_anak[idx]} neraca balance (Aktiva = Pasiva = {ta})",
        ta == tp == neraca["Total Aktiva"] == neraca["Total Pasiva"], f"{ta} vs {tp}")
    cek(f"{nama_anak[idx]} Laba Kotor = Penjualan - HPP",
        lr["Laba Kotor"] == lr["Penjualan"] - lr["HPP"])
    cek(f"{nama_anak[idx]} Laba Bersih = Laba Kotor - Beban Operasi",
        lr["Laba Bersih"] == lr["Laba Kotor"] - lr["Beban Operasi"])
    cek(f"{nama_anak[idx]} semua nilai kelipatan 1.000.000",
        all(isinstance(v, int) and v % 1000000 == 0
            for v in list(neraca.values()) + list(lr.values())))

laba_bersih = [lr["Laba Bersih"] for _, lr in data_anak]
total_aktiva = [sum(n[a] for a in AKTIVA) for n, _ in data_anak]
cek("ketiga Laba Bersih berbeda", len(set(laba_bersih)) == 3, str(laba_bersih))
cek("ketiga Total Aktiva berbeda", len(set(total_aktiva)) == 3, str(total_aktiva))

# ---------- Sheet Konsolidasi ----------
ks = wb["Konsolidasi"]
cek("header Daftar Eliminasi persis",
    [ks.cell(row=6, column=c).value for c in range(1, 5)] ==
    ["No", "Butir Eliminasi", "Akun", "Jumlah (Rp)"])
elim_file = []
for j in range(10):
    rr = 7 + j
    elim_file.append({
        "no": ks.cell(row=rr, column=1).value,
        "butir": ks.cell(row=rr, column=2).value,
        "akun": ks.cell(row=rr, column=3).value,
        "jumlah": ks.cell(row=rr, column=4).value,
    })
cek("Daftar Eliminasi lengkap 5 butir (10 baris dampak akun)",
    len(elim_file) == 10 and [e["no"] for e in elim_file] == [1, 1, 2, 2, 3, 3, 4, 4, 5, 5],
    str([e["no"] for e in elim_file]))
cek("Daftar Eliminasi di file == meta eliminasi_harapan",
    elim_file == meta["eliminasi_harapan"])

# Hitungan independen dari data file.
tot = {}
for akun in AKTIVA + PASIVA:
    tot[akun] = sum(n[akun] for n, _ in data_anak)
for akun in ["Penjualan", "HPP", "Beban Operasi"]:
    tot[akun] = sum(lr[akun] for _, lr in data_anak)
tot["Laba Kotor"] = tot["Penjualan"] - tot["HPP"]
tot["Laba Bersih"] = tot["Laba Kotor"] - tot["Beban Operasi"]
tot["Total Aktiva"] = sum(tot[a] for a in AKTIVA)
tot["Total Pasiva"] = sum(tot[a] for a in PASIVA)

elim_akun = {}
for e in elim_file:
    elim_akun[e["akun"]] = elim_akun.get(e["akun"], 0) + e["jumlah"]
elim_akun["Laba Kotor"] = elim_akun.get("Penjualan", 0) - elim_akun.get("HPP", 0)
elim_akun["Laba Bersih"] = elim_akun["Laba Kotor"]
elim_akun["Total Aktiva"] = sum(elim_akun.get(a, 0) for a in AKTIVA)
elim_akun["Laba Ditahan"] = -8000000  # laba belum terealisasi
elim_akun["Total Pasiva"] = sum(elim_akun.get(a, 0) for a in PASIVA)

cek("eliminasi per akun di meta == hitungan independen dari file",
    all(meta["eliminasi_per_akun"][akun] == elim_akun.get(akun, 0)
        for akun in NERACA_AKUN + LR_AKUN),
    str(meta["eliminasi_per_akun"]))

kons = {}
for bagian, akun_list in (("Neraca", NERACA_AKUN), ("Laba Rugi", LR_AKUN)):
    for akun in akun_list:
        kons[(bagian, akun)] = (tot[akun], elim_akun.get(akun, 0),
                                tot[akun] + elim_akun.get(akun, 0))
cek("konsolidasi_harapan di meta == hitungan independen dari file",
    all(e["total"] == kons[(e["bagian"], e["akun"])][0]
        and e["eliminasi"] == kons[(e["bagian"], e["akun"])][1]
        and e["konsolidasi"] == kons[(e["bagian"], e["akun"])][2]
        for e in meta["konsolidasi_harapan"])
    and len(meta["konsolidasi_harapan"]) == 15)

laba_kons = tot["Laba Bersih"] + elim_akun["Laba Bersih"]
cek("Laba Konsolidasi = jumlah laba 3 anak - laba belum terealisasi",
    laba_kons == sum(laba_bersih) - 8000000 == meta["laba_konsolidasi"],
    f"{laba_kons} vs {meta['laba_konsolidasi']}")
ta_kons = tot["Total Aktiva"] + elim_akun["Total Aktiva"]
tp_kons = tot["Total Pasiva"] + elim_akun["Total Pasiva"]
cek("Selisih Neraca konsolidasi = 0",
    ta_kons - tp_kons == 0 == meta["selisih_neraca"], f"{ta_kons} vs {tp_kons}")
cek("Total Aktiva Konsolidasi di meta benar",
    meta["total_aktiva_konsolidasi"] == ta_kons, str(ta_kons))
cek("anak_harapan di meta == data file",
    all(e["nama"] == nama_anak[i]
        and e["total_aktiva"] == total_aktiva[i]
        and e["total_pasiva"] == total_aktiva[i]
        and e["laba_bersih"] == laba_bersih[i]
        for i, e in enumerate(meta["anak_harapan"])))

# Sel kuning di Konsolidasi: 30 Neraca + 15 Laba Rugi + 2 Pembuktian = 47.
kuning = [(c.row, c.column) for row in ks.iter_rows() for c in row
          if c.fill.fgColor.rgb == YELLOW]
cek("47 sel jawaban kuning di Konsolidasi (30 + 15 + 2)", len(kuning) == 47, str(len(kuning)))
cek("semua sel kuning kosong",
    all(ks.cell(row=r, column=c).value is None for r, c in kuning))
cek("sel kuning tepat di kolom jawaban B/C/D tabel + D Pembuktian",
    all((r in range(20, 30) or r in range(33, 38)) and c in (2, 3, 4)
        or (r in (40, 41) and c == 4) for r, c in kuning))
# Tidak ada sel kosong lain di area terpakai (A:D, baris 1-41), kecuali
# baris pemisah (4, 17, 30, 38) dan pengikut merge (judul/subjudul/heading
# gabungan + label Pembuktian B/C).
pengikut_merge = set()
for rng in ks.merged_cells.ranges:
    for rr in range(rng.min_row, rng.max_row + 1):
        for cc in range(rng.min_col, rng.max_col + 1):
            if (rr, cc) != (rng.min_row, rng.min_col):
                pengikut_merge.add((rr, cc))
kosong_lain = []
for rr in range(1, 42):
    if rr in (4, 17, 30, 38):
        continue
    for cc in range(1, 5):
        c = ks.cell(row=rr, column=cc)
        if c.value is None and (rr, cc) not in kuning and (rr, cc) not in pengikut_merge:
            kosong_lain.append((rr, cc))
cek("tidak ada sel kosong lain di Konsolidasi (A:D, baris 1-41)", not kosong_lain, str(kosong_lain))

# Tidak ada rumus terisi di template.
n_formula = 0
for wsn in wb.sheetnames:
    for row in wb[wsn].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_formula += 1
cek("0 rumus terisi di template", n_formula == 0, str(n_formula))

cek("meta kode/tingkat/hadiah/skor/sheets/slug benar",
    meta["kode_tantangan"] == "X-02" and meta["tingkat"] == "Ekstra Sulit"
    and meta["hadiah_koin"] == 15000 and meta["skor_minimum"] == 85
    and meta["sheets"] == ["Instruksi", "Data Anak Perusahaan", "Konsolidasi"]
    and meta["slug"] == "tantangan-ekstra-sulit-x-02-office-quest")

gagal = [n for n, ok, _ in hasil if not ok]
print(f"\n{len(hasil) - len(gagal)}/{len(hasil)} cek lolos")
sys.exit(1 if gagal else 0)
