#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-24 Office Quest.

Membaca .xlsx dari disk, menghitung ulang jawaban harapan dengan Fraction
(dari data di file, BUKAN salinan generator), membandingkan dengan meta.json,
dan memeriksa struktur file. Keluar non-nol bila ada cek yang gagal.
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-24-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

YELLOW = "00FFF3B0"
fails = []
n_cek = [0]


def cek(kondisi, pesan):
    n_cek[0] += 1
    if kondisi:
        print(f"  LULUS  {pesan}")
    else:
        print(f"  GAGAL  {pesan}")
        fails.append(pesan)


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== Struktur ==")
cek(wb.sheetnames == ["Instruksi", "Harga per Kanal"],
    f"tepat 2 sheet bernama Instruksi + Harga per Kanal (dapat {wb.sheetnames})")

ws = wb["Instruksi"]
cek(ws["A1"].value == "U-24 — Harga Jual per Kanal Penjualan", "judul Instruksi persis")
cek(ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT",
    "subjudul Instruksi persis (tanpa kata Contoh)")
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek(info.get("Kode tantangan") == "U-24", "info Kode = U-24")
cek(info.get("Tingkat") == "Sulit", "info Tingkat = Sulit")
cek(info.get("Pemberi") == "Rina", "info Pemberi = Rina")
cek(info.get("Jenis") == "Keuangan & Anggaran — studi kasus omnichannel", "info Jenis persis")
cek(info.get("Hadiah") == "10.000 koin  (tanpa XP — XP hanya dari tugas harian)", "info Hadiah persis")
cek(info.get("Syarat lulus") == "Skor ≥ 80", "info Syarat lulus = Skor ≥ 80")
cek(info.get("Perkiraan") == "Margin dihitung dari harga jual, bukan dari HPP — kesalahan paling umum di kasus ini.",
    "info Perkiraan persis")

# Contoh rumus di Instruksi: harus ada persis, petik lurus (pelajaran M-18).
teks_instruksi = "\n".join(
    str(c.value) for row in ws.iter_rows() for c in row if isinstance(c.value, str))
contoh_rumus = [
    "=C5/(1-0%-20%)",
    "=C5/(1-8%-20%)",
    "=C5/(1-25%-20%)",
    '=IF(D5<E5,"Di bawah minimum","OK")',
    '=IF(D5<F5,"Di bawah minimum","OK")',
    '=IF(D5<G5,"Di bawah minimum","OK")',
    '=COUNTIF(H5:H16,"Di bawah minimum")',
    '=COUNTIF(I5:I16,"Di bawah minimum")',
    '=COUNTIF(J5:J16,"Di bawah minimum")',
]
for rumus in contoh_rumus:
    cek(rumus in teks_instruksi, f"contoh rumus ada persis: {rumus}")
# Tidak ada petik keriting di dalam contoh rumus mana pun. Hanya string rumus
# sungguhan yang diperiksa (=IF(, =COUNTIF(, =C5/...) — petik keriting di
# PROSA penjelas (mis. = "Di bawah minimum") tidak masalah (pelajaran M-18).
for m in re.finditer(r"=(?:IF\(|COUNTIF\(|C\d+/)[^;\n]*", teks_instruksi):
    cek("“" not in m.group(0) and "”" not in m.group(0),
        f"contoh rumus tanpa petik keriting: {m.group(0)[:60]}")
# Rumus yang salah (perkalian HPP) tidak pernah muncul sebagai contoh rumus:
# tidak ada satu pun contoh rumus (baris diawali "=") yang memakai "*".
cek(all("*" not in m.group(0)
        for m in re.finditer(r"=[^\n]*", teks_instruksi)),
    "tidak ada contoh rumus yang memakai perkalian (rumus salah HPP x (1 + potongan + margin))")

print("== Sheet Harga per Kanal: data ==")
ds = wb["Harga per Kanal"]
header = [ds.cell(row=4, column=c).value for c in range(1, 11)]
cek(header == ["No", "Produk", "HPP per Unit (Rp)", "Harga Jual Saat Ini (Rp)",
               "Harga Min Toko Sendiri (Rp)", "Harga Min Marketplace (Rp)",
               "Harga Min Reseller (Rp)", "Status Toko", "Status Marketplace",
               "Status Reseller"], f"header baris 4 persis (dapat {header})")
nama = [ds.cell(row=r, column=2).value for r in range(5, 17)]
cek(len(nama) == 12 and len(set(nama)) == 12, "tepat 12 baris produk, nama unik")
hpp = [ds.cell(row=r, column=3).value for r in range(5, 17)]
harga = [ds.cell(row=r, column=4).value for r in range(5, 17)]
cek(all(isinstance(v, int) and v % 100 == 0 for v in hpp), "HPP bilangan bulat kelipatan 100")
cek(all(isinstance(v, int) and v % 100 == 0 for v in harga), "Harga Jual bilangan bulat kelipatan 100")
cek(all(v % 9900 == 0 for v in hpp), "HPP kelipatan 9.900 (5 x 1.980)")

print("== Sel jawaban kuning ==")
kuning = [(c.row, c.column) for row in ds.iter_rows()
          for c in row if c.fill.fgColor.rgb == YELLOW]
cek(len(kuning) == 75, f"75 sel kuning (72 tabel + 3 Rekap), dapat {len(kuning)}")
cek(all(ds.cell(row=r, column=c).value is None for r, c in kuning),
    "semua sel kuning kosong")
tabel_kuning = {(r, c) for r, c in kuning if 5 <= r <= 16}
cek(tabel_kuning == {(r, c) for r in range(5, 17) for c in range(5, 11)},
    "sel kuning tabel tepat di E5:J16")
rekap_kuning = {(r, c) for r, c in kuning if r >= 19}
cek(rekap_kuning == {(19, 8), (20, 9), (21, 10)},
    "sel kuning Rekap tepat di H19, I20, J21")
# Format angka sel jawaban uang (kolom Harga Min E-G + sel Rekap).
uang_kuning = [(r, c) for r, c in kuning
               if (5 <= r <= 16 and c in (5, 6, 7)) or (r, c) in rekap_kuning]
cek(all(ds.cell(row=r, column=c).number_format == "#,##0" for r, c in uang_kuning),
    "sel jawaban uang berformat #,##0")
# Tidak ada sel kosong lain di sheet data (kecuali pengikut merge, baris
# pemisah 17, dan kolom Status yang bukan kolom jawaban di baris Rekap —
# tiap baris Rekap jawabannya di satu kolom Status saja, seperti pola U-12).
rekap_bukan_jawaban = {(r, c) for r in (19, 20, 21) for c in (8, 9, 10)
                       } - rekap_kuning
pengikut_merge = set()
for mr in ds.merged_cells.ranges:
    for r in range(mr.min_row, mr.max_row + 1):
        for c in range(mr.min_col, mr.max_col + 1):
            if (r, c) != (mr.min_row, mr.min_col):
                pengikut_merge.add((r, c))
kosong_lain = []
for row in ds.iter_rows(min_row=1, max_row=21, max_col=10):
    for c in row:
        if c.value is None and (c.row, c.column) not in kuning \
                and (c.row, c.column) not in pengikut_merge and c.row != 17 \
                and (c.row, c.column) not in rekap_bukan_jawaban:
            kosong_lain.append((c.row, c.column))
cek(not kosong_lain, f"tidak ada sel kosong lain di sheet data (dapat {kosong_lain})")
cek(ds["A18"].value == "Rekap — Produk di Bawah Harga Minimum per Kanal",
    "heading Rekap persis")
cek(ds["A19"].value == "Jumlah Produk Di Bawah Minimum — Toko Sendiri", "label Rekap Toko persis")
cek(ds["A20"].value == "Jumlah Produk Di Bawah Minimum — Marketplace", "label Rekap Marketplace persis")
cek(ds["A21"].value == "Jumlah Produk Di Bawah Minimum — Reseller", "label Rekap Reseller persis")

print("== Hitungan independen vs meta.json ==")
di_bawah = {"toko": 0, "marketplace": 0, "reseller": 0}
ok_ketiga = 0
bawah_ketiga = 0
for i in range(12):
    mt = Fraction(hpp[i]) * Fraction(5, 4)
    mm = Fraction(hpp[i]) * Fraction(25, 18)
    mr = Fraction(hpp[i]) * Fraction(20, 11)
    cek(mt.denominator == 1 and mm.denominator == 1 and mr.denominator == 1,
        f"{nama[i]}: ketiga Harga Min bilangan bulat")
    cek(harga[i] not in (mt, mm, mr), f"{nama[i]}: harga jual tidak sama dengan Harga Min mana pun")
    status = ["Di bawah minimum" if harga[i] < m else "OK" for m in (mt, mm, mr)]
    for s, kunci in zip(status, ("toko", "marketplace", "reseller")):
        if s == "Di bawah minimum":
            di_bawah[kunci] += 1
    ok_ketiga += all(s == "OK" for s in status)
    bawah_ketiga += all(s == "Di bawah minimum" for s in status)
    e = meta["produk_harapan"][i]
    cek(e == {"produk": nama[i], "hpp": hpp[i], "harga_jual": harga[i],
              "harga_min_toko": int(mt), "harga_min_marketplace": int(mm),
              "harga_min_reseller": int(mr), "status_toko": status[0],
              "status_marketplace": status[1], "status_reseller": status[2]},
        f"{nama[i]}: produk_harapan == hitungan independen")
cek(di_bawah["toko"] >= 1, f"di bawah minimum Toko >= 1 (dapat {di_bawah['toko']})")
cek(di_bawah["marketplace"] >= 2, f"di bawah minimum Marketplace >= 2 (dapat {di_bawah['marketplace']})")
cek(di_bawah["reseller"] >= 2, f"di bawah minimum Reseller >= 2 (dapat {di_bawah['reseller']})")
cek(ok_ketiga >= 1, f"produk OK ketiga kanal >= 1 (dapat {ok_ketiga})")
cek(bawah_ketiga >= 1, f"produk di bawah minimum ketiga kanal >= 1 (dapat {bawah_ketiga})")
cek(meta["di_bawah_minimum"] == di_bawah,
    f"di_bawah_minimum meta == hitungan independen ({di_bawah})")

print("== Meta + template ==")
cek(meta["kode_tantangan"] == "U-24", "meta kode_tantangan = U-24")
cek(meta["tingkat"] == "Sulit", "meta tingkat = Sulit")
cek(meta["hadiah_koin"] == 10000, "meta hadiah_koin = 10000")
cek(meta["skor_minimum"] == 80, "meta skor_minimum = 80")
cek(meta["sheets"] == ["Instruksi", "Harga per Kanal"], "meta sheets persis")
cek(meta["slug"] == "tantangan-sulit-u-24-office-quest", "meta slug persis")
n_rumus = sum(1 for wsn in wb.sheetnames for row in wb[wsn].iter_rows()
              for c in row if isinstance(c.value, str) and c.value.startswith("="))
cek(n_rumus == 0, f"template 0 rumus terisi (dapat {n_rumus})")

print(f"\n{n_cek[0] - len(fails)}/{n_cek[0]} cek lolos")
if fails:
    print("GAGAL:")
    for f in fails:
        print(" -", f)
    sys.exit(1)
print("SEMUA CEK LOLOS")
