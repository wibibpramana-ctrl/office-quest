#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Ekstra Sulit X-03 Office Quest.

Membaca .xlsx dari disk, menghitung ulang jawaban harapan dengan Fraction
dari data di file (bukan salinan generator), lalu membandingkannya dengan
meta.json. Keluar dengan kode 1 bila ada cek yang gagal.
"""
import json
import os
import sys
from fractions import Fraction

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-03-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

YELLOW = "00FFF3B0"

fails = []
checks = 0


def cek(kondisi, pesan):
    global checks
    checks += 1
    if kondisi:
        print(f"  OK   {pesan}")
    else:
        print(f"  GAGAL {pesan}")
        fails.append(pesan)


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== struktur ==")
cek(wb.sheetnames == ["Instruksi", "Neraca & Laba Rugi", "Arus Kas"],
    f"tepat 3 sheet dengan nama benar: {wb.sheetnames}")

ws = wb["Instruksi"]
cek(ws["A1"].value == "X-03 — Rekonstruksi Laporan Arus Kas Metode Tidak Langsung",
    "judul Instruksi persis")
cek(ws["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    "subjudul persis (tanpa kata Contoh)")
info = [(ws.cell(row=r, column=1).value, ws.cell(row=r, column=3).value)
        for r in range(4, 11)]
info_diharapkan = [
    ("Kode tantangan", "X-03"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Rina"),
    ("Jenis", "Studi Kasus — Laporan Arus Kas"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 85"),
    ("Perkiraan", "Tanda plus-minus perubahan modal kerja adalah bagian yang paling sering terbalik."),
]
cek(info == info_diharapkan, "7 baris info persis")
teks_instruksi = "\n".join(str(c.value) for row in ws.iter_rows()
                           for c in row if isinstance(c.value, str))
contoh_rumus = [
    "='Neraca & Laba Rugi'!B26",
    "='Neraca & Laba Rugi'!B25",
    "=-5000000",
    "='Neraca & Laba Rugi'!B8-'Neraca & Laba Rugi'!C8",
    "='Neraca & Laba Rugi'!B9-'Neraca & Laba Rugi'!C9",
    "='Neraca & Laba Rugi'!C13-'Neraca & Laba Rugi'!B13",
    "=SUM(B6:B11)",
    "=-('Neraca & Laba Rugi'!C10-'Neraca & Laba Rugi'!B10+40000000)",
    "=35000000",
    "=SUM(B15:B16)",
    "='Neraca & Laba Rugi'!C14-'Neraca & Laba Rugi'!B14",
    "=-('Neraca & Laba Rugi'!B16+'Neraca & Laba Rugi'!B26-'Neraca & Laba Rugi'!C16)",
    "=SUM(B20:B21)",
    "=B12+B17+B22",
    "=B25+B26",
    "=B27-B28",
]
for contoh in contoh_rumus:
    cek(contoh in teks_instruksi, f"contoh rumus ada persis: {contoh}")
    keriting = contoh.replace("'", "\u2019").replace("'", "\u2018")
    cek(keriting not in teks_instruksi or keriting == contoh,
        f"rumus {contoh} memakai petik lurus")
cek("40.000.000" in teks_instruksi and "35.000.000" in teks_instruksi
    and "30.000.000" in teks_instruksi and "5.000.000" in teks_instruksi,
    "informasi tambahan penjualan aset ada (harga pokok 40jt, nilai buku 30jt, harga jual 35jt, laba 5jt)")
cek(meta["kode_tantangan"] == "X-03" and meta["tingkat"] == "Ekstra Sulit"
    and meta["hadiah_koin"] == 15000 and meta["skor_minimum"] == 85
    and meta["sheets"] == ["Instruksi", "Neraca & Laba Rugi", "Arus Kas"]
    and meta["slug"] == "tantangan-ekstra-sulit-x-03-office-quest",
    "meta kode/tingkat/hadiah 15.000/skor 85/sheets/slug benar")

print("== sheet Neraca & Laba Rugi ==")
ds = wb["Neraca & Laba Rugi"]
cek([ds.cell(row=6, column=c).value for c in range(1, 4)]
    == ["Pos", "31 Des 2025 (Rp)", "31 Des 2026 (Rp)"], "header Neraca persis")
neraca = {}
for r in range(7, 18):
    label = ds.cell(row=r, column=1).value
    neraca[label] = (ds.cell(row=r, column=2).value, ds.cell(row=r, column=3).value)
cek(neraca["Kas"] == (80_000_000, 60_000_000), "Kas 80jt -> 60jt")
cek(neraca["Piutang Usaha"] == (120_000_000, 160_000_000), "Piutang 120jt -> 160jt (naik)")
cek(neraca["Persediaan"] == (150_000_000, 130_000_000), "Persediaan 150jt -> 130jt (turun)")
cek(neraca["Aset Tetap"] == (600_000_000, 680_000_000), "Aset Tetap 600jt -> 680jt")
cek(neraca["Akumulasi Depresiasi"] == (-180_000_000, -200_000_000),
    "Akumulasi Depresiasi -180jt -> -200jt (negatif)")
cek(neraca["Total Aktiva"] == (770_000_000, 830_000_000), "Total Aktiva 770jt / 830jt")
cek(neraca["Utang Usaha"] == (90_000_000, 110_000_000), "Utang Usaha 90jt -> 110jt (naik)")
cek(neraca["Utang Bank"] == (200_000_000, 150_000_000), "Utang Bank 200jt -> 150jt")
cek(neraca["Modal Saham"] == (300_000_000, 300_000_000), "Modal Saham tetap 300jt")
cek(neraca["Laba Ditahan"] == (180_000_000, 270_000_000), "Laba Ditahan 180jt -> 270jt")
cek(neraca["Total Pasiva"] == (770_000_000, 830_000_000), "Total Pasiva 770jt / 830jt")
akt25 = sum(v[0] for k, v in neraca.items()
            if k in ("Kas", "Piutang Usaha", "Persediaan", "Aset Tetap", "Akumulasi Depresiasi"))
pas25 = sum(v[0] for k, v in neraca.items()
            if k in ("Utang Usaha", "Utang Bank", "Modal Saham", "Laba Ditahan"))
akt26 = sum(v[1] for k, v in neraca.items()
            if k in ("Kas", "Piutang Usaha", "Persediaan", "Aset Tetap", "Akumulasi Depresiasi"))
pas26 = sum(v[1] for k, v in neraca.items()
            if k in ("Utang Usaha", "Utang Bank", "Modal Saham", "Laba Ditahan"))
cek(akt25 == pas25 == 770_000_000, "neraca 2025 balance (770jt)")
cek(akt26 == pas26 == 830_000_000, "neraca 2026 balance (830jt)")
cek(neraca["Total Aktiva"] == (akt25, akt26), "Total Aktiva = jumlah komponennya")
cek(neraca["Total Pasiva"] == (pas25, pas26), "Total Pasiva = jumlah komponennya")
lr = {}
for r in range(21, 27):
    lr[ds.cell(row=r, column=1).value.strip()] = ds.cell(row=r, column=2).value
cek(lr["Penjualan"] == 900_000_000, "Penjualan 900jt")
cek(lr["Harga Pokok Penjualan"] == 540_000_000, "HPP 540jt")
cek(lr["Laba Kotor"] == 360_000_000, "Laba Kotor 360jt = 900 - 540")
cek(lr["Beban Operasi"] == 210_000_000, "Beban Operasi 210jt")
cek(lr["di antaranya: Beban Depresiasi"] == 30_000_000, "Beban Depresiasi 30jt (rincian)")
cek(lr["Laba Bersih"] == 150_000_000, "Laba Bersih 150jt = 360 - 210")
semua_nilai = [v for pair in neraca.values() for v in pair] + list(lr.values())
cek(all(isinstance(v, int) and v % 1_000_000 == 0 for v in semua_nilai),
    "semua nilai neraca + laba rugi kelipatan 1.000.000")

print("== sheet Arus Kas ==")
ak = wb["Arus Kas"]
cek([ak.cell(row=4, column=c).value for c in range(1, 3)] == ["Uraian", "Jumlah (Rp)"],
    "header Arus Kas persis")
label_baris = {}
for r in range(5, 30):
    v = ak.cell(row=r, column=1).value
    if v is not None:
        label_baris[v] = r
cek(label_baris["Arus Kas Operasi"] == 12, "baris total Operasi = 12")
cek(label_baris["Arus Kas Investasi"] == 17, "baris total Investasi = 17")
cek(label_baris["Arus Kas Pendanaan"] == 22, "baris total Pendanaan = 22")
cek(label_baris["Kas Awal (1 Jan 2026)"] == 25, "baris Kas Awal = 25")
cek(label_baris["Selisih (Kas Akhir - Kas di Neraca)"] == 29, "baris Selisih = 29")
cek(ak.cell(row=25, column=2).value == 80_000_000, "Kas Awal terisi 80jt (bukan jawaban)")
cek(ak.cell(row=28, column=2).value == 60_000_000, "Kas di Neraca terisi 60jt (bukan jawaban)")
cek(ak.cell(row=25, column=2).fill.fgColor.rgb != YELLOW, "Kas Awal tidak kuning")
cek(ak.cell(row=28, column=2).fill.fgColor.rgb != YELLOW, "Kas di Neraca tidak kuning")
kuning = [(c.row, c.column) for row in ak.iter_rows() for c in row
          if c.fill.fgColor.rgb == YELLOW]
kuning_diharapkan = ([(r, 2) for r in range(6, 13)] + [(r, 2) for r in range(15, 18)]
                     + [(r, 2) for r in range(20, 23)] + [(26, 2), (27, 2), (29, 2)])
cek(sorted(kuning) == sorted(kuning_diharapkan),
    f"tepat 16 sel jawaban kuning di baris yang benar: {len(kuning)} sel")
cek(all(ak.cell(row=r, column=c).value is None for r, c in kuning),
    "semua 16 sel jawaban kuning kosong")
# Tidak ada sel kosong lain: sel kosong yang diizinkan = pengikut merge
# (judul/subjudul/note + heading blok) dan baris pemisah 13, 18, 23.
pengikut_merge = set()
for mr in ak.merged_cells.ranges:
    for r in range(mr.min_row, mr.max_row + 1):
        for c in range(mr.min_col, mr.max_col + 1):
            if (r, c) != (mr.min_row, mr.min_col):
                pengikut_merge.add((r, c))
kosong_lain = []
for row in ak.iter_rows(min_row=1, max_row=29, max_col=2):
    for c in row:
        if c.value is None and (c.row, c.column) not in pengikut_merge \
                and c.row not in (13, 18, 23) \
                and c.fill.fgColor.rgb != YELLOW:
            kosong_lain.append((c.row, c.column))
cek(kosong_lain == [], f"tidak ada sel kosong lain di Arus Kas: {kosong_lain}")
n_formula = 0
for wsn in wb.sheetnames:
    for row in wb[wsn].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_formula += 1
cek(n_formula == 0, "0 rumus terisi di template")

print("== hitung ulang independen dari data di file ==")
n25 = {k: v[0] for k, v in neraca.items()}
n26 = {k: v[1] for k, v in neraca.items()}
lb = lr["Laba Bersih"]
dep = lr["di antaranya: Beban Depresiasi"]
laba_jual = Fraction(35_000_000 - 30_000_000)  # harga jual - nilai buku
pembelian = Fraction(n26["Aset Tetap"] - n25["Aset Tetap"] + 40_000_000)
cek(pembelian == 120_000_000, "pembelian aset = 680-600+40 = 120jt")
cek(Fraction(-n26["Akumulasi Depresiasi"])
    == Fraction(-n25["Akumulasi Depresiasi"]) + dep - 10_000_000,
    "akumulasi depresiasi konsisten (180+30-10=200)")
dividen = Fraction(n25["Laba Ditahan"] + lb - n26["Laba Ditahan"])
cek(dividen == 60_000_000, "dividen = 180+150-270 = 60jt")
d_piu = Fraction(n26["Piutang Usaha"] - n25["Piutang Usaha"])
d_per = Fraction(n26["Persediaan"] - n25["Persediaan"])
d_utg = Fraction(n26["Utang Usaha"] - n25["Utang Usaha"])
cek(d_piu == 40_000_000 and d_per == -20_000_000 and d_utg == 20_000_000,
    "perubahan modal kerja: piutang +40jt, persediaan -20jt, utang +20jt")
cek(any(x > 0 for x in (d_piu, d_per, d_utg)) and any(x < 0 for x in (d_piu, d_per, d_utg)),
    "perubahan modal kerja campuran naik dan turun")
hitung = {
    "Laba Bersih": Fraction(lb),
    "Beban Depresiasi": Fraction(dep),
    "Laba Penjualan Aset": -laba_jual,
    "Perubahan Piutang Usaha": -d_piu,
    "Perubahan Persediaan": -d_per,
    "Perubahan Utang Usaha": d_utg,
}
hitung["Arus Kas Operasi"] = sum(hitung.values())
hitung["Pembelian Aset Tetap"] = -pembelian
hitung["Penjualan Aset Tetap"] = Fraction(35_000_000)
hitung["Arus Kas Investasi"] = hitung["Pembelian Aset Tetap"] + hitung["Penjualan Aset Tetap"]
hitung["Pinjaman Baru / (Pelunasan) Utang Bank"] = Fraction(n26["Utang Bank"] - n25["Utang Bank"])
hitung["Pembayaran Dividen"] = -dividen
hitung["Arus Kas Pendanaan"] = (hitung["Pinjaman Baru / (Pelunasan) Utang Bank"]
                                + hitung["Pembayaran Dividen"])
hitung["Kenaikan (Penurunan) Kas Bersih"] = (hitung["Arus Kas Operasi"]
                                             + hitung["Arus Kas Investasi"]
                                             + hitung["Arus Kas Pendanaan"])
hitung["Kas Akhir (31 Des 2026)"] = Fraction(n25["Kas"]) + hitung["Kenaikan (Penurunan) Kas Bersih"]
hitung["Selisih (Kas Akhir - Kas di Neraca)"] = (hitung["Kas Akhir (31 Des 2026)"]
                                                 - Fraction(n26["Kas"]))
cek(hitung["Arus Kas Operasi"] == 175_000_000, "CFO independen = 175jt")
cek(hitung["Arus Kas Investasi"] == -85_000_000, "CFI independen = -85jt")
cek(hitung["Arus Kas Pendanaan"] == -110_000_000, "CFF independen = -110jt")
cek(hitung["Arus Kas Operasi"] != 0 and hitung["Arus Kas Investasi"] != 0
    and hitung["Arus Kas Pendanaan"] != 0, "ketiga bagian arus kas bukan nol")
cek(hitung["Kas Akhir (31 Des 2026)"] == 60_000_000, "kas akhir independen = 60jt")
cek(hitung["Selisih (Kas Akhir - Kas di Neraca)"] == 0,
    "selisih independen = 0 (kas akhir = kas neraca)")
harapan = {e["uraian"]: e["nilai"] for e in meta["arus_kas_harapan"]}
cek(len(meta["arus_kas_harapan"]) == 16, "arus_kas_harapan berisi 16 baris")
for uraian, nilai in hitung.items():
    cek(harapan.get(uraian) == int(nilai),
        f"meta {uraian} = {harapan.get(uraian)} (independen {int(nilai)})")
cek(meta["kas_akhir"] == 60_000_000, "meta kas_akhir = 60jt")
cek(meta["kas_neraca"] == 60_000_000, "meta kas_neraca = 60jt")
cek(meta["selisih"] == 0, "meta selisih = 0")
cek(meta["arus_kas_operasional"] == 175_000_000, "meta CFO = 175jt")
cek(meta["arus_kas_investasi"] == -85_000_000, "meta CFI = -85jt")
cek(meta["arus_kas_pendanaan"] == -110_000_000, "meta CFF = -110jt")

print(f"\n{checks} cek, {len(fails)} gagal")
if fails:
    print("GAGAL:")
    for f in fails:
        print(" -", f)
    sys.exit(1)
print("SEMUA LOLOS")
