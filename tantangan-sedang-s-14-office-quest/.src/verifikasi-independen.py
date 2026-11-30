#!/usr/bin/env python3
"""Verifikasi independen S-14: baca ulang .xlsx, hitung jawaban dari file,
bandingkan dengan meta.json. Bukan salinan generator."""
import json
import os
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sedang-s-14-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

ok = []
fail = []

def cek(nama, kond):
    (ok if kond else fail).append(nama)
    print(("LOLOS " if kond else "GAGAL ") + nama)

wb = load_workbook(XLSX)
cek("tepat 6 sheet", wb.sheetnames == ["Instruksi", "Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4", "Rekap Bulanan"])

ins = wb["Instruksi"]
cek("judul Instruksi", ins["A1"].value == "S-14 — Lembur Akhir Bulan: Empat Minggu Jadi Satu")
cek("subjudul Instruksi", ins["A2"].value == "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT")
cek("subjudul tanpa kata Contoh", "Contoh" not in (ins["A2"].value or ""))
info = [(ins.cell(row=r, column=1).value, ins.cell(row=r, column=3).value) for r in range(4, 11)]
cek("7 baris info persis", info == [
    ("Kode tantangan", "S-14"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Lembur / Rekap & Laporan"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Penutup tema lembur di tingkat Sedang; pekerjaan lintas sheet pertama yang serius."),
])
teks_instruksi = "\n".join(str(c.value) for row in ins.iter_rows() for c in row if isinstance(c.value, str))
cek("Instruksi menyebut urutan cabang berbeda", "urutan cabang BERBEDA" in teks_instruksi)
cek("Instruksi menyebut jangan jumlah baris per baris", "jangan menjumlahkan baris per baris" in teks_instruksi)
rumus_contoh = "=SUMIF('Minggu 1'!$A$5:$A$9,$A5,'Minggu 1'!$B$5:$B$9)+SUMIF('Minggu 2'!$A$5:$A$9,$A5,'Minggu 2'!$B$5:$B$9)+SUMIF('Minggu 3'!$A$5:$A$9,$A5,'Minggu 3'!$B$5:$B$9)+SUMIF('Minggu 4'!$A$5:$A$9,$A5,'Minggu 4'!$B$5:$B$9)"
cek("contoh SUMIF ada dan sesuai sel nyata", rumus_contoh in teks_instruksi)
cek("contoh rumus tanpa petik keriting", "\u201c" not in rumus_contoh and "\u201d" not in rumus_contoh)
cek("contoh =SUM(B5:B9) ada", "=SUM(B5:B9)" in teks_instruksi)

CABANG = {"Jakarta Pusat", "Jakarta Selatan", "Bandung", "Surabaya", "Medan"}
data = {}
urutan = []
for m in ("Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4"):
    ws = wb[m]
    cek(f"header {m} persis", [ws.cell(row=4, column=c).value for c in (1, 2)] == ["Cabang", "Penjualan (Rp)"])
    baris = [(ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value) for r in range(5, 10)]
    cek(f"{m} tepat 5 baris", len(baris) == 5)
    cek(f"{m} kelima cabang ada", {b[0] for b in baris} == CABANG)
    cek(f"{m} Penjualan kelipatan 10.000, 500rb-5jt",
        all(isinstance(b[1], int) and 500000 <= b[1] <= 5000000 and b[1] % 10000 == 0 for b in baris))
    data[m] = dict(baris)
    urutan.append(tuple(b[0] for b in baris))
cek("urutan cabang berbeda antar sheet (keempatnya beda)", len(set(urutan)) == 4)

rk = wb["Rekap Bulanan"]
cek("header Rekap Bulanan persis", [rk.cell(row=4, column=c).value for c in (1, 2)] == ["Cabang", "Total Bulanan (Rp)"])
cek("Rekap Bulanan urutan abjad", [rk.cell(row=r, column=1).value for r in range(5, 10)] ==
    ["Bandung", "Jakarta Pusat", "Jakarta Selatan", "Medan", "Surabaya"])
cek("sel Total Bulanan kosong + kuning", all(
    rk.cell(row=r, column=2).value is None and rk.cell(row=r, column=2).fill.fgColor.rgb == "00FFF3B0"
    for r in range(5, 10)))
cek("baris 10 pemisah kosong", all(rk.cell(row=10, column=c).value is None for c in (1, 2)))
cek("heading Rekap baris 11", rk.cell(row=11, column=1).value == "Rekap — Total Bulanan")
cek("label Total Bulanan Keseluruhan baris 12", rk.cell(row=12, column=1).value == "Total Bulanan Keseluruhan")
cek("sel Total Bulanan Keseluruhan kosong + kuning",
    rk.cell(row=12, column=2).value is None and rk.cell(row=12, column=2).fill.fgColor.rgb == "00FFF3B0")

# Tidak ada sel kosong lain: sel kosong yang diizinkan = pasangan merge
# (semua sel di dalam merged range kecuali pojok kiri atas), baris pemisah
# kosong, dan sel jawaban kuning yang memang harus kosong.
def kosong_di_luar_merge(ws, kosong_boleh):
    boleh = set(kosong_boleh)
    for rng in ws.merged_cells.ranges:
        for row in ws[rng.coord]:
            for c in row:
                if (c.row, c.column) != (rng.min_row, rng.min_col):
                    boleh.add((c.row, c.column))
    out = []
    for row in ws.iter_rows():
        for c in row:
            if c.value is None and (c.row, c.column) not in boleh:
                out.append(c.coordinate)
    return out

# Instruksi: baris pemisah kosong 3, 11, 15, 20.
boleh_ins = {(r, c) for r in (3, 11, 15, 20) for c in range(1, 7)}
cek("Instruksi: tidak ada sel kosong lain", kosong_di_luar_merge(ins, boleh_ins) == [])
# Rekap: baris 10 pemisah + sel jawaban kuning B5:B9, B12.
boleh_rk = {(10, 1), (10, 2)} | {(r, 2) for r in range(5, 10)} | {(12, 2)}
cek("Rekap: tidak ada sel kosong lain", kosong_di_luar_merge(rk, boleh_rk) == [])
for m in ("Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4"):
    ws = wb[m]
    cek(f"{m}: tidak ada sel kosong lain", kosong_di_luar_merge(ws, set()) == [])

# Hitung jawaban independen dari file.
total = {c: sum(data[m][c] for m in data) for c in CABANG}
cek("total bulanan per cabang semua berbeda", len(set(total.values())) == 5)
grand = sum(total.values())
meta = json.load(open(META, encoding="utf-8"))
harapan = {e["cabang"]: e["total_bulanan"] for e in meta["total_bulanan_harapan"]}
cek("meta total_bulanan_harapan sama persis", harapan == total)
cek("meta total_bulanan_keseluruhan sama persis", meta["total_bulanan_keseluruhan"] == grand)
cek("meta kode/tingkat/hadiah/skor/sheets/slug",
    (meta["kode_tantangan"], meta["tingkat"], meta["hadiah_koin"], meta["skor_minimum"],
     meta["sheets"], meta["slug"]) ==
    ("S-14", "Sedang", 2500, 70,
     ["Instruksi", "Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4", "Rekap Bulanan"],
     "tantangan-sedang-s-14-office-quest"))
n_rumus = sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row
              if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi", n_rumus == 0)

print(f"\nTotal per cabang: {total}")
print(f"Total keseluruhan: {grand}")
print(f"\n{len(ok)} lolos, {len(fail)} gagal: {fail}")
raise SystemExit(1 if fail else 0)
