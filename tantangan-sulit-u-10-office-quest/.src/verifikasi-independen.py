#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-10 Office Quest (xlsx).

Membaca file .xlsx dari disk dan menghitung ulang SEMUA jawaban harapan
dari data di file (bukan dari generator), lalu membandingkan dengan
meta.json. Memakai Fraction supaya tidak ada artefak float.
"""
import json
import os
from fractions import Fraction
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-10-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

CABANG = ["Jakarta Pusat", "Jakarta Selatan", "Bandung", "Surabaya", "Medan"]
BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni",
         "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
SHEETS_HARAPAN = ["Instruksi"] + BULAN + ["Laporan Tahunan"]

lolos = 0
gagal = 0


def cek(nama, kondisi, detail=""):
    global lolos, gagal
    if kondisi:
        lolos += 1
        print(f"  LULUS  {nama}")
    else:
        gagal += 1
        print(f"  GAGAL  {nama} {detail}")


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== 1. Struktur file ==")
cek("tepat 14 sheet", len(wb.sheetnames) == 14, str(wb.sheetnames))
cek("nama + urutan sheet benar", wb.sheetnames == SHEETS_HARAPAN, str(wb.sheetnames))
cek("tidak ada grafik di file mana pun",
    all(len(getattr(ws, "_charts", [])) == 0 for ws in wb.worksheets))
n_formula = sum(
    1 for ws in wb.worksheets for row in ws.iter_rows() for c in row
    if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi di template", n_formula == 0, f"ada {n_formula}")

print("== 2. Sheet Instruksi ==")
ws = wb["Instruksi"]
cek("judul Instruksi persis",
    ws.cell(row=1, column=1).value == "U-10 — Lembur Legendaris: Laporan Tahunan untuk Direktur")
cek("subjudul persis (Status: DRAFT, tanpa kata Contoh)",
    ws.cell(row=2, column=1).value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT")
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info persis", info == {
    "Kode tantangan": "U-10",
    "Tingkat": "Sulit",
    "Pemberi": "Pak Bima",
    "Jenis": "Lembur / Rekap & Laporan",
    "Hadiah": "10.000 koin + EKS-09 Blazer Eksekutif Navy  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 80, termasuk grafik yang benar datanya",
    "Perkiraan": "Menggabungkan hampir semua keterampilan tingkat Mudah dan Sedang.",
}, str(info))
teks_instruksi = "\n".join(
    str(ws.cell(row=r, column=1).value or "") for r in range(1, ws.max_row + 1))
rumus_contoh = [
    "=SUM(Januari:Desember!B5)",
    "=SUM(Januari:Desember!C5)",
    "=B6-C6",
    "=SUM(Januari!B5:B9)",
    "=SUM(Januari!C5:C9)",
    "=B14-C14",
    "=(SUM(D20:D25)-SUM(D14:D19))/SUM(D14:D19)",
]
for rc in rumus_contoh:
    cek(f"contoh rumus ada persis: {rc}", rc in teks_instruksi)
    cek(f"petik lurus di rumus {rc}",
        not any(q in rc for q in ("\u201c", "\u201d")))
cek("Instruksi menyebut grafik dinilai",
    "dinilai angka DAN grafiknya" in teks_instruksi)
cek("Instruksi menyebut susunan sheet identik",
    "susunan yang SAMA" in teks_instruksi)

print("== 3. 12 sheet bulanan ==")
penj = []
biaya = []
for nama in BULAN:
    ds = wb[nama]
    cek(f"{nama}: header persis",
        [ds.cell(row=4, column=c).value for c in range(1, 4)] ==
        ["Cabang", "Penjualan (Rp)", "Biaya (Rp)"])
    cek(f"{nama}: 5 cabang urutan sama",
        [ds.cell(row=r, column=1).value for r in range(5, 10)] == CABANG)
    p = [ds.cell(row=r, column=2).value for r in range(5, 10)]
    c = [ds.cell(row=r, column=3).value for r in range(5, 10)]
    cek(f"{nama}: penjualan kelipatan 100rb, 5-30 jt",
        all(isinstance(v, int) and v % 100000 == 0 and 5000000 <= v <= 30000000 for v in p),
        str(p))
    cek(f"{nama}: biaya kelipatan 100rb, 3-20 jt",
        all(isinstance(v, int) and v % 100000 == 0 and 3000000 <= v <= 20000000 for v in c),
        str(c))
    cek(f"{nama}: penjualan > biaya tiap baris",
        all(pv > cv for pv, cv in zip(p, c)))
    penj.append(p)
    biaya.append(c)

print("== 4. Sheet Laporan Tahunan ==")
lt = wb["Laporan Tahunan"]
cek("header blok cabang persis",
    [lt.cell(row=5, column=c).value for c in range(1, 5)] ==
    ["Cabang", "Total Penjualan (Rp)", "Total Biaya (Rp)", "Laba (Rp)"])
cek("header blok laba per bulan persis",
    [lt.cell(row=13, column=c).value for c in range(1, 5)] ==
    ["Bulan", "Total Penjualan (Rp)", "Total Biaya (Rp)", "Laba (Rp)"])
cek("5 baris cabang urutan sama",
    [lt.cell(row=r, column=1).value for r in range(6, 11)] == CABANG)
cek("12 baris bulan urutan benar",
    [lt.cell(row=r, column=1).value for r in range(14, 26)] == BULAN)
sel_kuning = []
for (r1, r2) in ((6, 11), (14, 26)):
    for r in range(r1, r2):
        for c in (2, 3, 4):
            sel_kuning.append(lt.cell(row=r, column=c))
for r in (28, 29, 30):
    sel_kuning.append(lt.cell(row=r, column=2))
cek("semua sel jawaban (5+12 blok x3 + 3 ringkasan) kosong + kuning",
    all(c.value is None and c.fill.fgColor.rgb == "00FFF3B0" for c in sel_kuning),
    f"jumlah sel jawaban: {len(sel_kuning)}")
cek("jumlah sel jawaban tepat 54", len(sel_kuning) == 54)
cek("sel Pertumbuhan berformat 0%",
    lt.cell(row=30, column=2).number_format == "0%")
cek("area Grafik ada + berlabel jelas",
    lt.cell(row=32, column=1).value == "Grafik — Laba per Bulan (Januari–Desember)"
    and "GARIS" in str(lt.cell(row=33, column=1).value)
    and "Laba per Bulan — 2026" in str(lt.cell(row=33, column=1).value))
# Tidak ada sel kosong lain (di luar baris pemisah + area grafik + merge).
# Sel kanan merge (A1:D1 dsb.) kosong karena nilainya di sel kiri atas merge.
sel_merge = set()
for mr in lt.merged_cells.ranges:
    for r in range(mr.min_row, mr.max_row + 1):
        for c in range(mr.min_col, mr.max_col + 1):
            if (r, c) != (mr.min_row, mr.min_col):
                sel_merge.add((r, c))
kosong_lain = []
for r in range(1, lt.max_row + 1):
    for c in range(1, 5):
        cell = lt.cell(row=r, column=c)
        if cell.value is None and cell.fill.fgColor.rgb != "00FFF3B0":
            # Baris pemisah (11, 26, 31) dan area grafik (34-44) disengaja.
            if r in (11, 26, 31) or 34 <= r <= 44:
                continue
            # Sel kanan merge (nilai di sel kiri atas) disengaja.
            if (r, c) in sel_merge:
                continue
            kosong_lain.append((r, c))
cek("tidak ada sel kosong lain di Laporan Tahunan",
    not kosong_lain, str(kosong_lain))

print("== 5. Hitungan independen vs meta.json ==")
laba_bulan = [sum(penj[m][b] - biaya[m][b] for b in range(5)) for m in range(12)]
penj_bulan = [sum(penj[m]) for m in range(12)]
biaya_bulan = [sum(biaya[m]) for m in range(12)]
penj_cabang = [sum(penj[m][b] for m in range(12)) for b in range(5)]
biaya_cabang = [sum(biaya[m][b] for m in range(12)) for b in range(5)]
laba_cabang = [penj_cabang[b] - biaya_cabang[b] for b in range(5)]
cek("ke-12 Laba per Bulan berbeda", len(set(laba_bulan)) == 12, str(laba_bulan))
urut = sorted(laba_bulan, reverse=True)
cek("Bulan Terbaik unggul >= 5 jt dari peringkat kedua",
    urut[0] - urut[1] >= 5000000, f"{urut[0]} vs {urut[1]}")
laba_h1, laba_h2 = sum(laba_bulan[:6]), sum(laba_bulan[6:])
pert = Fraction(laba_h2 - laba_h1, laba_h1)
cek("pertumbuhan persen bulat", (pert * 100).denominator == 1, str(pert))
cek("semua Laba Tahunan per Cabang berbeda",
    len(set(laba_cabang)) == 5, str(laba_cabang))
cek("laporan_harapan == hitungan independen",
    meta["laporan_harapan"] == [
        {"cabang": CABANG[b], "total_penjualan": penj_cabang[b],
         "total_biaya": biaya_cabang[b], "laba": laba_cabang[b]}
        for b in range(5)])
cek("laba_per_bulan == hitungan independen",
    meta["laba_per_bulan"] == [
        {"bulan": BULAN[m], "total_penjualan": penj_bulan[m],
         "total_biaya": biaya_bulan[m], "laba": laba_bulan[m]}
        for m in range(12)])
cek("bulan_terbaik == hitungan independen",
    meta["bulan_terbaik"] == {
        "bulan": BULAN[laba_bulan.index(max(laba_bulan))],
        "laba": max(laba_bulan)})
cek("bulan_terburuk == hitungan independen",
    meta["bulan_terburuk"] == {
        "bulan": BULAN[laba_bulan.index(min(laba_bulan))],
        "laba": min(laba_bulan)})
cek("pertumbuhan_paruh_kedua == hitungan independen",
    abs(meta["pertumbuhan_paruh_kedua"] - float(pert)) < 1e-9,
    str(meta["pertumbuhan_paruh_kedua"]))
cek("meta: memerlukan_grafik true", meta.get("memerlukan_grafik") is True)
cek("meta: hadiah_item_eksklusif EKS-09",
    meta.get("hadiah_item_eksklusif") == "EKS-09 Blazer Eksekutif Navy")
cek("meta: kode/tingkat/hadiah/skor/sheets/slug benar",
    meta["kode_tantangan"] == "U-10" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 80
    and meta["sheets"] == SHEETS_HARAPAN
    and meta["slug"] == "tantangan-sulit-u-10-office-quest")

print(f"\nHASIL: {lolos} LULUS, {gagal} GAGAL")
print(f"Laba per bulan: {laba_bulan}")
print(f"Bulan Terbaik: {BULAN[laba_bulan.index(max(laba_bulan))]} {max(laba_bulan)}; "
      f"Bulan Terburuk: {BULAN[laba_bulan.index(min(laba_bulan))]} {min(laba_bulan)}")
print(f"Pertumbuhan: {pert} ({float(pert):.0%}); Laba tahunan tertinggi: "
      f"{CABANG[laba_cabang.index(max(laba_cabang))]} {max(laba_cabang)}")
raise SystemExit(1 if gagal else 0)
