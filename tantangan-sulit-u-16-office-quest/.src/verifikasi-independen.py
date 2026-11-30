#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-16 Office Quest (xlsx).

Membaca file .xlsx dari disk dan menghitung ulang SEMUA jawaban harapan
dari data di file (bukan dari generator), lalu membandingkan dengan
meta.json. Memakai Fraction supaya tidak ada artefak float.
"""
import json
import os
from fractions import Fraction
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-16-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

CABANG = ["Jakarta Pusat", "Bandung", "Surabaya", "Medan", "Jakarta Selatan"]
BULAN = ["Oktober", "November"]
SHEETS_HARAPAN = ["Instruksi", "Jakarta Pusat", "Bandung", "Surabaya",
                  "Medan", "Jakarta Selatan", "Konsolidasi"]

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
cek("tepat 7 sheet", len(wb.sheetnames) == 7, str(wb.sheetnames))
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
    ws.cell(row=1, column=1).value == "U-16 — Konsolidasi Laporan Lima Cabang Retail")
cek("subjudul persis (Status: DRAFT, tanpa kata Contoh)",
    ws.cell(row=2, column=1).value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT")
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info persis", info == {
    "Kode tantangan": "U-16",
    "Tingkat": "Sulit",
    "Pemberi": "Pak Bima",
    "Jenis": "Rekap & Laporan — studi kasus retail",
    "Hadiah": "10.000 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 80",
    "Perkiraan": "Kesulitannya bukan di rumus, tapi di format sumber yang sengaja tidak seragam.",
}, str(info))
teks_instruksi = "\n".join(
    str(ws.cell(row=r, column=1).value or "") for r in range(1, ws.max_row + 1))
rumus_contoh = [
    "=B5/1,11",
    "=-B5",
    "=SUM(B6:F6)",
    "=SUMIF('Jakarta Pusat'!A5:A8,\"Penjualan\",'Jakarta Pusat'!B5:B8)",
    "=SUMIF('Surabaya'!A5:A7,\"Pendapatan\",'Surabaya'!B5:B7)",
    "=SUMIF('Medan'!A6:A8,\"Penjualan\",'Medan'!B6:B8)",
    "='Jakarta Selatan'!B5",
    "=B6-B7-B8",
    "=B16",
    "=B20/G16",
]
for rc in rumus_contoh:
    cek(f"contoh rumus ada persis: {rc}", rc in teks_instruksi)
    cek(f"petik lurus di rumus {rc}",
        not any(q in rc for q in ("\u201c", "\u201d")))
cek("Instruksi menyebut PPN Bandung tidak masuk konsolidasi",
    "baris PPN tidak masuk konsolidasi" in teks_instruksi)
cek("Instruksi menyebut Surabaya Pendapatan = Penjualan",
    "“Pendapatan” = Penjualan" in teks_instruksi)
cek("Instruksi menyebut Medan dua tabel",
    "gabungkan kedua tabel bulanannya" in teks_instruksi)
cek("Instruksi menyebut Jakarta Selatan transpos + nama akun",
    "“Omzet” = Penjualan" in teks_instruksi
    and "“Biaya Pokok” = HPP" in teks_instruksi)
cek("Instruksi menyebut jebakan rugi satu bulan",
    "cabang yang rugi satu bulan saja tidak dihitung" in teks_instruksi)

print("== 3. Sheet cabang ==")
jp = wb["Jakarta Pusat"]
cek("JP: header persis",
    [jp.cell(row=4, column=c).value for c in range(1, 4)] ==
    ["Akun", "Oktober", "November"])
cek("JP: 4 akun urutan standar",
    [jp.cell(row=r, column=1).value for r in range(5, 9)] ==
    ["Penjualan", "HPP", "Biaya Operasional", "Laba"])
jp_data = {jp.cell(row=r, column=1).value:
           (jp.cell(row=r, column=2).value, jp.cell(row=r, column=3).value)
           for r in range(5, 9)}
cek("JP: Laba terisi = Penjualan-HPP-Biaya",
    jp_data["Laba"] == (jp_data["Penjualan"][0] - jp_data["HPP"][0] - jp_data["Biaya Operasional"][0],
                        jp_data["Penjualan"][1] - jp_data["HPP"][1] - jp_data["Biaya Operasional"][1]),
    str(jp_data["Laba"]))

bd = wb["Bandung"]
cek("Bandung: header persis",
    [bd.cell(row=4, column=c).value for c in range(1, 4)] ==
    ["Akun", "Oktober", "November"])
cek("Bandung: baris Penjualan Bruto + PPN terpisah",
    [bd.cell(row=r, column=1).value for r in range(5, 9)] ==
    ["Penjualan Bruto (termasuk PPN)", "PPN", "HPP", "Biaya Operasional"])
bd_data = {bd.cell(row=r, column=1).value:
           (bd.cell(row=r, column=2).value, bd.cell(row=r, column=3).value)
           for r in range(5, 9)}
bruto_okt, bruto_nov = bd_data["Penjualan Bruto (termasuk PPN)"]
ppn_okt, ppn_nov = bd_data["PPN"]
cek("Bandung: Bruto = Netto x 1,11 persis (netto bulat)",
    Fraction(bruto_okt * 100, 111).denominator == 1
    and Fraction(bruto_nov * 100, 111).denominator == 1,
    f"bruto {bruto_okt}, {bruto_nov}")
netto_okt = Fraction(bruto_okt * 100, 111)
netto_nov = Fraction(bruto_nov * 100, 111)
cek("Bandung: PPN = Bruto - Netto",
    (ppn_okt, ppn_nov) == (bruto_okt - int(netto_okt), bruto_nov - int(netto_nov)),
    f"ppn {ppn_okt}, {ppn_nov}")
cek("Bandung: Netto kelipatan 100.000",
    int(netto_okt) % 100000 == 0 and int(netto_nov) % 100000 == 0,
    f"netto {netto_okt}, {netto_nov}")

sb = wb["Surabaya"]
cek("Surabaya: header persis",
    [sb.cell(row=4, column=c).value for c in range(1, 4)] ==
    ["Akun", "Oktober", "November"])
cek("Surabaya: urutan akun berbeda + 'Pendapatan'",
    [sb.cell(row=r, column=1).value for r in range(5, 8)] ==
    ["HPP", "Pendapatan", "Biaya Operasional"])
sb_data = {sb.cell(row=r, column=1).value:
           (sb.cell(row=r, column=2).value, sb.cell(row=r, column=3).value)
           for r in range(5, 8)}
cek("Surabaya: biaya bertanda negatif",
    sb_data["HPP"][0] < 0 and sb_data["HPP"][1] < 0
    and sb_data["Biaya Operasional"][0] < 0 and sb_data["Biaya Operasional"][1] < 0,
    str(sb_data))

md = wb["Medan"]
cek("Medan: dua judul tabel (Oktober + November)",
    md.cell(row=4, column=1).value == "Oktober 2026"
    and md.cell(row=10, column=1).value == "November 2026")
cek("Medan: header kedua tabel persis",
    [md.cell(row=5, column=c).value for c in range(1, 3)] == ["Akun", "Jumlah (Rp)"]
    and [md.cell(row=11, column=c).value for c in range(1, 3)] == ["Akun", "Jumlah (Rp)"])
cek("Medan: urutan akun Oktober berbeda dari November",
    [md.cell(row=r, column=1).value for r in range(6, 9)] ==
    ["Biaya Operasional", "Penjualan", "HPP"]
    and [md.cell(row=r, column=1).value for r in range(12, 15)] ==
    ["HPP", "Biaya Operasional", "Penjualan"])
md_okt = {md.cell(row=r, column=1).value: md.cell(row=r, column=2).value
          for r in range(6, 9)}
md_nov = {md.cell(row=r, column=1).value: md.cell(row=r, column=2).value
          for r in range(12, 15)}

js = wb["Jakarta Selatan"]
cek("JS: header transpos persis",
    [js.cell(row=4, column=c).value for c in range(1, 5)] ==
    ["Bulan", "Omzet (Rp)", "Biaya Pokok (Rp)", "Biaya Lain (Rp)"])
cek("JS: bulan sebagai baris",
    [js.cell(row=r, column=1).value for r in range(5, 7)] == ["Oktober", "November"])
js_data = {js.cell(row=r, column=1).value:
           tuple(js.cell(row=r, column=c).value for c in range(2, 5))
           for r in range(5, 7)}

print("== 4. Semua jumlah uang kelipatan 100.000 ==")
semua_uang = []
for r in range(5, 9):
    for c in (2, 3):
        semua_uang.append(jp.cell(row=r, column=c).value)
for r in range(7, 9):
    for c in (2, 3):
        semua_uang.append(bd.cell(row=r, column=c).value)
for r in range(5, 8):
    for c in (2, 3):
        semua_uang.append(sb.cell(row=r, column=c).value)
semua_uang += list(md_okt.values()) + list(md_nov.values())
for r in range(5, 7):
    for c in range(2, 5):
        semua_uang.append(js.cell(row=r, column=c).value)
cek("semua jumlah uang (di luar Bruto/PPN Bandung) kelipatan 100.000",
    all(isinstance(v, int) and v % 100000 == 0 for v in semua_uang),
    str([v for v in semua_uang if not (isinstance(v, int) and v % 100000 == 0)]))

print("== 5. Sheet Konsolidasi ==")
ks = wb["Konsolidasi"]
cek("header blok Oktober persis",
    [ks.cell(row=5, column=c).value for c in range(1, 8)] ==
    ["Akun", "Jakarta Pusat", "Bandung", "Surabaya", "Medan", "Jakarta Selatan", "Total"])
cek("header blok November persis",
    [ks.cell(row=12, column=c).value for c in range(1, 8)] ==
    ["Akun", "Jakarta Pusat", "Bandung", "Surabaya", "Medan", "Jakarta Selatan", "Total"])
cek("4 baris akun tiap blok urutan standar",
    [ks.cell(row=r, column=1).value for r in range(6, 10)] ==
    ["Penjualan", "HPP", "Biaya Operasional", "Laba"]
    and [ks.cell(row=r, column=1).value for r in range(13, 17)] ==
    ["Penjualan", "HPP", "Biaya Operasional", "Laba"])
cek("5 baris cabang blok Kontribusi urutan sama",
    [ks.cell(row=r, column=1).value for r in range(20, 25)] == CABANG)
cek("label rugi 2 bulan berturut-turut ada",
    ks.cell(row=26, column=1).value == "Cabang yang Rugi 2 Bulan Berturut-turut")
sel_kuning = []
for r in list(range(6, 10)) + list(range(13, 17)):
    for c in range(2, 8):
        sel_kuning.append(ks.cell(row=r, column=c))
for r in range(20, 25):
    sel_kuning.append(ks.cell(row=r, column=2))
    sel_kuning.append(ks.cell(row=r, column=3))
sel_kuning.append(ks.cell(row=26, column=2))
cek("semua sel jawaban kosong + kuning",
    all(c.value is None and c.fill.fgColor.rgb == "00FFF3B0" for c in sel_kuning),
    f"jumlah: {len(sel_kuning)}")
cek("jumlah sel jawaban tepat 59 (48 konsolidasi + 10 kontribusi + 1 rugi)",
    len(sel_kuning) == 59, f"jumlah: {len(sel_kuning)}")
cek("sel Kontribusi berformat 0%",
    all(ks.cell(row=r, column=3).number_format == "0%" for r in range(20, 25)))
# Tidak ada sel kosong lain (di luar baris pemisah + merge + luar blok Kontribusi).
sel_merge = set()
for mr in ks.merged_cells.ranges:
    for r in range(mr.min_row, mr.max_row + 1):
        for c in range(mr.min_col, mr.max_col + 1):
            if (r, c) != (mr.min_row, mr.min_col):
                sel_merge.add((r, c))
kosong_lain = []
for r in range(1, ks.max_row + 1):
    for c in range(1, 8):
        cell = ks.cell(row=r, column=c)
        if cell.value is None and cell.fill.fgColor.rgb != "00FFF3B0":
            if r in (10, 17, 25):
                continue
            if 20 <= r <= 24 and c >= 4:
                continue
            if (r, c) in sel_merge:
                continue
            kosong_lain.append((r, c))
cek("tidak ada sel kosong lain di Konsolidasi",
    not kosong_lain, str(kosong_lain))

print("== 6. Hitungan independen vs meta.json ==")
# Seragamkan tiap cabang dari data di file (bukan dari generator).
std = {}
std["Jakarta Pusat"] = {
    "Oktober": (jp_data["Penjualan"][0], jp_data["HPP"][0], jp_data["Biaya Operasional"][0]),
    "November": (jp_data["Penjualan"][1], jp_data["HPP"][1], jp_data["Biaya Operasional"][1]),
}
std["Bandung"] = {
    "Oktober": (int(netto_okt), bd_data["HPP"][0], bd_data["Biaya Operasional"][0]),
    "November": (int(netto_nov), bd_data["HPP"][1], bd_data["Biaya Operasional"][1]),
}
std["Surabaya"] = {
    "Oktober": (sb_data["Pendapatan"][0], -sb_data["HPP"][0], -sb_data["Biaya Operasional"][0]),
    "November": (sb_data["Pendapatan"][1], -sb_data["HPP"][1], -sb_data["Biaya Operasional"][1]),
}
std["Medan"] = {
    "Oktober": (md_okt["Penjualan"], md_okt["HPP"], md_okt["Biaya Operasional"]),
    "November": (md_nov["Penjualan"], md_nov["HPP"], md_nov["Biaya Operasional"]),
}
std["Jakarta Selatan"] = {
    "Oktober": js_data["Oktober"],
    "November": js_data["November"],
}


def laba_std(cab, bln):
    p, h, b = std[cab][bln]
    return p - h - b


cek("laba tiap cabang per bulan berbeda",
    all(len({laba_std(c, bln) for c in CABANG}) == 5 for bln in BULAN))
cek("tepat 1 cabang rugi 2 bulan: Medan",
    [c for c in CABANG if laba_std(c, "Oktober") < 0 and laba_std(c, "November") < 0] == ["Medan"])
cek("tepat 1 cabang rugi 1 bulan: Jakarta Selatan (Oktober saja)",
    [c for c in CABANG if (laba_std(c, "Oktober") < 0) != (laba_std(c, "November") < 0)] == ["Jakarta Selatan"]
    and laba_std("Jakarta Selatan", "Oktober") < 0
    and laba_std("Jakarta Selatan", "November") > 0)
total_laba_nov = sum(laba_std(c, "November") for c in CABANG)
cek("Total Laba November tepat 100.000.000", total_laba_nov == 100000000,
    str(total_laba_nov))
cek("semua kontribusi November persen bulat",
    all((Fraction(laba_std(c, "November"), total_laba_nov) * 100).denominator == 1
        for c in CABANG))
kons_harapan = []
for bln in BULAN:
    for cab in CABANG:
        p, h, b = std[cab][bln]
        kons_harapan.append({"bulan": bln, "cabang": cab, "penjualan_netto": p,
                             "hpp": h, "biaya_operasional": b, "laba": p - h - b})
    tot = [sum(std[c][bln][i] for c in CABANG) for i in range(3)]
    kons_harapan.append({"bulan": bln, "cabang": "Total", "penjualan_netto": tot[0],
                         "hpp": tot[1], "biaya_operasional": tot[2],
                         "laba": tot[0] - tot[1] - tot[2]})
cek("konsolidasi_harapan == hitungan independen",
    meta["konsolidasi_harapan"] == kons_harapan,
    str(meta["konsolidasi_harapan"]))
cek("kontribusi_laba == hitungan independen",
    meta["kontribusi_laba"] == [
        {"cabang": cab, "laba_november": laba_std(cab, "November"),
         "kontribusi": float(Fraction(laba_std(cab, "November"), total_laba_nov))}
        for cab in CABANG],
    str(meta["kontribusi_laba"]))
cek("cabang_rugi_berturut == hitungan independen",
    meta["cabang_rugi_berturut"] == "Medan", str(meta["cabang_rugi_berturut"]))
cek("laba_per_cabang_bulanan == hitungan independen",
    meta["laba_per_cabang_bulanan"] == [
        {"cabang": cab, "oktober": laba_std(cab, "Oktober"),
         "november": laba_std(cab, "November")}
        for cab in CABANG],
    str(meta["laba_per_cabang_bulanan"]))
cek("meta: kode/tingkat/hadiah/skor/sheets/slug benar",
    meta["kode_tantangan"] == "U-16" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 80
    and meta["sheets"] == SHEETS_HARAPAN
    and meta["slug"] == "tantangan-sulit-u-16-office-quest")

print(f"\nHASIL: {lolos} LULUS, {gagal} GAGAL")
print(f"Total Laba Oktober: {sum(laba_std(c, 'Oktober') for c in CABANG)}; "
      f"Total Laba November: {total_laba_nov}")
print(f"Kontribusi November: {dict((c, float(Fraction(laba_std(c, 'November'), total_laba_nov))) for c in CABANG)}")
print(f"Cabang rugi 2 bulan berturut-turut: Medan")
raise SystemExit(1 if gagal else 0)
