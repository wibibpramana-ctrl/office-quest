#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-12 Office Quest (xlsx).

Membaca file .xlsx dari disk, menghitung ulang semua jawaban harapan
dengan Fraction (bukan menyalin dari generator), lalu membandingkannya
dengan meta.json. Juga memeriksa struktur sheet, warna sel jawaban,
contoh rumus (petik lurus), dan aturan desain dari brief tugas.
"""
import json
import os
import re
from fractions import Fraction
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-12-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

PTKP = {"TK/0": 54000000, "K/0": 58500000, "K/1": 63000000,
        "K/2": 67500000, "K/3": 72000000}
YELLOW = "00FFF3B0"

hasil = []


def cek(nama, ok, detail=""):
    hasil.append((nama, bool(ok), detail))
    print(("LOLOS " if ok else "GAGAL ") + nama + (f" — {detail}" if detail else ""))


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

# ---------- 1. Struktur ----------
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "PPh 21"], str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-12 — Hitung PPh 21 dengan PTKP Berbeda")
cek("subjudul Status: DRAFT",
    ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT")
cek("subjudul tanpa kata Contoh", "Contoh" not in (ws["A2"].value or ""))
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info persis", info == {
    "Kode tantangan": "U-12", "Tingkat": "Sulit", "Pemberi": "Bu Olla",
    "Jenis": "Absensi & HR / Pajak — studi kasus payroll",
    "Hadiah": "10.000 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 80",
    "Perkiraan": "Tarif dan tabel PTKP ditulis lengkap di brief; yang diuji urutan dan ketelitian hitung berlapisnya.",
}, str(info))

# ---------- 2. Sheet PPh 21: header + data ----------
pp = wb["PPh 21"]
cek("header PPh 21 persis",
    [pp.cell(row=4, column=c).value for c in range(1, 10)] == [
        "Nama", "Status PTKP", "Gaji per Bulan (Rp)",
        "Penghasilan Bruto Setahun (Rp)", "Biaya Jabatan (Rp)",
        "Penghasilan Neto (Rp)", "PTKP (Rp)", "PKP (Rp)", "PPh 21 Terutang (Rp)"])
nama = [pp.cell(row=r, column=1).value for r in range(5, 30)]
status = [pp.cell(row=r, column=2).value for r in range(5, 30)]
gaji = [pp.cell(row=r, column=3).value for r in range(5, 30)]
cek("tepat 25 baris karyawan", len(nama) == 25)
cek("nama unik", len(set(nama)) == 25)
from collections import Counter
hitung = Counter(status)
cek("status hanya 5 nilai, tiap status minimal 3",
    set(status) == set(PTKP) and all(hitung[s] >= 3 for s in PTKP), str(dict(hitung)))
cek("gaji kelipatan 100.000, 4jt–45jt",
    all(isinstance(g, int) and g % 100000 == 0 and 4000000 <= g <= 45000000 for g in gaji))

# ---------- 3. Tabel acuan PTKP K:L ----------
tabel = {pp.cell(row=r, column=11).value: pp.cell(row=r, column=12).value for r in range(5, 10)}
cek("tabel acuan PTKP benar", tabel == PTKP, str(tabel))
cek("judul tabel acuan", pp["K1"].value == "Tabel PTKP 2026")

# ---------- 4. Sel jawaban kuning + kosong ----------
buruk = []
for r in range(5, 30):
    for c in range(4, 10):
        cell = pp.cell(row=r, column=c)
        if not (cell.value is None and cell.fill.fgColor.rgb == YELLOW):
            buruk.append((r, c, cell.value, cell.fill.fgColor.rgb))
cek("150 sel jawaban D–I kosong + kuning", not buruk, str(buruk[:5]))
sel_total = pp.cell(row=32, column=9)
cek("sel Total PPh 21 di I32 (sejajar kolom PPh 21) kosong + kuning",
    sel_total.value is None and sel_total.fill.fgColor.rgb == YELLOW)
cek("label Total PPh 21", pp.cell(row=32, column=1).value == "Total PPh 21 Terutang")

# Sel kosong lain yang tidak disengaja: pasangan merge + baris pemisah diperhitungkan.
# Instruksi: baris 3, 11, 15, 24 kosong (tata letak); PPh 21: baris 30 pemisah,
# sel J1:J32 (kolom pemisah) + K9:L32 di luar tabel acuan + merge di baris 1-3.
kosong_tak_disengaja = []
for wsn in wb.sheetnames:
    s = wb[wsn]
    merged = set()
    for mr in s.merged_cells.ranges:
        min_col, min_row, max_col, max_row = mr.bounds
        for rr in range(min_row, max_row + 1):
            for cc in range(min_col, max_col + 1):
                merged.add((rr, cc))
    for row in s.iter_rows():
        for c in row:
            if c.value is None and c.fill.fgColor.rgb != YELLOW:
                if (c.row, c.column) in merged:
                    continue
                if wsn == "Instruksi" and c.row in (3, 11, 15, 24):
                    continue
                if wsn == "PPh 21" and (c.row == 30 or c.column == 10
                                        or (c.column in (11, 12) and c.row >= 10)
                                        or (c.row == 32 and 4 <= c.column <= 8)):
                    # Baris 32 kolom D–H: lanjutan baris label Rekap (isi CREAM2,
                    # sel jawaban total ada di I32, sejajar kolom PPh 21).
                    continue
                kosong_tak_disengaja.append((wsn, c.row, c.column))
cek("tidak ada sel kosong lain", not kosong_tak_disengaja, str(kosong_tak_disengaja[:10]))

# ---------- 5. Contoh rumus di Instruksi ----------
teks_instruksi = "\n".join(
    str(ws.cell(row=r, column=1).value or "") for r in range(1, ws.max_row + 1))
rumus_wajib = [
    "=C5*12",
    "=MIN(D5*5%,6000000)",
    "=D5-E5",
    "=VLOOKUP(B5,$K$5:$L$9,2,FALSE)",
    "=MAX(F5-G5,0)",
    "=5%*MIN(H5,60000000)+15%*MIN(MAX(H5-60000000,0),190000000)"
    "+25%*MIN(MAX(H5-250000000,0),250000000)+30%*MAX(H5-500000000,0)",
    "=SUM(I5:I29)",
]
for rum in rumus_wajib:
    cek(f"contoh rumus ada: {rum[:40]}...", rum in teks_instruksi)
cek("rumus PPh 21 berlapis utuh di Instruksi",
    "=5%*MIN(H5,60000000)" in teks_instruksi
    and "+30%*MAX(H5-500000000,0)" in teks_instruksi)
# Petik keriting hanya boleh di prosa, bukan di dalam rumus contoh.
for m in re.finditer(r"=[A-Z0-9%()*+,$'!:\-<> ]+", teks_instruksi):
    pot = m.group(0)
    if "“" in pot or "”" in pot:
        cek(f"petik lurus di rumus: {pot[:50]}", False, pot)
        break
else:
    cek("petik lurus di semua rumus contoh", True)
cek("Instruksi menyebut jebakan batas Lina Marlina",
    "Lina Marlina" in teks_instruksi and "tepat 10.000.000" in teks_instruksi)
cek("Instruksi menyebut keempat lapis tarif",
    all(x in teks_instruksi for x in
        ["5% untuk PKP s.d. 60.000.000", "15% untuk PKP di atas 60.000.000",
         "25% untuk PKP di atas 250.000.000", "30% untuk PKP di atas 500.000.000"]))
cek("Instruksi menyebut tabel PTKP lengkap",
    all(x in teks_instruksi for x in
        ["TK/0 54.000.000", "K/0 58.500.000", "K/1 63.000.000",
         "K/2 67.500.000", "K/3 72.000.000"]))

# ---------- 6. Hitung ulang jawaban dari file (Fraction) ----------
def pph21(pkp):
    pajak = Fraction(0)
    bawah = 0
    for atas, tarif in [(60000000, Fraction(5, 100)), (250000000, Fraction(15, 100)),
                        (500000000, Fraction(25, 100)), (None, Fraction(30, 100))]:
        if atas is None:
            bagian = max(pkp - bawah, 0)
        else:
            bagian = max(min(pkp, atas) - bawah, 0)
        pajak += tarif * bagian
        if atas is None:
            break
        bawah = atas
    return pajak


total = 0
cocok = True
for i, (n, s, g) in enumerate(zip(nama, status, gaji)):
    bruto = g * 12
    biaya = min(Fraction(bruto * 5, 100), 6000000)
    neto = bruto - biaya
    ptkp = PTKP[s]
    pkp = max(neto - ptkp, 0)
    pph = pph21(pkp)
    total += int(pph)
    e = meta["karyawan_harapan"][i]
    if not (e["nama"] == n and e["status_ptkp"] == s and e["gaji_per_bulan"] == g
            and e["bruto_setahun"] == bruto and e["biaya_jabatan"] == int(biaya)
            and e["neto"] == int(neto) and e["ptkp"] == ptkp
            and e["pkp"] == int(pkp) and e["pph21"] == int(pph)):
        cocok = False
        print("  TIDAK COCOK:", n, e)
cek("karyawan_harapan == hitungan independen dari file (25/25)", cocok)
cek("total_pph21 == hitungan independen", meta["total_pph21"] == total,
    f"meta {meta['total_pph21']} vs hitung {total}")

# ---------- 7. Aturan desain ----------
pkp_nol = [e["nama"] for e in meta["karyawan_harapan"] if e["pkp"] == 0]
cek("minimal 2 karyawan PKP = 0", len(pkp_nol) >= 2, str(pkp_nol))


def lapis(pkp):
    if pkp == 0:
        return None
    if pkp <= 60000000:
        return "5%"
    if pkp <= 250000000:
        return "15%"
    if pkp <= 500000000:
        return "25%"
    return "30%"


hitung_lapis = Counter(lapis(e["pkp"]) for e in meta["karyawan_harapan"])
cek("ada karyawan lapis 5% saja", hitung_lapis.get("5%", 0) >= 1, str(dict(hitung_lapis)))
cek("ada karyawan lapis 15%", hitung_lapis.get("15%", 0) >= 1, str(dict(hitung_lapis)))
cek("ada karyawan lapis 25%", hitung_lapis.get("25%", 0) >= 1, str(dict(hitung_lapis)))
batas = [e["nama"] for e in meta["karyawan_harapan"]
         if e["bruto_setahun"] == 120000000 and e["biaya_jabatan"] == 6000000]
cek("tepat 1 karyawan biaya jabatan tepat 6.000.000 (Lina Marlina)",
    batas == ["Lina Marlina"], str(batas))
cek("semua PKP kelipatan 1.000",
    all(e["pkp"] % 1000 == 0 for e in meta["karyawan_harapan"]))
cek("semua PPh 21 bilangan bulat",
    all(isinstance(e["pph21"], int) for e in meta["karyawan_harapan"]))

# ---------- 8. Meta + template ----------
cek("meta kode/tingkat/hadiah/skor/sheets/slug",
    meta["kode_tantangan"] == "U-12" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 80
    and meta["sheets"] == ["Instruksi", "PPh 21"]
    and meta["slug"] == "tantangan-sulit-u-12-office-quest")
n_form = sum(1 for wsn in wb.sheetnames for row in wb[wsn].iter_rows()
             for c in row if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi di template", n_form == 0, f"rumus: {n_form}")

gagal = [n for n, ok, _ in hasil if not ok]
print(f"\n{len(hasil) - len(gagal)}/{len(hasil)} cek lolos.")
if gagal:
    print("GAGAL:", gagal)
    raise SystemExit(1)
print("U-12 TERVERIFIKASI.")
