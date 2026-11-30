#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-15 Office Quest.

Membaca .xlsx dari disk, menghitung ulang jawaban harapan dari data file
(dengan Fraction, bukan salinan generator), lalu membandingkannya dengan
meta.json. Juga memeriksa struktur sheet, sel jawaban kuning+kosong,
contoh rumus di Instruksi, dan tidak ada sel kosong lain.
"""
import json
import os
from datetime import datetime
from fractions import Fraction
from collections import Counter
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-15-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

YELLOW = "00FFF3B0"
checks = []


def cek(nama, ok, detail=""):
    checks.append((nama, bool(ok), detail))
    print(("LULUS " if ok else "GAGAL ") + nama + (f" — {detail}" if detail else ""))


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

# ---------- 1. Sheet ----------
cek("tepat 3 sheet", wb.sheetnames == ["Instruksi", "Biaya Proyek", "Alokasi per Blok"], str(wb.sheetnames))

# ---------- 2. Instruksi ----------
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-15 — Alokasi Biaya Proyek Konstruksi per Blok", str(ws["A1"].value))
cek("subjudul Instruksi", ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT", str(ws["A2"].value))
info_harapan = [
    ("Kode tantangan", "U-15"), ("Tingkat", "Sulit"), ("Pemberi", "Pak Bima"),
    ("Jenis", "Keuangan & Anggaran — studi kasus konstruksi"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Satu biaya, satu dasar alokasi — mencampur dasarnya membuat semua laba blok salah."),
]
info_ok = all(
    ws.cell(row=4 + i, column=1).value == lab and ws.cell(row=4 + i, column=3).value == val
    for i, (lab, val) in enumerate(info_harapan)
)
cek("7 baris info persis", info_ok)
teks_instruksi = "\n".join(
    str(ws.cell(row=r, column=1).value or "") for r in range(1, ws.max_row + 1)
)
contoh_rumus = [
    "=SUMIF('Biaya Proyek'!C5:C124,\"Sewa crane\",'Biaya Proyek'!E5:E124)",
    "=C5*'Biaya Proyek'!H$5/'Biaya Proyek'!K$5",
    "=C5*'Biaya Proyek'!I$5/'Biaya Proyek'!K$5",
    "=C5*'Biaya Proyek'!J$5/'Biaya Proyek'!K$5",
    "=SUM(D5:D10)",
    "=C14-B14",
]
for cr in contoh_rumus:
    cek(f"contoh rumus ada: {cr[:45]}...", cr in teks_instruksi)
cek("contoh rumus tanpa petik keriting",
    all("\u201c" not in cr and "\u201d" not in cr for cr in contoh_rumus))
for pasangan in ["Sewa crane \u2192 Luas", "Upah mandor \u2192 Jam kerja",
                "Listrik proyek \u2192 Luas", "Material bersama \u2192 Pemakaian material",
                "Biaya keamanan \u2192 Jam kerja", "Sewa alat berat \u2192 Pemakaian material"]:
    cek(f"pasangan dasar di Instruksi: {pasangan}", pasangan in teks_instruksi)
cek("dasar acuan lengkap di Instruksi",
    "Luas A 400 / B 350 / C 250" in teks_instruksi
    and "Jam kerja A 1.200 / B 900 / C 900" in teks_instruksi
    and "Pemakaian material A 800 / B 700 / C 500" in teks_instruksi)

# ---------- 3. Sheet Biaya Proyek ----------
bp = wb["Biaya Proyek"]
cek("header Biaya Proyek",
    [bp.cell(row=4, column=c).value for c in range(1, 6)]
    == ["No", "Tanggal", "Jenis Biaya", "Keterangan", "Jumlah (Rp)"])
rows = [
    (bp.cell(row=r, column=1).value, bp.cell(row=r, column=2).value,
     bp.cell(row=r, column=3).value, bp.cell(row=r, column=4).value,
     bp.cell(row=r, column=5).value)
    for r in range(5, 125)
]
cek("tepat 120 baris biaya", len(rows) == 120)
cek("No 1..120 berurutan", [r[0] for r in rows] == list(range(1, 121)))
cek("semua Tanggal nilai tanggal Nov 2026",
    all(isinstance(r[1], datetime) and r[1].month == 11 and r[1].year == 2026 for r in rows))
cek("Jumlah kelipatan 1.000", all(isinstance(r[4], int) and r[4] % 1000 == 0 for r in rows))
hitung_jenis = Counter(r[2] for r in rows)
cek("hanya 6 jenis biaya", set(hitung_jenis) == {
    "Sewa crane", "Upah mandor", "Listrik proyek",
    "Material bersama", "Biaya keamanan", "Sewa alat berat"})
cek("tiap jenis tepat 20 baris", all(v == 20 for v in hitung_jenis.values()), str(dict(hitung_jenis)))
cek("semua Keterangan terisi", all(isinstance(r[3], str) and r[3].strip() for r in rows))

# Tabel acuan G4:K7.
cek("header tabel acuan",
    [bp.cell(row=4, column=c).value for c in range(7, 12)]
    == ["Dasar", "Blok A", "Blok B", "Blok C", "Total"])
acuan_harapan = {
    "Luas (m²)": (400, 350, 250, 1000),
    "Jam kerja (jam)": (1200, 900, 900, 3000),
    "Pemakaian material (kg)": (800, 700, 500, 2000),
}
acuan_ok = True
for idx, (label, vals) in enumerate(acuan_harapan.items()):
    rr = 5 + idx
    if bp.cell(row=rr, column=7).value != label:
        acuan_ok = False
    if tuple(bp.cell(row=rr, column=c).value for c in range(8, 12)) != vals:
        acuan_ok = False
cek("tabel acuan dasar alokasi benar", acuan_ok)

# ---------- 4. Sheet Alokasi per Blok ----------
al = wb["Alokasi per Blok"]
cek("header tabel Alokasi",
    [al.cell(row=4, column=c).value for c in range(1, 7)]
    == ["Jenis Biaya", "Dasar Alokasi", "Total Biaya (Rp)", "Blok A (Rp)", "Blok B (Rp)", "Blok C (Rp)"])
alokasi_ok = True
for idx, (nama, dasar, *_rest) in enumerate([
    ("Sewa crane", "Luas"), ("Upah mandor", "Jam kerja"), ("Listrik proyek", "Luas"),
    ("Material bersama", "Pemakaian material"), ("Biaya keamanan", "Jam kerja"),
    ("Sewa alat berat", "Pemakaian material"),
]):
    rr = 5 + idx
    if al.cell(row=rr, column=1).value != nama or al.cell(row=rr, column=2).value != dasar:
        alokasi_ok = False
cek("tabel Alokasi 6 baris Jenis+Dasar terisi", alokasi_ok)


def kuning_kosong(ws_, row, col):
    c = ws_.cell(row=row, column=col)
    return c.value is None and c.fill.fgColor.rgb == YELLOW


cek("24 sel jawaban tabel Alokasi kuning+kosong",
    all(kuning_kosong(al, r, c) for r in range(5, 11) for c in range(3, 7)))
cek("header blok Laba",
    al.cell(row=13, column=1).value == "Blok"
    and al.cell(row=13, column=2).value == "Total Biaya (Rp)"
    and al.cell(row=13, column=3).value == "Pendapatan (Rp)"
    and al.cell(row=13, column=4).value == "Laba (Rp)")
cek("6 sel jawaban blok Laba kuning+kosong",
    all(kuning_kosong(al, r, 2) and kuning_kosong(al, r, 4) for r in range(14, 17)))
cek("Pendapatan per blok terisi",
    [al.cell(row=r, column=3).value for r in range(14, 17)] == [450_000_000, 380_000_000, 300_000_000])
cek("baris Total terisi (bukan jawaban)",
    al.cell(row=17, column=1).value == "Total"
    and al.cell(row=17, column=2).value == 540_000_000
    and al.cell(row=17, column=3).value == 1_130_000_000
    and al.cell(row=17, column=4).value == 590_000_000)
cek("sel Blok Terbesar kuning+kosong",
    kuning_kosong(al, 19, 4) and al.cell(row=19, column=1).value == "Blok dengan Laba Terbesar")

# ---------- 5. Tidak ada sel kosong lain ----------
def sel_kosong_lain(ws_):
    gabung_partner = set()
    for rng in ws_.merged_cells.ranges:
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                if (r, c) != (rng.min_row, rng.min_col):
                    gabung_partner.add((r, c))
    kosong = []
    for row in ws_.iter_rows():
        for c in row:
            # Sel jawaban kuning memang kosong — bukan sel kosong liar.
            if c.value is None and c.fill.fgColor.rgb != YELLOW and (c.row, c.column) not in gabung_partner:
                kosong.append((c.row, c.column))
    return kosong


def baris_kosong_penuh(ws_, row):
    return all(ws_.cell(row=row, column=c).value is None for c in range(1, ws_.max_column + 1))


# Instruksi: kosong yang dibolehkan = pasangan merge + baris pemisah penuh.
kosong_ins = [p for p in sel_kosong_lain(ws) if not baris_kosong_penuh(ws, p[0])]
cek("Instruksi: tidak ada sel kosong lain", not kosong_ins, str(kosong_ins[:10]))
# Biaya Proyek: kosong yang dibolehkan = kolom pemisah F + area G:K di bawah
# tabel acuan (baris 8..124 — tabel acuan hanya baris 5..7).
kosong_bp = [p for p in sel_kosong_lain(bp)
             if not (p[1] == 6 or (p[1] >= 7 and p[0] >= 8))]
cek("Biaya Proyek: tidak ada sel kosong lain", not kosong_bp, str(kosong_bp[:10]))
# Alokasi: kosong yang dibolehkan = baris pemisah penuh (11, 18).
kosong_al = [p for p in sel_kosong_lain(al) if not baris_kosong_penuh(al, p[0])]
cek("Alokasi: tidak ada sel kosong lain", not kosong_al, str(kosong_al[:10]))
# Sel kuning = hanya sel jawaban (tidak ada sel kuning lain).
for nama_ws, ws_ in [("Instruksi", ws), ("Biaya Proyek", bp), ("Alokasi per Blok", al)]:
    kuning = [(c.row, c.column) for row in ws_.iter_rows() for c in row
              if c.fill.fgColor.rgb == YELLOW]
    if nama_ws == "Alokasi per Blok":
        cek("Alokasi: jumlah sel kuning = 31 (24+6+1)",
            len(kuning) == 31, f"ketemu {len(kuning)}: {kuning}")
    else:
        cek(f"{nama_ws}: tidak ada sel kuning", len(kuning) == 0, str(kuning[:5]))

# ---------- 6. 0 rumus terisi ----------
n_rumus = sum(
    1 for ws_ in wb.worksheets for row in ws_.iter_rows() for c in row
    if isinstance(c.value, str) and c.value.startswith("=")
)
cek("0 rumus terisi di template", n_rumus == 0, f"ketemu {n_rumus}")

# ---------- 7. Hitung ulang independen dari file ----------
DASAR_HITUNG = {
    "Luas": {"A": Fraction(400, 1000), "B": Fraction(350, 1000), "C": Fraction(250, 1000)},
    "Jam kerja": {"A": Fraction(1200, 3000), "B": Fraction(900, 3000), "C": Fraction(900, 3000)},
    "Pemakaian material": {"A": Fraction(800, 2000), "B": Fraction(700, 2000), "C": Fraction(500, 2000)},
}
total_jenis = {}
for r in rows:
    total_jenis[r[2]] = total_jenis.get(r[2], 0) + r[4]
alokasi_cek = []
tot_blok = {"A": 0, "B": 0, "C": 0}
for nama, dasar in [
    ("Sewa crane", "Luas"), ("Upah mandor", "Jam kerja"), ("Listrik proyek", "Luas"),
    ("Material bersama", "Pemakaian material"), ("Biaya keamanan", "Jam kerja"),
    ("Sewa alat berat", "Pemakaian material"),
]:
    t = total_jenis[nama]
    alok = {}
    for blok in "ABC":
        v = Fraction(t * DASAR_HITUNG[dasar][blok].numerator, DASAR_HITUNG[dasar][blok].denominator)
        assert v.denominator == 1, (nama, blok, v)
        alok[blok] = int(v)
        tot_blok[blok] += int(v)
    alokasi_cek.append({"jenis_biaya": nama, "dasar_alokasi": dasar, "total": t,
                        "blok_a": alok["A"], "blok_b": alok["B"], "blok_c": alok["C"]})
cek("alokasi_harapan == hitungan independen", alokasi_cek == meta["alokasi_harapan"])
cek("semua alokasi bilangan bulat",
    all(isinstance(e[k], int) for e in alokasi_cek for k in ("blok_a", "blok_b", "blok_c")))
pendapatan = {"A": 450_000_000, "B": 380_000_000, "C": 300_000_000}
laba_cek = [{"blok": f"Blok {b}", "total_biaya": tot_blok[b],
             "pendapatan": pendapatan[b], "laba": pendapatan[b] - tot_blok[b]} for b in "ABC"]
cek("laba_per_blok == hitungan independen", laba_cek == meta["laba_per_blok"])
cek("total_biaya_per_blok == hitungan independen",
    [{"blok": f"Blok {b}", "total_biaya": tot_blok[b]} for b in "ABC"] == meta["total_biaya_per_blok"])
cek("pendapatan_per_blok == hitungan independen",
    [{"blok": f"Blok {b}", "pendapatan": pendapatan[b]} for b in "ABC"] == meta["pendapatan_per_blok"])
cek("ketiga laba berbeda dan positif",
    len({e["laba"] for e in laba_cek}) == 3 and all(e["laba"] > 0 for e in laba_cek))
terbesar = max(laba_cek, key=lambda e: e["laba"])
kedua = sorted((e["laba"] for e in laba_cek), reverse=True)[1]
cek("blok_laba_terbesar == hitungan independen", meta["blok_laba_terbesar"] == terbesar["blok"])
cek("blok terbesar unggul >= 10.000.000", terbesar["laba"] - kedua >= 10_000_000,
    f"selisih {terbesar['laba'] - kedua:,}")
cek("dasar_alokasi di meta benar",
    meta["dasar_alokasi"] == {
        "blok_a": {"luas_m2": 400, "jam_kerja": 1200, "material_kg": 800},
        "blok_b": {"luas_m2": 350, "jam_kerja": 900, "material_kg": 700},
        "blok_c": {"luas_m2": 250, "jam_kerja": 900, "material_kg": 500},
    })

# ---------- 8. Meta ----------
cek("meta kode/tingkat/hadiah/skor",
    meta["kode_tantangan"] == "U-15" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 80)
cek("meta sheets/slug/title/source",
    meta["sheets"] == ["Instruksi", "Biaya Proyek", "Alokasi per Blok"]
    and meta["slug"] == "tantangan-sulit-u-15-office-quest"
    and meta["title"] == "Tantangan Sulit U-15 Office Quest"
    and meta["source"] == "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-15")

gagal = [c for c in checks if not c[1]]
print(f"\n{len(checks) - len(gagal)}/{len(checks)} cek lolos" + (" — U-15 TERVERIFIKASI." if not gagal else f" — {len(gagal)} GAGAL"))
raise SystemExit(1 if gagal else 0)
