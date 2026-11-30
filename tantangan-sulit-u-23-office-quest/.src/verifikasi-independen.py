#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-23 Office Quest.

Membaca .xlsx dari disk, menghitung ulang jawaban harapan dengan
Fraction dari data di file, lalu membandingkannya dengan meta.json.
Tidak memakai logika generator — hanya data yang tertulis di file.
"""
import json
import os
from fractions import Fraction
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-23-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

YELLOW = "00FFF3B0"
KUADRAN = ["Laris–Margin Besar", "Laris–Margin Kecil",
           "Sepi–Margin Besar", "Sepi–Margin Kecil"]

checks = []


def cek(nama, ok, detail=""):
    checks.append((nama, bool(ok), detail))
    print(("LOLOS  " if ok else "GAGAL  ") + nama + (f" — {detail}" if detail else ""))


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Profitabilitas Menu"],
    str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-23 — Profitabilitas Menu Restoran",
    str(ws["A1"].value))
cek("subjudul Instruksi",
    ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws["A2"].value))
cek("subjudul tanpa kata Contoh", "Contoh" not in str(ws["A2"].value))
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value
        for r in range(4, 11)}
cek("7 baris info persis", info == {
    "Kode tantangan": "U-23",
    "Tingkat": "Sulit",
    "Pemberi": "Miko",
    "Jenis": "Analisis — studi kasus restoran",
    "Hadiah": "10.000 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 70, termasuk usulan yang sesuai kuadrannya",
    "Perkiraan": "Menu engineering versi sederhana yang benar-benar dipakai restoran.",
}, str(info))

# Contoh rumus di Instruksi: ada persis, petik lurus, sesuai baris/kolom.
teks_instruksi = "\n".join(
    str(c.value) for row in ws.iter_rows() for c in row if c.value)
rumus_contoh = [
    "=D5-E5",
    "=G5/D5",
    "=G5*F5",
    '=IF(AND(F5>=100,H5>=40%),"Laris–Margin Besar",'
    'IF(AND(F5>=100,H5<40%),"Laris–Margin Kecil",'
    'IF(AND(F5<100,H5>=40%),"Sepi–Margin Besar","Sepi–Margin Kecil")))',
    "=SUM(I5:I28)",
    '=COUNTIF($J$5:$J$28,"Laris–Margin Besar")',
]
for r in rumus_contoh:
    cek(f"contoh rumus ada: {r[:40]}", r in teks_instruksi)
# Petik keriting di PROSA boleh (pelajaran U-03/U-04/U-13: cek kasar seluruh
# teks menuduh prosa) — yang dicek adalah contoh rumusnya sendiri.
cek("tidak ada petik keriting di contoh rumus",
    all(q not in r for r in rumus_contoh for q in ["\u201c", "\u201d"]))

pm = wb["Profitabilitas Menu"]
cek("header Profitabilitas Menu persis",
    [pm.cell(row=4, column=c).value for c in range(1, 11)] == [
        "No", "Menu", "Kategori", "Harga Jual (Rp)",
        "Food Cost per Porsi (Rp)", "Jumlah Terjual Sebulan",
        "Margin per Porsi (Rp)", "Margin %", "Total Margin Sebulan (Rp)",
        "Kuadran"])
cek("tepat 24 baris menu",
    pm.cell(row=28, column=2).value is not None
    and pm.cell(row=29, column=2).value is None)
nama_menu = [pm.cell(row=r, column=2).value for r in range(5, 29)]
cek("nama menu unik", len(set(nama_menu)) == 24)
harga = [pm.cell(row=r, column=4).value for r in range(5, 29)]
fc = [pm.cell(row=r, column=5).value for r in range(5, 29)]
terjual = [pm.cell(row=r, column=6).value for r in range(5, 29)]
cek("harga jual kelipatan 500", all(h % 500 == 0 for h in harga))
cek("food cost kelipatan 500", all(f % 500 == 0 for f in fc))
cek("jumlah terjual >= 0", all(t >= 0 for t in terjual))
cek("no urut 1-24",
    [pm.cell(row=r, column=1).value for r in range(5, 29)] == list(range(1, 25)))

# Sel jawaban: 96 tabel + 5 Rekap + 3 Usulan = 104, semua kuning kosong.
kuning = [(c.row, c.column) for row in pm.iter_rows()
          for c in row if c.fill.fgColor.rgb == YELLOW]
cek("jumlah sel kuning 104", len(kuning) == 104, f"ketemu {len(kuning)}")
cek("semua sel kuning kosong",
    all(pm.cell(row=r, column=c).value is None for r, c in kuning))
cek("sel Margin % berformat 0%",
    all(pm.cell(row=r, column=8).number_format == "0%" for r in range(5, 29)))
cek("sel Rekap total di E31", (31, 5) in kuning)
cek("sel hitungan kuadran di E32:E35",
    all((r, 5) in kuning for r in range(32, 36)))
cek("sel Usulan di E38:E40",
    all((r, 5) in kuning for r in range(38, 41)))

# Tidak ada sel kosong lain (di luar sel kuning, pengikut merge, baris pemisah).
pengikut_merge = set()
for mr in pm.merged_cells.ranges:
    for rr in range(mr.min_row, mr.max_row + 1):
        for cc in range(mr.min_col, mr.max_col + 1):
            if (rr, cc) != (mr.min_row, mr.min_col):
                pengikut_merge.add((rr, cc))
kuning_set = set(kuning)
kosong_lain = []
for row in pm.iter_rows():
    for c in row:
        if c.value is None and (c.row, c.column) not in kuning_set \
                and (c.row, c.column) not in pengikut_merge \
                and c.row not in (29, 36) and c.row <= 40:
            kosong_lain.append((c.row, c.column))
cek("tidak ada sel kosong lain", not kosong_lain, str(kosong_lain[:10]))

# 0 rumus terisi di template.
n_rumus = sum(
    1 for wsn in wb.sheetnames for row in wb[wsn].iter_rows() for c in row
    if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi di template", n_rumus == 0, f"ketemu {n_rumus}")

# Hitung ulang independen dari data di file, bandingkan dengan meta.json.
def kuadran(t, p):
    return ("Laris" if t >= 100 else "Sepi") + "–Margin " + \
        ("Besar" if p >= Fraction(2, 5) else "Kecil")


hitung = []
for i in range(24):
    m = harga[i] - fc[i]
    p = Fraction(m, harga[i])
    hitung.append({
        "menu": nama_menu[i],
        "margin_per_porsi": m,
        "margin_persen": float(p),
        "total_margin": m * terjual[i],
        "kuadran": kuadran(terjual[i], p),
    })
meta_menu = {e["menu"]: e for e in meta["menu_harapan"]}
ok = True
for h in hitung:
    e = meta_menu.get(h["menu"])
    if not e or e["margin_per_porsi"] != h["margin_per_porsi"] \
            or e["margin_persen"] != h["margin_persen"] \
            or e["total_margin"] != h["total_margin"] \
            or e["kuadran"] != h["kuadran"]:
        ok = False
        print("  selisih:", h, "vs meta:", e)
cek("menu_harapan == hitungan independen (24/24)", ok)
cek("semua Margin % persen bulat",
    all((Fraction(h["margin_per_porsi"], harga[i]) * 100).denominator == 1
        for i, h in enumerate(hitung)))
from collections import Counter
cnt = Counter(h["kuadran"] for h in hitung)
cek("keempat kuadran masing-masing >= 3",
    all(cnt[k] >= 3 for k in KUADRAN), str(dict(cnt)))
cek("tepat 1 menu di 40% tepat",
    sum(1 for h in hitung if h["margin_persen"] == 0.4) == 1)
neg = [h for h in hitung if h["margin_per_porsi"] < 0]
cek("tepat 1 menu bermargin negatif di Sepi–Margin Kecil",
    len(neg) == 1 and neg[0]["kuadran"] == "Sepi–Margin Kecil",
    str(neg))
terlaris = max(hitung, key=lambda h: meta_menu[h["menu"]]["jumlah_terjual"])
cek("menu terlaris di Laris–Margin Kecil",
    terlaris["menu"] == "Nasi Ayam Geprek"
    and terlaris["kuadran"] == "Laris–Margin Kecil", terlaris["menu"])
cek("semua Total Margin berbeda",
    len({h["total_margin"] for h in hitung}) == 24)
cek("total_margin meta == jumlah hitungan",
    meta["total_margin"] == sum(h["total_margin"] for h in hitung),
    f"{meta['total_margin']:,}")
cek("kuadran_harapan == hitungan",
    {e["kuadran"]: e["jumlah"] for e in meta["kuadran_harapan"]} == dict(cnt),
    str(dict(cnt)))
sk = sorted((h for h in hitung if h["kuadran"] == "Sepi–Margin Kecil"),
            key=lambda h: h["total_margin"])
cek("usulan_harapan == 3 terendah Sepi–Margin Kecil",
    meta["usulan_harapan"] == [h["menu"] for h in sk[:3]],
    str(meta["usulan_harapan"]))
cek("usulan memuat menu bermargin negatif",
    neg[0]["menu"] in meta["usulan_harapan"])
cek("meta kode/tingkat/hadiah/skor/sheets/slug",
    meta["kode_tantangan"] == "U-23" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 70
    and meta["sheets"] == ["Instruksi", "Profitabilitas Menu"]
    and meta["slug"] == "tantangan-sulit-u-23-office-quest")

gagal = [n for n, ok, _ in checks if not ok]
print(f"\n{len(checks) - len(gagal)}/{len(checks)} cek lolos")
if gagal:
    print("GAGAL:", gagal)
    raise SystemExit(1)
