#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sedang S-24 Office Quest.

Membuka .xlsx dan menghitung ulang jawaban dari file, tanpa memakai
generator. Sel kosong yang diizinkan: pasangan merge, baris pemisah 135,
dan 17 sel jawaban kuning (15 Rekap + 2 teks).
"""
import json
import os
from fractions import Fraction

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sedang-s-24-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")
YELLOW = "00FFF3B0"

ok = []
fail = []


def cek(nama, syarat, detail=""):
    (ok if syarat else fail).append(nama + (f" — {detail}" if detail else ""))
    print(("LULUS  " if syarat else "GAGAL  ") + nama + (f" — {detail}" if detail else ""))


wb = load_workbook(XLSX)
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Pengiriman"], str(wb.sheetnames))
ins = wb["Instruksi"]
cek("judul Instruksi", ins["A1"].value == "S-24 — Biaya Ongkir per Wilayah", repr(ins["A1"].value))
cek("subjudul Instruksi",
    ins["A2"].value == "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT",
    repr(ins["A2"].value))
cek("subjudul tanpa kata Contoh", "Contoh" not in str(ins["A2"].value))
info = {ins.cell(row=r, column=1).value: ins.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info persis", info == {
    "Kode tantangan": "S-24",
    "Tingkat": "Sedang",
    "Pemberi": "Jio",
    "Jenis": "Logistik",
    "Hadiah": "2.500 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor \u2265 70",
    "Perkiraan": "Rata-rata tertimbang \u2014 bukan rata-rata dari rata-rata.",
}, str(info))
teks = " ".join(str(c.value) for row in ins.iter_rows(min_row=12) for c in row if c.value)
cek("Instruksi sebut rata-rata tertimbang", "TERTIMBANG" in teks and "JANGAN menghitung rata-rata dari ongkir per kg tiap pengiriman" in teks)
cek("contoh rumus SUMIF sesuai kolom",
    "=SUMIF($B$5:$B$134;$A138;$D$5:$D$134)" in teks
    and "=SUMIF($B$5:$B$134;$A138;$C$5:$C$134)" in teks
    and "=B138/C138" in teks)
cek("contoh rumus tanpa petik keriting",
    all("\u201c" not in s and "\u201d" not in s for s in
        ["=SUMIF($B$5:$B$134;$A138;$D$5:$D$134)",
         "=SUMIF($B$5:$B$134;$A138;$C$5:$C$134)", "=B138/C138"]))

ds = wb["Pengiriman"]
cek("header Pengiriman persis",
    [ds.cell(row=4, column=c).value for c in range(1, 5)] ==
    ["No Resi", "Wilayah", "Berat (kg)", "Ongkir (Rp)"])
rows = [[ds.cell(row=r, column=c).value for c in range(1, 5)] for r in range(5, 135)]
cek("tepat 130 baris", len(rows) == 130)
cek("No Resi unik berurutan",
    [v[0] for v in rows] == [f"RESI-{i:03d}" for i in range(1, 131)])
from collections import Counter
cnt = Counter(v[1] for v in rows)
cek("Wilayah hanya 5 nilai yang ditentukan",
    set(cnt) == {"Jakarta", "Bandung", "Surabaya", "Medan", "Makassar"}, str(sorted(cnt)))
cek("tiap wilayah minimal 20 kali", all(v >= 20 for v in cnt.values()), str(dict(cnt)))
cek("Berat 0,5-20 kelipatan 0,5",
    all(isinstance(v[2], (int, float)) and 0.5 <= v[2] <= 20 and v[2] * 2 == int(v[2] * 2) for v in rows))
cek("Ongkir kelipatan 1.000 dalam 10.000-150.000",
    all(isinstance(v[3], int) and 10000 <= v[3] <= 150000 and v[3] % 1000 == 0 for v in rows))

# Blok Rekap
cek("baris 135 pemisah kosong",
    all(ds.cell(row=135, column=c).value is None for c in range(1, 5)))
cek("heading Rekap", ds.cell(row=136, column=1).value == "Rekap — Ongkir per Wilayah")
cek("header Rekap persis",
    [ds.cell(row=137, column=c).value for c in range(1, 5)] ==
    ["Wilayah", "Total Ongkir (Rp)", "Total Berat (kg)", "Ongkir per Kg (Rp)"])
cek("Rekap 5 wilayah urutan abjad",
    [ds.cell(row=r, column=1).value for r in range(138, 143)] ==
    ["Bandung", "Jakarta", "Makassar", "Medan", "Surabaya"])
jawab_kuning = all(
    ds.cell(row=r, column=c).value is None
    and ds.cell(row=r, column=c).fill.fgColor.rgb == YELLOW
    for r in range(138, 143) for c in (2, 3, 4))
cek("15 sel jawaban Rekap kosong + kuning", jawab_kuning)
cek("label jawaban teks", ds.cell(row=143, column=1).value == "Wilayah Termahal per Kg"
    and ds.cell(row=144, column=1).value == "Wilayah Termurah per Kg")
cek("2 sel jawaban teks kosong + kuning",
    all(ds.cell(row=r, column=4).value is None
        and ds.cell(row=r, column=4).fill.fgColor.rgb == YELLOW for r in (143, 144)))

# Sel kosong lain: hanya pasangan merge, baris 135, dan 17 sel kuning.
pasangan_merge = set()
for m in ds.merged_cells.ranges:
    for r in range(m.min_row, m.max_row + 1):
        for c in range(m.min_col, m.max_col + 1):
            if (r, c) != (m.min_row, m.min_col):
                pasangan_merge.add((r, c))
kuning = {(r, c) for r in range(138, 143) for c in (2, 3, 4)} | {(143, 4), (144, 4)}
kosong_lain = []
for row in ds.iter_rows():
    for c in row:
        if c.value is None and (c.row, c.column) not in pasangan_merge \
                and c.row != 135 and (c.row, c.column) not in kuning:
            kosong_lain.append(c.coordinate)
cek("tidak ada sel kosong lain di Pengiriman", not kosong_lain, str(kosong_lain))

# Hitungan independen dari file (Fraction — tanpa salinan generator).
tot_o = {}
tot_b = {}
for _, w, b, o in rows:
    tot_o[w] = tot_o.get(w, 0) + o
    tot_b[w] = tot_b.get(w, 0) + Fraction(str(b))
per_kg = {w: Fraction(tot_o[w], 1) / tot_b[w] for w in tot_o}
cek("semua ongkir/kg bilangan bulat",
    all(v.denominator == 1 for v in per_kg.values()),
    str({w: str(v) for w, v in per_kg.items()}))
per_kg_int = {w: int(v) for w, v in per_kg.items()}
cek("kelima ongkir/kg berbeda", len(set(per_kg_int.values())) == 5, str(per_kg_int))
urut = sorted(per_kg_int.values(), reverse=True)
cek("termahal unggul >= 1.000 dari peringkat kedua", urut[0] - urut[1] >= 1000,
    f"{urut[0]} vs {urut[1]}")
termahal = max(per_kg_int, key=per_kg_int.get)
termurah = min(per_kg_int, key=per_kg_int.get)

# Jebakan rata-rata dari rata-rata: harus BERBEDA dari jawaban tertimbang.
rata_rata = {}
for w in tot_o:
    tarif_per_kirim = [Fraction(o, 1) / Fraction(str(b)) for _, ww, b, o in rows if ww == w]
    rata_rata[w] = sum(tarif_per_kirim) / len(tarif_per_kirim)
beda = {w: float(rata_rata[w]) - per_kg_int[w] for w in per_kg_int}
cek("rata-rata dari rata-rata BERBEDA dari jawaban (jebakan nyata)",
    all(abs(d) > 1 for d in beda.values()),
    str({w: round(d) for w, d in beda.items()}))

meta = json.load(open(META, encoding="utf-8"))
cek("meta total ongkir cocok",
    {e["wilayah"]: e["total"] for e in meta["total_ongkir_harapan"]} == tot_o)
cek("meta total berat cocok",
    {e["wilayah"]: e["total"] for e in meta["total_berat_harapan"]} ==
    {w: int(v) for w, v in tot_b.items()})
cek("meta ongkir/kg cocok",
    {e["wilayah"]: e["ongkir_per_kg"] for e in meta["ongkir_per_kg_harapan"]} == per_kg_int)
cek("meta termahal/termurah cocok",
    meta["wilayah_termahal"] == termahal and meta["wilayah_termurah"] == termurah,
    f"{termahal}/{termurah}")
cek("meta kode/tingkat/hadiah/skor/sheets/slug",
    (meta["kode_tantangan"], meta["tingkat"], meta["hadiah_koin"], meta["skor_minimum"],
     meta["sheets"], meta["slug"]) ==
    ("S-24", "Sedang", 2500, 70, ["Instruksi", "Pengiriman"], "tantangan-sedang-s-24-office-quest"))
formulas = sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row
               if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi", formulas == 0, str(formulas))

print(f"\nRingkasan: {len(ok)} lolos, {len(fail)} gagal")
if fail:
    print("GAGAL:")
    for f in fail:
        print(" -", f)
print("\nOngkir/kg tertimbang (jawaban):", per_kg_int)
print("Rata-rata dari rata-rata (jebakan):", {w: round(float(v)) for w, v in rata_rata.items()})
print("Selisih jebakan vs jawaban:", {w: round(d) for w, d in beda.items()})
