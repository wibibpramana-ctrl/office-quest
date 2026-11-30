#!/usr/bin/env python3
"""Verifikasi independen U-06: baca .xlsx dari disk, hitung ulang dari data
file (Fraction), bandingkan dengan meta.json. Bukan salinan generator.
"""
import json
import os
from fractions import Fraction

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-06-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

ok = 0
fail = []


def cek(nama, kondisi, detail=""):
    global ok
    if kondisi:
        ok += 1
        print(f"  LULUS  {nama}")
    else:
        fail.append(nama)
        print(f"  GAGAL  {nama}  {detail}")


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== struktur ==")
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Penilaian Promosi"], str(wb.sheetnames))
cek("meta kode/tingkat/hadiah/skor",
    meta["kode_tantangan"] == "U-06" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 80,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("meta sheets/slug/title/type",
    meta["sheets"] == ["Instruksi", "Penilaian Promosi"]
    and meta["slug"] == "tantangan-sulit-u-06-office-quest"
    and meta["type"] == "spreadsheet" and "U-06" in meta["title"])

print("== Instruksi ==")
ins = wb["Instruksi"]
cek("judul", ins["A1"].value == "U-06 — Siapa yang Layak Naik Jabatan?", repr(ins["A1"].value))
cek("subjudul DRAFT",
    ins["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
    and "Contoh" not in (ins["A2"].value or ""), repr(ins["A2"].value))
info = {ins.cell(row=r, column=1).value: ins.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info", info == {
    "Kode tantangan": "U-06", "Tingkat": "Sulit", "Pemberi": "Bu Olla",
    "Jenis": "Absensi & HR / Penilaian",
    "Hadiah": "10.000 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 80", "Perkiraan": "Tiga syarat harus benar sekaligus.",
}, str(info))
teks = "\n".join(str(c.value) for row in ins.iter_rows() for c in row if isinstance(c.value, str))
for rumus in ["=MIN(D5*10,100)", "=B5*50%+C5*30%+E5*20%", "=RANK(F5,$F$5:$F$34)",
              '=IF(AND(G5<=5,C5>90),"Diusulkan","Belum")']:
    cek(f"contoh rumus ada: {rumus}", rumus in teks)
    # petik keriting hanya boleh di prosa, TIDAK di dalam contoh rumus itu sendiri
    i = teks.find(rumus)
    cek(f"contoh rumus petik lurus: {rumus[:20]}…",
        "\u201c" not in rumus and "\u201d" not in rumus)
cek("Instruksi sebut jebakan 90%", "TEPAT 90% TIDAK diusulkan" in teks)
cek("Instruksi sebut jebakan peringkat", "di luar 5 besar" in teks)
cek("Instruksi sebut bobot 50/30/20", "50%" in teks and "30%" in teks and "20%" in teks)

print("== Penilaian Promosi ==")
ds = wb["Penilaian Promosi"]
cek("header baris 4", [ds.cell(row=4, column=c).value for c in range(1, 9)] ==
    ["Nama", "Nilai Kinerja", "Kehadiran (%)", "Masa Kerja (tahun)",
     "Skor Masa Kerja", "Skor Akhir", "Peringkat", "Rekomendasi"])
cek("tepat 30 baris karyawan", ds.max_row == 34, f"max_row={ds.max_row}")
nama = [ds.cell(row=r, column=1).value for r in range(5, 35)]
cek("nama unik", len(set(nama)) == 30)
kinerja = [ds.cell(row=r, column=2).value for r in range(5, 35)]
kehadiran = [ds.cell(row=r, column=3).value for r in range(5, 35)]
masa = [ds.cell(row=r, column=4).value for r in range(5, 35)]
cek("Nilai Kinerja bulat 60-98",
    all(isinstance(v, int) and 60 <= v <= 98 for v in kinerja))
cek("Kehadiran bulat 75-100",
    all(isinstance(v, int) and 75 <= v <= 100 for v in kehadiran))
cek("Masa Kerja bulat 1-15",
    all(isinstance(v, int) and 1 <= v <= 15 for v in masa))

# Sel jawaban E-H baris 5-34: kosong + kuning; sel kosong lain hanya pasangan merge.
kuning_buruk = []
for r in range(5, 35):
    for c in range(5, 9):
        cell = ds.cell(row=r, column=c)
        if cell.value is not None or cell.fill.fgColor.rgb != "00FFF3B0":
            kuning_buruk.append((r, c, cell.value, cell.fill.fgColor.rgb))
cek("E-H baris 5-34 kosong+kuning", not kuning_buruk, str(kuning_buruk[:5]))
cek("format Skor Akhir 0.0",
    all(ds.cell(row=r, column=6).number_format == "0.0" for r in range(5, 35)))
merged = set()
for ws in wb.worksheets:
    for rng in ws.merged_cells.ranges:
        for row in ws[rng.coord]:
            for cell in row:
                if cell.coordinate != rng.start_cell.coordinate:
                    merged.add((ws.title, cell.coordinate))
kosong_lain = []
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None and (ws.title, cell.coordinate) not in merged:
                if ws.title == "Penilaian Promosi" and 5 <= cell.row <= 34 and 5 <= cell.column <= 8:
                    continue  # sel jawaban, sudah diperiksa
                if ws.title == "Instruksi" and cell.row in (3, 11, 15, 24):
                    continue  # baris pemisah yang disengaja, sama seperti pola M-04
                kosong_lain.append((ws.title, cell.coordinate))
cek("tidak ada sel kosong lain", not kosong_lain, str(kosong_lain[:10]))

# Rumus terisi di template harus 0.
n_form = sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row
             if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi di template", n_form == 0, f"formulas={n_form}")

print("== hitung ulang independen vs meta.json ==")
hitung = []
for n, k, h, m in zip(nama, kinerja, kehadiran, masa):
    smk = min(m * 10, 100)
    akhir = Fraction(k, 2) + Fraction(3 * h, 10) + Fraction(smk, 5)
    hitung.append({"nama": n, "kinerja": k, "kehadiran": h, "masa": m,
                   "skor_masa_kerja": smk, "skor_akhir": akhir})
cek("semua Skor Akhir berbeda", len({d["skor_akhir"] for d in hitung}) == 30)
terurut = sorted(hitung, key=lambda d: -d["skor_akhir"])
for i, d in enumerate(terurut, 1):
    d["peringkat"] = i
    d["rekomendasi"] = "Diusulkan" if (i <= 5 and d["kehadiran"] > 90) else "Belum"
by_nama = {d["nama"]: d for d in terurut}
meta_harapan = {d["nama"]: d for d in meta["karyawan_harapan"]}
cek("meta karyawan_harapan 30 entri", len(meta["karyawan_harapan"]) == 30)
beda = []
for n in nama:
    m = meta_harapan[n]
    d = by_nama[n]
    if (m["nilai_kinerja"] != d["kinerja"] or m["kehadiran"] != d["kehadiran"]
            or m["masa_kerja"] != d["masa"]
            or m["skor_masa_kerja"] != d["skor_masa_kerja"]
            or Fraction(str(m["skor_akhir"])) != d["skor_akhir"]
            or m["peringkat"] != d["peringkat"]
            or m["rekomendasi"] != d["rekomendasi"]):
        beda.append(n)
cek("karyawan_harapan == hitung independen", not beda, str(beda))
cek("jumlah_diusulkan meta == 4", meta["jumlah_diusulkan"] == 4)
cek("jumlah Diusulkan hitung == 4",
    sum(1 for d in terurut if d["rekomendasi"] == "Diusulkan") == 4)
cek("tepat 1 dari 5 besar berkehadiran 90 dan Belum",
    [d["nama"] for d in terurut if d["peringkat"] <= 5 and d["kehadiran"] == 90] == ["Joko Santoso"]
    and by_nama["Joko Santoso"]["rekomendasi"] == "Belum")
cek("ada peringkat 6+ berkehadiran >90 dan Belum",
    any(d["peringkat"] >= 6 and d["kehadiran"] > 90 and d["rekomendasi"] == "Belum"
        for d in terurut))
cek("4 Diusulkan = Maya, Dian, Rizky, Dedi",
    sorted(d["nama"] for d in terurut if d["rekomendasi"] == "Diusulkan") ==
    sorted(["Maya Anggraini", "Dian Cahyono", "Rizky Ananda", "Dedi Supriadi"]))

print(f"\n{ok} LULUS, {len(fail)} GAGAL")
if fail:
    print("GAGAL:", fail)
    raise SystemExit(1)
