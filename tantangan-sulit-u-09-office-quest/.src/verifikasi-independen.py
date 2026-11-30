#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-09 Office Quest.

Membaca .xlsx dari disk, menghitung ulang jawaban dari data di file (aritmetika
bulat, bukan salinan generator), lalu membandingkannya dengan meta.json.
Juga memeriksa struktur sheet, sel jawaban kuning+kosong, contoh rumus di
Instruksi (petik lurus di dalam rumus), dan tidak adanya rumus terisi.
"""
import json
import os
import re
from fractions import Fraction

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-09-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

YELLOW = "00FFF3B0"
cek = []


def lapor(nama, ok, detail=""):
    cek.append((nama, ok, detail))
    print(("LOLOS  " if ok else "GAGAL  ") + nama + (f" — {detail}" if detail else ""))


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

# --- 1. Struktur sheet ---
lapor("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Simulasi Harga"], str(wb.sheetnames))
ws = wb["Instruksi"]
ds = wb["Simulasi Harga"]

# --- 2. Instruksi: judul, subjudul, 7 info ---
lapor("judul Instruksi", ws["A1"].value == "U-09 — Simulasi Harga Toko Miko", repr(ws["A1"].value))
lapor("subjudul DRAFT tanpa 'Contoh'",
     ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
     and "Contoh" not in (ws["A2"].value or ""), repr(ws["A2"].value))
info_harapan = [
    ("Kode tantangan", "U-09"), ("Tingkat", "Sulit"), ("Pemberi", "Miko"),
    ("Jenis", "Keuangan & Anggaran / Analisis"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70, termasuk rekomendasi yang sesuai dengan angka hasil hitungan sendiri"),
    ("Perkiraan", "Tantangan penalaran bisnis; jawaban teks dinilai dari kesesuaian dengan tabel."),
]
info_ok = all(
    ws.cell(row=4 + i, column=1).value == lab and ws.cell(row=4 + i, column=3).value == val
    for i, (lab, val) in enumerate(info_harapan)
)
lapor("7 baris info persis", info_ok)

# --- 3. Contoh rumus di Instruksi: ada + petik lurus di dalam rumus ---
teks_instruksi = "\n".join(
    str(ws.cell(row=r, column=1).value)
    for r in range(1, ws.max_row + 1)
    if ws.cell(row=r, column=1).value
)
rumus_harapan = ["=C5-B5", "=E5*D5", "=C5*1,05", "=(G5-B5)*D5", "=C5*1,10",
                 "=(I5-B5)*D5", "=SUM(F5:F14)", "=SUM(H5:H14)", "=SUM(J5:J14)"]
for rum in rumus_harapan:
    lapor(f"contoh rumus ada: {rum}", rum in teks_instruksi)
# Petik keriting hanya boleh di prosa, bukan di dalam substring rumus.
curly_di_rumus = False
for m in re.finditer(r"=[A-Z0-9(),$*+\-/.]+", teks_instruksi):
    if "“" in m.group(0) or "”" in m.group(0):
        curly_di_rumus = True
lapor("tidak ada petik keriting di dalam rumus", not curly_di_rumus)
lapor("Instruksi menyebut jumlah terjual tetap",
     "Jumlah terjual dianggap TETAP di semua skenario" in teks_instruksi)

# --- 4. Header + data Simulasi Harga ---
header_harapan = ["Barang", "Harga Pokok (Rp)", "Harga Sekarang (Rp)", "Jumlah Terjual (per bulan)",
                  "Laba per Unit Sekarang (Rp)", "Laba Sekarang (Rp)",
                  "Harga Usulan +5% (Rp)", "Laba Usulan +5% (Rp)",
                  "Harga Usulan +10% (Rp)", "Laba Usulan +10% (Rp)"]
lapor("header Simulasi Harga persis",
     [ds.cell(row=4, column=c).value for c in range(1, 11)] == header_harapan)
nama = [ds.cell(row=r, column=1).value for r in range(5, 15)]
lapor("tepat 10 baris barang, nama unik", len(nama) == 10 and len(set(nama)) == 10, str(nama))
pokok = [ds.cell(row=r, column=2).value for r in range(5, 15)]
sekarang = [ds.cell(row=r, column=3).value for r in range(5, 15)]
qty = [ds.cell(row=r, column=4).value for r in range(5, 15)]
lapor("Harga Pokok kelipatan 1.000",
     all(isinstance(v, int) and v % 1000 == 0 for v in pokok), str(pokok))
lapor("Harga Sekarang kelipatan 1.000",
     all(isinstance(v, int) and v % 1000 == 0 for v in sekarang), str(sekarang))
lapor("Jumlah Terjual bulat 20-200",
     all(isinstance(v, int) and 20 <= v <= 200 for v in qty), str(qty))

# --- 5. Sel jawaban kuning + kosong ---
def kuning_kosong(cell):
    return cell.value is None and cell.fill.fgColor.rgb == YELLOW


bad = []
for r in range(5, 15):
    for c in range(5, 11):
        if not kuning_kosong(ds.cell(row=r, column=c)):
            bad.append((r, c, ds.cell(row=r, column=c).value))
lapor("60 sel jawaban tabel (E-J) kuning+kosong", not bad, str(bad[:5]))
lapor("sel Total Laba Sekarang (F17) kuning+kosong", kuning_kosong(ds.cell(row=17, column=6)))
lapor("sel Total Laba +5% (H18) kuning+kosong", kuning_kosong(ds.cell(row=18, column=8)))
lapor("sel Total Laba +10% (J19) kuning+kosong", kuning_kosong(ds.cell(row=19, column=10)))
lapor("sel Rekomendasi (D22, merged) kuning+kosong", kuning_kosong(ds.cell(row=22, column=4)))

# --- 6. Tidak ada sel kosong lain (di luar yang disengaja) ---
# Yang disengaja kosong: pasangan merge (sel non-kiri-atas dari range merge),
# baris pemisah 15 dan 20 di Simulasi Harga, baris pemisah Instruksi 3/11/15/23,
# sel di kanan sel jawaban Rekap (baris 17-19: isi baris berakhir di sel jawaban),
# dan sel jawaban kuning (sudah dicek terpisah).
merged_partner = set()
for wsn in wb.sheetnames:
    for rng in wb[wsn].merged_cells.ranges:
        # openpyxl 3.1.2: rng.cells menghasilkan tuple (baris, kolom);
        # elemen pertama = kiri atas range merge.
        cells = list(rng.cells)
        for (rr, cc) in cells[1:]:
            merged_partner.add((wsn, rr, cc))
rekap_jawab = {17: 6, 18: 8, 19: 10}  # baris -> kolom sel jawaban Rekap
pembohong = []
for wsn in wb.sheetnames:
    w = wb[wsn]
    for row in w.iter_rows():
        for c in row:
            if c.value is None or c.value == "":
                if (wsn, c.row, c.column) in merged_partner:
                    continue
                if wsn == "Simulasi Harga" and c.row in (15, 20):
                    continue
                if wsn == "Simulasi Harga" and c.row in rekap_jawab and c.column > rekap_jawab[c.row]:
                    continue
                if wsn == "Instruksi" and c.row in (3, 11, 15, 23):
                    continue
                if c.fill.fgColor.rgb == YELLOW:
                    continue
                pembohong.append((wsn, c.row, c.column))
lapor("tidak ada sel kosong lain", not pembohong, str(pembohong[:10]))

# --- 7. Hitung ulang independen (aritmetika bulat via Fraction) ---
harapan = []
for n, p, s, q in zip(nama, pokok, sekarang, qty):
    lpu = s - p
    laba = lpu * q
    h5 = Fraction(s * 105, 100)
    l5 = (h5 - p) * q
    h10 = Fraction(s * 110, 100)
    l10 = (h10 - p) * q
    harapan.append({
        "barang": n, "laba_per_unit_sekarang": lpu, "laba_sekarang": laba,
        "harga_usulan_5": h5, "laba_usulan_5": l5,
        "harga_usulan_10": h10, "laba_usulan_10": l10,
    })
cocok = True
for exp, got in zip(harapan, meta["barang_harapan"]):
    for k in ("laba_per_unit_sekarang", "laba_sekarang", "laba_usulan_5", "laba_usulan_10"):
        if exp[k] != got[k]:
            cocok = False
            print("  selisih", exp["barang"], k, "harapan", exp[k], "meta", got[k])
    for k in ("harga_usulan_5", "harga_usulan_10"):
        if Fraction(got[k]) != exp[k]:
            cocok = False
            print("  selisih", exp["barang"], k, "harapan", exp[k], "meta", got[k])
    if exp["barang"] != got["barang"]:
        cocok = False
        print("  selisih nama", exp["barang"], got["barang"])
lapor("barang_harapan == hitungan independen", cocok)
tot_skr = sum(h["laba_sekarang"] for h in harapan)
tot_5 = sum(h["laba_usulan_5"] for h in harapan)
tot_10 = sum(h["laba_usulan_10"] for h in harapan)
lapor("total_laba_sekarang cocok", meta["total_laba_sekarang"] == tot_skr, f"{tot_skr}")
lapor("total_laba_5 cocok", meta["total_laba_5"] == tot_5, f"{tot_5}")
lapor("total_laba_10 cocok", meta["total_laba_10"] == tot_10, f"{tot_10}")
lapor("total_laba_10 > total_laba_5 > total_laba_sekarang",
     tot_10 > tot_5 > tot_skr, f"{tot_skr} < {tot_5} < {tot_10}")

# --- 8. Rancangan: 3 rugi, 1 pulih di +10%, 2 tetap rugi ---
rugi_skr = [h for h in harapan if h["laba_per_unit_sekarang"] < 0]
lapor("tepat 3 barang rugi sekarang", len(rugi_skr) == 3,
     str([h["barang"] for h in rugi_skr]))
pulih = [h for h in rugi_skr if h["laba_usulan_5"] < 0 < h["laba_usulan_10"]]
lapor("tepat 1 rugi yang +5% masih rugi tapi +10% untung", len(pulih) == 1,
     str([h["barang"] for h in pulih]))
tetap_rugi = [h for h in rugi_skr if h["laba_usulan_10"] < 0]
lapor("2 barang rugi lainnya tetap rugi di +10%", len(tetap_rugi) == 2,
     str([h["barang"] for h in tetap_rugi]))
lapor("semua harga usulan bilangan bulat",
     all(h["harga_usulan_5"].denominator == 1 and h["harga_usulan_10"].denominator == 1
         for h in harapan))

# --- 9. Rekomendasi arah di meta ---
rek = meta["rekomendasi_arah"]
lapor("rekomendasi_arah: naik 10% (total tertinggi)", "10%" in rek and "4.651.000" in rek)
lapor("rekomendasi_arah menyebut 2 barang tetap rugi",
     "Teh Hijau Sachet" in rek and "Susu UHT 1 L" in rek)

# --- 10. Meta dasar + tidak ada rumus terisi ---
lapor("meta kode/tingkat/hadiah/skor",
     meta["kode_tantangan"] == "U-09" and meta["tingkat"] == "Sulit"
     and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 70
     and meta["sheets"] == ["Instruksi", "Simulasi Harga"]
     and meta["slug"] == "tantangan-sulit-u-09-office-quest")
n_form = sum(
    1 for wsn in wb.sheetnames for row in wb[wsn].iter_rows() for c in row
    if isinstance(c.value, str) and c.value.startswith("=")
)
lapor("0 rumus terisi di template", n_form == 0, f"rumus: {n_form}")

print()
gagal = [c for c in cek if not c[1]]
print(f"HASIL: {len(cek) - len(gagal)}/{len(cek)} cek lolos")
if gagal:
    print("GAGAL:", [g[0] for g in gagal])
    raise SystemExit(1)
