#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Ekstra Sulit X-08 Office Quest (xlsx).

Membaca .xlsx dari disk dan menghitung ulang jawaban harapan dengan Fraction
(dari data mentah di sheet Data Penjualan & Biaya) — TIDAK mengimpor generator.
Membandingkan dengan meta.json dan memeriksa struktur file. Contoh rumus di
Instruksi diperiksa dengan parser kedalaman kurung (jumlah argumen fungsi
harus benar; pelajaran X-07: koma desimal "1,5" merusak rumus).
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-08-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")
YELLOW = "FFF3B0"

ok = 0
fail = 0


def cek(nama, syarat, detail=""):
    global ok, fail
    if syarat:
        ok += 1
        print(f"  LULUS {nama}")
    else:
        fail += 1
        print(f"  GAGAL {nama} :: {detail}")


def is_yellow(cell):
    try:
        return str(cell.fill.fgColor.rgb)[-6:].upper() == YELLOW
    except Exception:
        return False


def cek_argumen_rumus(teks):
    """Periksa jumlah argumen tiap panggilan fungsi dengan kedalaman kurung."""
    salah = []
    for m in re.finditer(r"([A-Z][A-Z0-9.]*)\(", teks):
        fn = m.group(1)
        j = m.end()
        depth = 1
        koma = 0
        k = j
        while k < len(teks) and depth > 0:
            ch = teks[k]
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "," and depth == 1:
                koma += 1
            k += 1
        nargs = koma + 1
        batas = {"ROUND": 2, "IF": 3, "COUNTIF": 2, "SUMIF": 2, "SUM": None}
        if fn in batas and batas[fn] is not None and nargs != batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {batas[fn]}): "
                         f"...{teks[max(0, m.start() - 10):k + 5]}...")
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-08 ==")
cek("3 sheet nama benar", wb.sheetnames == ["Instruksi", "Data Penjualan & Biaya", "Rekonsiliasi"],
    str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul", ws_i["A1"].value == "X-08 — Rekonsiliasi Pajak: PPN dan Ekualisasi Fiskal",
    str(ws_i["A1"].value))
cek("subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] == [
    "X-08", "Ekstra Sulit", "Pak Bima", "Studi Kasus — Perpajakan",
    "15.000 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Skor ≥ 85",
    "Daftar biaya mana yang dikoreksi ditulis di brief; yang diuji penyusunan rekonsiliasinya sampai balance."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode", meta.get("kode_tantangan") == "X-08", str(meta.get("kode_tantangan")))
cek("meta tingkat", meta.get("tingkat") == "Ekstra Sulit", str(meta.get("tingkat")))
cek("meta hadiah", meta.get("hadiah_koin") == 15000, str(meta.get("hadiah_koin")))
cek("meta skor_minimum", meta.get("skor_minimum") == 85, str(meta.get("skor_minimum")))
cek("meta sheets", meta.get("sheets") == ["Instruksi", "Data Penjualan & Biaya", "Rekonsiliasi"],
    str(meta.get("sheets")))
cek("meta slug", meta.get("slug") == "tantangan-ekstra-sulit-x-08-office-quest",
    str(meta.get("slug")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

# Contoh rumus di Instruksi: petik lurus + argumen fungsi benar.
bad_q, bad_a = [], []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad_q.append(m.group(0)[:80])
            bad_a += cek_argumen_rumus(c.value)
cek("contoh rumus pakai petik lurus", not bad_q, str(bad_q[:3]))
cek("contoh rumus argumen fungsinya benar", not bad_a, str(bad_a[:3]))

# ---------- Baca data mentah dari sheet Data Penjualan & Biaya ----------
dt = wb["Data Penjualan & Biaya"]
cek("label Penjualan benar",
    [dt.cell(r, 1).value for r in (7, 8, 9, 10)] ==
    ["Penjualan Kena PPN", "Penjualan Tidak Kena PPN", "Ekspor (Tarif 0%)",
     "Total Penjualan menurut Laporan Keuangan"],
    str([dt.cell(r, 1).value for r in (7, 8, 9, 10)]))
cek("label PPN Masukan & Setoran benar",
    [dt.cell(r, 1).value for r in (14, 15, 16)] ==
    ["PPN Masukan Bisa Dikreditkan", "PPN Masukan Tidak Bisa Dikreditkan",
     "PPN Sudah Disetor menurut SPT"],
    str([dt.cell(r, 1).value for r in (14, 15, 16)]))
cek("label Laba benar",
    [dt.cell(r, 1).value for r in (20, 21)] == ["Laba Komersial", "Laba Fiskal menurut SPT"],
    str([dt.cell(r, 1).value for r in (20, 21)]))
cek("label Daftar Biaya benar",
    [dt.cell(r, 1).value for r in range(25, 32)] ==
    ["Biaya Entertainment", "Sumbangan", "Denda Pajak", "Penyusutan Komersial",
     "Penyusutan Fiskal", "Dividen dari Anak Perusahaan", "Gaji Karyawan"],
    str([dt.cell(r, 1).value for r in range(25, 32)]))
cek("aturan fiskal tertulis jelas di Daftar Biaya",
    all(dt.cell(r, 3).value for r in range(25, 32))
    and "50%" in dt.cell(25, 3).value and "100%" in dt.cell(26, 3).value
    and "100%" in dt.cell(27, 3).value and "koreksi 0" in dt.cell(31, 3).value,
    str([dt.cell(r, 3).value for r in range(25, 32)]))

kena = Fraction(dt.cell(7, 2).value)
tidak = Fraction(dt.cell(8, 2).value)
ekspor = Fraction(dt.cell(9, 2).value)
total_lap = Fraction(dt.cell(10, 2).value)
masuk_kredit = Fraction(dt.cell(14, 2).value)
masuk_tidak = Fraction(dt.cell(15, 2).value)
disetor = Fraction(dt.cell(16, 2).value)
laba_kom = Fraction(dt.cell(20, 2).value)
laba_fiskal_spt = Fraction(dt.cell(21, 2).value)
biaya = {dt.cell(r, 1).value: Fraction(dt.cell(r, 2).value) for r in range(25, 32)}
cek("jumlah 3 kelompok penjualan = total laporan keuangan",
    kena + tidak + ekspor == total_lap, f"{kena}+{tidak}+{ekspor} vs {total_lap}")
cek("semua nilai kelipatan 1jt",
    all(v % 1000000 == 0 for v in [kena, tidak, ekspor, total_lap, masuk_kredit,
                                    masuk_tidak, disetor, laba_kom, laba_fiskal_spt]
        + list(biaya.values())),
    "ada nilai bukan kelipatan 1jt")

# ---------- Hitung ulang (independen) ----------
ppn_kel = kena * Fraction(11, 100)
total_jual = kena + tidak + ekspor
sel_penj = total_jual - total_lap
ppn_kb = ppn_kel - masuk_kredit
sel_kurang = ppn_kb - disetor
kor = {
    "biaya_entertainment": biaya["Biaya Entertainment"] * Fraction(1, 2),
    "sumbangan": biaya["Sumbangan"],
    "denda_pajak": biaya["Denda Pajak"],
    "gaji_karyawan": Fraction(0),
    "penyusutan": -(biaya["Penyusutan Fiskal"] - biaya["Penyusutan Komersial"]),
    "dividen": -biaya["Dividen dari Anak Perusahaan"],
}
tot_pos = kor["biaya_entertainment"] + kor["sumbangan"] + kor["denda_pajak"] + kor["gaji_karyawan"]
tot_neg = kor["penyusutan"] + kor["dividen"]
laba_fiskal = laba_kom + tot_pos + tot_neg
sel_fiskal = laba_fiskal - laba_fiskal_spt
cek("PPN Keluaran 264jt", ppn_kel == Fraction(264000000), str(ppn_kel))
cek("Total Penjualan 3.400jt", total_jual == Fraction(3400000000), str(total_jual))
cek("Selisih Penjualan 0", sel_penj == 0, str(sel_penj))
cek("PPN Kurang Bayar 110jt", ppn_kb == Fraction(110000000), str(ppn_kb))
cek("PPN Kurang Bayar positif dan > disetor",
    ppn_kb > 0 and ppn_kb > disetor, f"kb={ppn_kb} disetor={disetor}")
cek("Selisih Kurang Setor 10jt (positif)", sel_kurang == Fraction(10000000) and sel_kurang > 0,
    str(sel_kurang))
cek("koreksi entertainment 30jt", kor["biaya_entertainment"] == Fraction(30000000),
    str(kor["biaya_entertainment"]))
cek("koreksi sumbangan 40jt", kor["sumbangan"] == Fraction(40000000), str(kor["sumbangan"]))
cek("koreksi denda 25jt", kor["denda_pajak"] == Fraction(25000000), str(kor["denda_pajak"]))
cek("koreksi gaji karyawan 0 (jebakan netral)", kor["gaji_karyawan"] == 0,
    str(kor["gaji_karyawan"]))
cek("koreksi penyusutan -30jt", kor["penyusutan"] == Fraction(-30000000),
    str(kor["penyusutan"]))
cek("koreksi dividen -50jt", kor["dividen"] == Fraction(-50000000), str(kor["dividen"]))
cek("total koreksi positif 95jt (tidak nol)", tot_pos == Fraction(95000000) and tot_pos != 0,
    str(tot_pos))
cek("total koreksi negatif -80jt (tidak nol)", tot_neg == Fraction(-80000000) and tot_neg != 0,
    str(tot_neg))
cek("Laba Fiskal 815jt (> 0)", laba_fiskal == Fraction(815000000) and laba_fiskal > 0,
    str(laba_fiskal))
cek("Selisih ekualisasi 0", sel_fiskal == 0, str(sel_fiskal))

# ---------- Bandingkan dengan meta.json ----------
ph = meta.get("ppn_harapan", {})
cek("meta ppn_harapan lengkap dan sama",
    ph.get("ppn_keluaran") == 264000000 and ph.get("ppn_masukan_kredit") == 154000000
    and ph.get("ppn_kurang_bayar") == 110000000 and ph.get("ppn_sudah_disetor") == 100000000
    and ph.get("selisih_kurang_setor") == 10000000 and ph.get("total_penjualan") == 3400000000
    and ph.get("selisih_penjualan") == 0 and ph.get("penjualan_kena_ppn") == 2400000000
    and ph.get("penjualan_tidak_kena_ppn") == 600000000 and ph.get("ekspor") == 400000000
    and ph.get("ppn_masukan_tidak_kredit") == 22000000
    and ph.get("total_penjualan_laporan") == 3400000000,
    str(ph))
fh = meta.get("fiskal_harapan", {})
cek("meta fiskal_harapan lengkap dan sama",
    fh.get("koreksi") == {"biaya_entertainment": 30000000, "denda_pajak": 25000000,
                          "dividen": -50000000, "gaji_karyawan": 0,
                          "penyusutan": -30000000, "sumbangan": 40000000}
    and fh.get("total_koreksi_positif") == 95000000
    and fh.get("total_koreksi_negatif") == -80000000
    and fh.get("laba_fiskal") == 815000000 and fh.get("laba_fiskal_spt") == 815000000
    and fh.get("laba_komersial") == 800000000 and fh.get("selisih") == 0,
    str(fh))

# ---------- Sel jawaban kuning kosong ----------
rk = wb["Rekonsiliasi"]
cek("label Rekonsiliasi Blok 1 benar",
    [rk.cell(r, 1).value for r in range(7, 19)] ==
    ["Penjualan Kena PPN", "PPN Keluaran", "Penjualan Tidak Kena PPN", "Ekspor (Tarif 0%)",
     "Total Penjualan", "Total Penjualan menurut Laporan Keuangan", "Selisih Penjualan",
     "PPN Masukan Bisa Dikreditkan", "PPN Masukan Tidak Bisa Dikreditkan", "PPN Kurang Bayar",
     "PPN Sudah Disetor menurut SPT", "Selisih Kurang Setor"],
    str([rk.cell(r, 1).value for r in range(7, 19)]))
cek("label Rekonsiliasi Blok 2 benar",
    [rk.cell(r, 1).value for r in (22, 24, 25, 26, 27, 28, 30, 31, 32, 33, 34, 35)] ==
    ["Laba Komersial", "Biaya Entertainment", "Sumbangan", "Denda Pajak", "Gaji Karyawan",
     "Total Koreksi Fiskal Positif", "Penyusutan", "Dividen dari Anak Perusahaan",
     "Total Koreksi Fiskal Negatif", "Laba Fiskal", "Laba Fiskal menurut SPT", "Selisih"],
    str([rk.cell(r, 1).value for r in (22, 24, 25, 26, 27, 28, 30, 31, 32, 33, 34, 35)]))
jawab = [(8, 2), (11, 2), (13, 2), (16, 2), (18, 2),
         (24, 2), (25, 2), (26, 2), (27, 2), (28, 2),
         (30, 2), (31, 2), (32, 2), (33, 2), (35, 2)]
cek("15 sel jawaban kuning kosong",
    len(jawab) == 15 and all(rk.cell(r, c).value is None and is_yellow(rk.cell(r, c))
                             for r, c in jawab),
    f"n={len(jawab)}")
TERISI_RK = {7, 9, 10, 12, 14, 15, 17, 22, 34}
cek("9 baris TERISI berisi nilai (bukan kuning)",
    all(rk.cell(r, 2).value is not None and not is_yellow(rk.cell(r, 2)) for r in TERISI_RK),
    "ada sel TERISI kosong/kuning")

# Tidak ada sel kosong lain (kecuali pengikut merge + baris pemisah kosong penuh).
for nama_ws, ws, jawab_set, pisah in (
        ("Data Penjualan & Biaya", dt, set(), {4, 11, 17, 22}),
        ("Rekonsiliasi", rk, set(jawab), {4, 19})):
    stray = []
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pisah:
                continue
            if c.value is None and (c.row, c.column) not in jawab_set:
                stray.append(c.coordinate)
    cek(f"tidak ada sel kosong lain di {nama_ws}", not stray, str(stray[:8]))

print(f"\nTOTAL: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
