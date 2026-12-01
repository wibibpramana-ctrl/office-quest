#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Ekstra Sulit X-05 Office Quest (xlsx).

Membaca .xlsx dari disk dan menghitung ulang jawaban harapan dengan Fraction
(dari data mentah di sheet Laporan Pemilik) — TIDAK mengimpor generator.
Membandingkan dengan meta.json dan memeriksa struktur file.
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-05-office-quest.xlsx")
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


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-05 ==")
cek("3 sheet nama benar", wb.sheetnames == ["Instruksi", "Laporan Pemilik", "Normalisasi"],
    str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul", ws_i["A1"].value == "X-05 — Due Diligence Akuisisi UMKM", str(ws_i["A1"].value))
cek("subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] == [
    "X-05", "Ekstra Sulit", "Pak Bima", "Studi Kasus — Akuisisi / Due Diligence",
    "15.000 koin  (tanpa XP — XP hanya dari tugas harian) + EKS-12 Lencana Konsultan Internal",
    "Skor ≥ 85",
    "Inti due diligence sungguhan: laba yang dilaporkan bukan laba yang dibeli."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode", meta.get("kode_tantangan") == "X-05", str(meta.get("kode_tantangan")))
cek("meta tingkat", meta.get("tingkat") == "Ekstra Sulit", str(meta.get("tingkat")))
cek("meta hadiah", meta.get("hadiah_koin") == 15000, str(meta.get("hadiah_koin")))
cek("meta skor_minimum", meta.get("skor_minimum") == 85, str(meta.get("skor_minimum")))
cek("meta sheets", meta.get("sheets") == ["Instruksi", "Laporan Pemilik", "Normalisasi"],
    str(meta.get("sheets")))
cek("meta slug", meta.get("slug") == "tantangan-ekstra-sulit-x-05-office-quest", str(meta.get("slug")))
cek("meta item eksklusif", meta.get("hadiah_item_eksklusif") == "EKS-12 Lencana Konsultan Internal",
    str(meta.get("hadiah_item_eksklusif")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

# Contoh rumus di Instruksi: hanya token mirip rumus yang diperiksa petik keritingnya.
bad = []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad.append(m.group(0)[:80])
cek("contoh rumus pakai petik lurus", not bad, str(bad[:3]))

# ---------- Baca data mentah dari sheet Laporan Pemilik ----------
lp = wb["Laporan Pemilik"]
lr = {}   # tahun -> dict
for th, col in ((1, 2), (2, 3)):
    lr[th] = {
        "pendapatan": Fraction(lp.cell(7, col).value),
        "hpp": Fraction(lp.cell(8, col).value),
        "laba_kotor": Fraction(lp.cell(9, col).value),
        "gaji_karyawan": Fraction(lp.cell(10, col).value),
        "sewa": Fraction(lp.cell(11, col).value),
        "beban_lain": Fraction(lp.cell(12, col).value),
        "laba_bersih": Fraction(lp.cell(13, col).value),
    }
pk = {}
for th, col in ((1, 2), (2, 3)):
    pk[th] = {
        "pos": Fraction(lp.cell(17, col).value),
        "gaji_pemilik_bln": Fraction(lp.cell(18, col).value),
        "sewa_dicat_bln": Fraction(lp.cell(19, col).value),
        "sewa_pasar_bln": Fraction(lp.cell(20, col).value),
        "depresiasi": Fraction(lp.cell(21, col).value),
    }
cek("label Laporan Pemilik benar",
    [lp.cell(r, 1).value for r in range(7, 14)] ==
    ["Pendapatan", "HPP", "Laba Kotor", "Gaji Karyawan", "Sewa (dicatat)",
     "Beban Operasi Lain", "Laba Bersih"],
    str([lp.cell(r, 1).value for r in range(7, 14)]))
cek("label Data Pendukung benar",
    [lp.cell(r, 1).value for r in range(17, 22)] ==
    ["Penjualan menurut data kasir/POS (Rp)", "Gaji pemilik harga pasar (Rp/bulan)",
     "Sewa dicatat pemilik (Rp/bulan)", "Sewa harga pasar (Rp/bulan)",
     "Depresiasi peralatan (Rp/tahun)"],
    str([lp.cell(r, 1).value for r in range(17, 22)]))
for th in (1, 2):
    cek(f"T{th}: laba kotor = pendapatan - HPP",
        lr[th]["laba_kotor"] == lr[th]["pendapatan"] - lr[th]["hpp"], str(lr[th]["laba_kotor"]))
    cek(f"T{th}: laba bersih = laba kotor - semua beban",
        lr[th]["laba_bersih"] == lr[th]["laba_kotor"] - lr[th]["gaji_karyawan"]
        - lr[th]["sewa"] - lr[th]["beban_lain"], str(lr[th]["laba_bersih"]))
    cek(f"T{th}: sewa dicatat = sewa/bulan x 12",
        lr[th]["sewa"] == pk[th]["sewa_dicat_bln"] * 12, str(lr[th]["sewa"]))
    cek(f"T{th}: POS lebih rendah dari pendapatan dilaporkan",
        pk[th]["pos"] < lr[th]["pendapatan"], f"POS={pk[th]['pos']} lap={lr[th]['pendapatan']}")
cek("semua nilai kelipatan 1jt",
    all(v % 1000000 == 0 for th in (1, 2)
        for v in list(lr[th].values()) + list(pk[th].values())),
    "ada nilai bukan kelipatan 1jt")

# ---------- Hitung ulang normalisasi (independen) ----------
norm = {}
for th in (1, 2):
    tak = lr[th]["pendapatan"] - pk[th]["pos"]
    pend_t = lr[th]["pendapatan"] - tak
    lk_t = pend_t - lr[th]["hpp"]
    gaji_pm = pk[th]["gaji_pemilik_bln"] * 12
    tambah = (pk[th]["sewa_pasar_bln"] - pk[th]["sewa_dicat_bln"]) * 12
    lb_t = (lk_t - lr[th]["gaji_karyawan"] - gaji_pm - lr[th]["sewa"]
            - tambah - lr[th]["beban_lain"])
    ebitda = lb_t + pk[th]["depresiasi"]
    norm[th] = {
        "Pendapatan Dilaporkan": lr[th]["pendapatan"],
        "Penjualan Tak Terbukti": tak,
        "Pendapatan Ternormalisasi": pend_t,
        "HPP": lr[th]["hpp"],
        "Laba Kotor Ternormalisasi": lk_t,
        "Gaji Karyawan": lr[th]["gaji_karyawan"],
        "Gaji Pemilik Harga Pasar": gaji_pm,
        "Sewa Dilaporkan": lr[th]["sewa"],
        "Tambahan Sewa ke Harga Pasar": tambah,
        "Beban Operasi Lain": lr[th]["beban_lain"],
        "Laba Bersih Ternormalisasi": lb_t,
        "Depresiasi": pk[th]["depresiasi"],
        "EBITDA Ternormalisasi": ebitda,
    }
for kunci in ("Penjualan Tak Terbukti", "Gaji Pemilik Harga Pasar", "Tambahan Sewa ke Harga Pasar"):
    cek(f"penyesuaian {kunci}: tidak nol kedua tahun, berbeda antar tahun",
        norm[1][kunci] != 0 and norm[2][kunci] != 0 and norm[1][kunci] != norm[2][kunci],
        f"T1={norm[1][kunci]} T2={norm[2][kunci]}")
cek("EBITDA T1 162jt", norm[1]["EBITDA Ternormalisasi"] == Fraction(162000000),
    str(norm[1]["EBITDA Ternormalisasi"]))
cek("EBITDA T2 208jt", norm[2]["EBITDA Ternormalisasi"] == Fraction(208000000),
    str(norm[2]["EBITDA Ternormalisasi"]))
cek("EBITDA jauh lebih rendah dari laba dilaporkan",
    norm[1]["EBITDA Ternormalisasi"] < Fraction(7, 10) * lr[1]["laba_bersih"]
    and norm[2]["EBITDA Ternormalisasi"] < Fraction(7, 10) * lr[2]["laba_bersih"],
    f"T1 {norm[1]['EBITDA Ternormalisasi']} vs {lr[1]['laba_bersih']}; "
    f"T2 {norm[2]['EBITDA Ternormalisasi']} vs {lr[2]['laba_bersih']}")
cek("EBITDA T2 > T1", norm[2]["EBITDA Ternormalisasi"] > norm[1]["EBITDA Ternormalisasi"],
    f"{norm[1]['EBITDA Ternormalisasi']} vs {norm[2]['EBITDA Ternormalisasi']}")
harga_bawah = norm[2]["EBITDA Ternormalisasi"] * 3
harga_atas = norm[2]["EBITDA Ternormalisasi"] * 5
cek("harga bawah 624jt", harga_bawah == Fraction(624000000), str(harga_bawah))
cek("harga atas 1.040jt", harga_atas == Fraction(1040000000), str(harga_atas))
cek("harga bawah < atas", harga_bawah < harga_atas, f"{harga_bawah} vs {harga_atas}")

# ---------- Bandingkan dengan meta.json ----------
mh = {(e["tahun"], e["uraian"]): Fraction(e["nilai"]) for e in meta.get("normalisasi_harapan", [])}
cek("meta normalisasi_harapan 26 baris", len(mh) == 26, f"n={len(mh)}")
bad = []
for th in (1, 2):
    for uraian, v in norm[th].items():
        if mh.get((th, uraian)) != v:
            bad.append((th, uraian))
cek("meta normalisasi_harapan = hitungan independen", not bad, str(bad[:5]))
cek("meta ebitda_harapan",
    meta.get("ebitda_harapan") == {"tahun_1": 162000000, "tahun_2": 208000000},
    str(meta.get("ebitda_harapan")))
cek("meta laba_dilaporkan",
    meta.get("laba_dilaporkan") == {"tahun_1": 300000000, "tahun_2": 400000000},
    str(meta.get("laba_dilaporkan")))
cek("meta valuasi_harapan",
    meta.get("valuasi_harapan") == {"ebitda_dasar": 208000000, "harga_atas": 1040000000,
                                    "harga_bawah": 624000000, "kelipatan_atas": 5,
                                    "kelipatan_bawah": 3},
    str(meta.get("valuasi_harapan")))

# ---------- Sel jawaban kuning kosong ----------
ns = wb["Normalisasi"]
cek("label Normalisasi benar",
    [ns.cell(r, 1).value for r in range(6, 19)] == [
        "Pendapatan Dilaporkan", "Penjualan Tak Terbukti", "Pendapatan Ternormalisasi",
        "HPP", "Laba Kotor Ternormalisasi", "Gaji Karyawan", "Gaji Pemilik Harga Pasar",
        "Sewa Dilaporkan", "Tambahan Sewa ke Harga Pasar", "Beban Operasi Lain",
        "Laba Bersih Ternormalisasi", "Depresiasi", "EBITDA Ternormalisasi"],
    str([ns.cell(r, 1).value for r in range(6, 19)]))
TERISI = {"Pendapatan Dilaporkan", "HPP", "Gaji Karyawan", "Sewa Dilaporkan",
          "Beban Operasi Lain", "Depresiasi"}
jawab = []
for r in range(6, 19):
    if ns.cell(r, 1).value not in TERISI:
        jawab += [(r, 2), (r, 3)]
cek("14 sel jawaban tabel kuning kosong",
    len(jawab) == 14 and all(ns.cell(r, c).value is None and is_yellow(ns.cell(r, c))
                             for r, c in jawab),
    f"n={len(jawab)}")
cek("6 baris TERISI berisi nilai (bukan kuning)",
    all(ns.cell(r, c).value is not None and not is_yellow(ns.cell(r, c))
        for r in range(6, 19) if ns.cell(r, 1).value in TERISI for c in (2, 3)),
    "ada sel TERISI kosong/kuning")
cek("2 sel jawaban Valuasi kuning kosong",
    ns.cell(23, 3).value is None and is_yellow(ns.cell(23, 3))
    and ns.cell(25, 3).value is None and is_yellow(ns.cell(25, 3)),
    f"C23={ns.cell(23, 3).value} C25={ns.cell(25, 3).value}")
cek("sel TERISI Valuasi berisi nilai",
    ns.cell(21, 3).value == 208000000 and ns.cell(22, 3).value == 3 and ns.cell(24, 3).value == 5,
    f"C21={ns.cell(21, 3).value} C22={ns.cell(22, 3).value} C24={ns.cell(24, 3).value}")
cek("label Valuasi benar",
    [ns.cell(r, 1).value for r in range(21, 26)] ==
    ["EBITDA Tahun 2 (dasar valuasi)", "Kelipatan bawah (3×)", "Harga Beli Wajar — Bawah",
     "Kelipatan atas (5×)", "Harga Beli Wajar — Atas"],
    str([ns.cell(r, 1).value for r in range(21, 26)]))

# Tidak ada sel kosong lain (kecuali pengikut merge + baris pemisah kosong penuh).
for nama_ws, ws, jawab_set, pisah in (
        ("Laporan Pemilik", lp, set(), {4, 14}),
        ("Normalisasi", ns, set(jawab) | {(23, 3), (25, 3)}, {4, 19})):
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
