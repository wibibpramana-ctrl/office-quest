#!/usr/bin/env python3
"""Verifikasi independen X-14 (tidak mengimpor generator).

Membaca .xlsx dari disk, menghitung ulang semua jawaban dengan Fraction dari
data mentah sheet Data Pelanggan, membandingkan dengan meta.json.
"""
import json
import os
import re
import sys
from decimal import Decimal, ROUND_HALF_UP
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-14-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")
YELLOW = "FFF3B0"

ok = 0
fail = 0


def cek(nama, syarat, detail=""):
    global ok, fail
    if syarat:
        ok += 1
        print("  LULUS", nama)
    else:
        fail += 1
        print("  GAGAL", nama, "::", detail)


def is_yellow(cell):
    try:
        return str(cell.fill.fgColor.rgb)[-6:].upper() == YELLOW
    except Exception:
        return False


def bulat_2dp(frac):
    d = (Decimal(frac.numerator) / Decimal(frac.denominator)).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP)
    return float(d)


def cek_argumen_rumus(teks):
    """Daftar fungsi yang jumlah argumennya salah (parser kedalaman kurung)."""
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
        batas = {"ROUND": 2, "IF": 3, "COUNTIF": 2, "SUMIF": 2, "SUM": 1, "MIN": 1}
        if fn in batas and nargs != batas[fn]:
            salah.append("%s punya %d argumen (harusnya %d): ...%s..." % (
                fn, nargs, batas[fn], teks[max(0, m.start() - 10):k + 5]))
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-14 ==")
cek("3 sheet nama benar", wb.sheetnames == ["Instruksi", "Data Pelanggan", "Analisis Cohort"],
    str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul", ws_i["A1"].value == "X-14 — Analisis Cohort Pelanggan SaaS: Churn dan Nilai Seumur Hidup",
    str(ws_i["A1"].value))
cek("subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-14", "Ekstra Sulit", "Rina", "Studi Kasus — Analisis Data Bisnis Digital",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)",
     "Skor ≥ 80, termasuk keputusan kanal yang sesuai angka LTV/CAC hitungan sendiri",
     "Tabel cohort adalah format analisis standar di perusahaan teknologi sungguhan."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode/tingkat/hadiah/skor", meta.get("kode_tantangan") == "X-14"
    and meta.get("tingkat") == "Ekstra Sulit" and meta.get("hadiah_koin") == 15000
    and meta.get("skor_minimum") == 80,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("meta sheets/slug", meta.get("sheets") == ["Instruksi", "Data Pelanggan", "Analisis Cohort"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-14-office-quest", str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("0 rumus terisi", n_rumus == 0, "rumus=%d" % n_rumus)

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
teks_instruksi = "\n".join(str(ws_i.cell(r, 1).value or "") for r in range(1, ws_i.max_row + 1))
cek("contoh rumus kunci ada persis",
    all(f in teks_instruksi for f in ["=C6/$B6", "=N6/$B6", "=1-O6", "=1-P6/O6",
                                       "=SUM(O6:Z6)", "=E20*D20", "=F20/G20",
                                       '=IF(H20<1,"Hentikan","Lanjutkan")',
                                       "=MIN(H20:H23)", "=SUM(C20:C23)"]),
    "ada contoh rumus yang hilang/berbeda")

# ---- Data mentah ----
ws_d = wb["Data Pelanggan"]
cohorts = []
for r in range(6, 10):
    cohorts.append({"cohort": ws_d.cell(r, 1).value, "kanal": ws_d.cell(r, 2).value,
                    "ukuran": ws_d.cell(r, 3).value, "cac": ws_d.cell(r, 4).value,
                    "arpu": ws_d.cell(r, 5).value})
for i, c_ in enumerate(cohorts):
    c_["aktif"] = [ws_d.cell(13 + i, col).value for col in range(2, 14)]
cek("4 cohort, kanal berbeda", len(cohorts) == 4
    and len({c_["kanal"] for c_ in cohorts}) == 4,
    str([c_["kanal"] for c_ in cohorts]))
cek("total pelanggan 400", sum(c_["ukuran"] for c_ in cohorts) == 400,
    str(sum(c_["ukuran"] for c_ in cohorts)))
cek("ARPU sama 200.000 semua cohort", all(c_["arpu"] == 200000 for c_ in cohorts),
    str([c_["arpu"] for c_ in cohorts]))
cek("CAC berbeda tiap kanal", len({c_["cac"] for c_ in cohorts}) == 4,
    str([c_["cac"] for c_ in cohorts]))
cek("aktif tidak naik; Bulan 1 < ukuran",
    all(all(c_["aktif"][i] >= c_["aktif"][i + 1] for i in range(11))
        and c_["aktif"][0] < c_["ukuran"] for c_ in cohorts),
    "ada aktif naik atau Bulan 1 >= ukuran")

# ---- Hitung ulang independen ----
ch = {e["cohort"]: e for e in meta.get("cohort_harapan", [])}
lh = {e["cohort"]: e for e in meta.get("ltv_harapan", [])}
bad = []
rasio = []
for c_ in cohorts:
    uk = c_["ukuran"]
    akt = c_["aktif"]
    ret = [Fraction(a, uk) for a in akt]
    churn = [1 - ret[0]] + [1 - ret[i] / ret[i - 1] for i in range(1, 12)]
    jr = sum(ret)
    ltv = 200000 * jr
    ltv_cac = bulat_2dp(Fraction(int(ltv), c_["cac"]))
    rasio.append(ltv_cac)
    e = ch.get(c_["cohort"], {})
    if e.get("kanal") != c_["kanal"] or e.get("ukuran_cohort") != uk or e.get("cac") != c_["cac"] \
            or e.get("arpu") != 200000 or e.get("aktif") != akt:
        bad.append((c_["cohort"], "data meta tidak sama dengan file"))
    if e.get("retensi_persen") != [a * 100 // uk for a in akt]:
        bad.append((c_["cohort"], "retensi", e.get("retensi_persen")))
    if e.get("churn_persen") != [bulat_2dp(x * 100) for x in churn]:
        bad.append((c_["cohort"], "churn", e.get("churn_persen")))
    le = lh.get(c_["cohort"], {})
    if le.get("jumlah_retensi") != float(jr) or le.get("ltv") != int(ltv) \
            or le.get("ltv_cac") != ltv_cac \
            or le.get("keputusan") != ("Hentikan" if ltv_cac < 1 else "Lanjutkan"):
        bad.append((c_["cohort"], "ltv", le, float(jr), int(ltv), ltv_cac))
cek("meta cohort 4x12 (retensi+churn) = hitungan independen", not bad,
    str(bad[:4]) + (" ... total %d" % len(bad) if len(bad) > 4 else ""))
cek("tepat 1 kanal LTV/CAC < 1, 3 kanal > 1",
    len([r for r in rasio if r < 1]) == 1 and len([r for r in rasio if r > 1]) == 3,
    str(rasio))
cek("keempat rasio berbeda dan jelas terpisah", len(set(rasio)) == 4
    and min(abs(rasio[i] - rasio[j]) for i in range(4) for j in range(i + 1, 4)) >= 0.5,
    str(rasio))
cek("semua LTV bilangan bulat",
    all(isinstance(lh[c_["cohort"]].get("ltv"), int) for c_ in cohorts), "ada LTV bukan int")
cek("keputusan konsisten dengan rasio (Hentikan <=> < 1)",
    all((lh[c_["cohort"]]["keputusan"] == "Hentikan") == (lh[c_["cohort"]]["ltv_cac"] < 1)
        for c_ in cohorts), "ada keputusan tidak konsisten")
rek = meta.get("rekap_harapan", {})
cek("rekap = hitungan",
    rek.get("kanal_dihentikan") == "Iklan Berbayar" and rek.get("ltv_cac_terendah") == min(rasio)
    and rek.get("total_pelanggan") == 400,
    str(rek))

# ---- Sel jawaban kuning kosong ----
ws_a = wb["Analisis Cohort"]
jawab_a = [(r, c) for r in range(6, 10) for c in range(15, 27)]       # retensi 48
jawab_a += [(r, c) for r in range(13, 17) for c in range(2, 14)]      # churn 48
jawab_a += [(r, c) for r in range(20, 24) for c in (4, 6, 8, 9)]      # LTV 16
jawab_a += [(26, 2), (27, 2), (28, 2)]                               # rekap 3
cek("115 sel jawaban kuning kosong (48+48+16+3)",
    len(jawab_a) == 115 and all(ws_a.cell(r, c).value is None and is_yellow(ws_a.cell(r, c))
                                for r, c in jawab_a),
    "n=%d" % len(jawab_a))
cek("Blok Retensi meniru data (cohort, ukuran, aktif)",
    all(ws_a.cell(r, 1).value == cohorts[r - 6]["cohort"]
        and ws_a.cell(r, 2).value == cohorts[r - 6]["ukuran"]
        and all(ws_a.cell(r, c).value == cohorts[r - 6]["aktif"][c - 3] for c in range(3, 15))
        for r in range(6, 10)),
    "ada data Blok Retensi yang tidak sama dengan Data sheet")
cek("Blok LTV meniru data (cohort, kanal, ukuran, ARPU, CAC)",
    all(ws_a.cell(r, 1).value == cohorts[r - 20]["cohort"]
        and ws_a.cell(r, 2).value == cohorts[r - 20]["kanal"]
        and ws_a.cell(r, 3).value == cohorts[r - 20]["ukuran"]
        and ws_a.cell(r, 5).value == 200000
        and ws_a.cell(r, 7).value == cohorts[r - 20]["cac"]
        for r in range(20, 24)),
    "ada data Blok LTV yang tidak sama dengan Data sheet")
stray = []
pemisah = {"Data Pelanggan": {10}, "Analisis Cohort": {10, 17, 24}}
# Area kosong di luar tabel yang lebih sempit (disengaja, pola blok Rekap X-07):
# Data: Tabel Cohort hanya memakai A:E (F:M baris 4-9 kosong); Analisis: Blok Churn
# hanya memakai A:M (N:Z baris 11-16 kosong); Blok LTV hanya A:I (J:Z baris 18-23
# kosong); Rekap hanya A:B (C:Z baris 25-28 kosong).
luar = {("Data Pelanggan", r, c) for r in range(4, 10) for c in range(6, 14)}
luar |= {("Analisis Cohort", r, c) for r in range(11, 17) for c in range(14, 27)}
luar |= {("Analisis Cohort", r, c) for r in range(18, 24) for c in range(10, 27)}
luar |= {("Analisis Cohort", r, c) for r in range(25, 29) for c in range(3, 27)}
for ws, jawab in ((ws_d, []), (ws_a, jawab_a)):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pemisah[ws.title]:
                continue
            if (ws.title, c.row, c.column) in luar:
                continue
            if c.value is None and (c.row, c.column) not in jawab:
                stray.append("%s!%s" % (ws.title, c.coordinate))
cek("tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print("\nTOTAL X-14: %d lulus, %d gagal" % (ok, fail))
sys.exit(1 if fail else 0)
