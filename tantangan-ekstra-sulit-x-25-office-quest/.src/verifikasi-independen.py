#!/usr/bin/env python3
"""Verifikasi independen X-25 (Batch 4, Ekstra Sulit) oleh builder.
Membaca .xlsx dari disk, memposting jurnal ke trial balance dengan Fraction,
menghitung laba rugi -> neraca -> rasio (half-up 2 desimal) -> tren,
membandingkan dengan meta.json. BUKAN salinan generator.
"""
import json
import re
import sys
from decimal import Decimal, ROUND_HALF_UP
from fractions import Fraction

import openpyxl
from openpyxl.cell.cell import MergedCell

BASE = "/home/hatch/workspace/goals/office-quest/files"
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


def F(v):
    return Fraction(v) if isinstance(v, int) else Fraction(str(v))


def r2(fr):
    """Bulatkan Fraction ke 2 desimal, half-up (pola X-14)."""
    return float((Decimal(fr.numerator) / Decimal(fr.denominator)).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP))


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
        batas = {"ROUND": {2}, "IF": {3}, "COUNTIF": {2}, "SUMIF": {2, 3}, "MIN": {1, 2, 3, 4, 5},
                 "MAX": {1, 2, 3, 4, 5}, "SUM": {1, 2, 3, 4, 5}}
        if fn in batas and nargs not in batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {sorted(batas[fn])}): ...{teks[max(0, m.start()-10):k+5]}...")
    return salah


p = f"{BASE}/tantangan-ekstra-sulit-x-25-office-quest"
wb = openpyxl.load_workbook(f"{p}/tantangan-ekstra-sulit-x-25-office-quest.xlsx")
meta = json.load(open(f"{p}/meta.json"))

print("== X-25 ==")
cek("X-25: 3 sheet nama benar", wb.sheetnames == ["Instruksi", "Data Laporan", "Laporan dan Analisis"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("X-25: judul", ws_i["A1"].value == "X-25 — Dari Trial Balance Mentah sampai Laporan Investor", str(ws_i["A1"].value))
cek("X-25: subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT", str(ws_i["A2"].value))
cek("X-25: info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-25", "Ekstra Sulit", "Pak Bima", "Studi Kasus — Laporan Tahunan Terintegrasi",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian) + EKS-16 Lencana Legenda Kantor",
     "Skor ≥ 85, termasuk grafik dan ringkasan yang sesuai dengan angka laporannya",
     "Tantangan puncak katalog — menggabungkan pembukuan, pelaporan, analisis rasio, dan penulisan keputusan dalam satu pekerjaan."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("X-25: meta kode/tingkat/hadiah/skor", meta.get("kode_tantangan") == "X-25" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 85
    and meta.get("hadiah_item_eksklusif") == "EKS-16 Lencana Legenda Kantor"
    and meta.get("memerlukan_grafik") is True,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum", "hadiah_item_eksklusif", "memerlukan_grafik")}))
cek("X-25: meta sheets/slug", meta.get("sheets") == ["Instruksi", "Data Laporan", "Laporan dan Analisis"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-25-office-quest", str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("X-25: 0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

bad_q, bad_a = [], []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad_q.append(m.group(0)[:80])
            bad_a += cek_argumen_rumus(c.value)
cek("X-25: contoh rumus pakai petik lurus", not bad_q, str(bad_q[:3]))
cek("X-25: contoh rumus argumen fungsinya benar", not bad_a, str(bad_a[:3]))

teks_instruksi = "\n".join(str(ws_i.cell(r, 1).value or "") for r in range(1, ws_i.max_row + 1))
cek("X-25: contoh rumus kunci ada persis",
    all(f in teks_instruksi for f in ["=C16-C17", "=C18-C19", "=C24+C25", "=C30+(C31-C32+C20)",
                                       "=C29+C33", "=C26-C34", "=ROUND(C24/C27,2)", "=ROUND(C20/C16,2)",
                                       "=ROUND(C16/1600000000,2)", "=ROUND(C17/3000000000,2)",
                                       "=ROUND(C29/C26,2)", "=C20"]),
    "ada contoh rumus yang hilang/berbeda")
cek("X-25: contoh rumus tanpa koma desimal",
    "1,5" not in teks_instruksi and "0,5" not in teks_instruksi,
    "ada koma desimal di contoh rumus")

# ---- Tabel mentah ----
ws_d = wb["Data Laporan"]
tb = []
for r in range(7, 27):
    tb.append({"akun": ws_d.cell(r, 1).value, "debit": ws_d.cell(r, 3).value,
               "kredit": ws_d.cell(r, 4).value})
cek("X-25: 20 akun trial balance", len(tb) == 20, f"n={len(tb)}")
tot_d = sum(a["debit"] for a in tb)
tot_k = sum(a["kredit"] for a in tb)
cek("X-25: trial balance mentah balance (Debit = Kredit)",
    tot_d == tot_k == 25720000000, f"debit={tot_d} kredit={tot_k}")
cek("X-25: total baris 27 = hitungan", ws_d["C27"].value == tot_d and ws_d["D27"].value == tot_k,
    f"C27={ws_d['C27'].value} D27={ws_d['D27'].value}")
cek("X-25: meta trial balance = hitungan",
    meta.get("trial_balance_harapan", {}).get("total_debit") == tot_d
    and meta.get("trial_balance_harapan", {}).get("total_kredit") == tot_k,
    str(meta.get("trial_balance_harapan")))

jurnal = []
for r in range(31, 37):
    jurnal.append({"kode": ws_d.cell(r, 1).value, "nama": ws_d.cell(r, 2).value,
                   "debit": ws_d.cell(r, 3).value, "kredit": ws_d.cell(r, 4).value,
                   "jumlah": ws_d.cell(r, 5).value})
cek("X-25: 6 jurnal P-1 s.d. P-6",
    [j["kode"] for j in jurnal] == ["P-1", "P-2", "P-3", "P-4", "P-5", "P-6"],
    str([j["kode"] for j in jurnal]))
jh = {e["kode"]: e for e in meta.get("jurnal_harapan", [])}
bad = []
for j in jurnal:
    e = jh.get(j["kode"], {})
    if e.get("penyesuaian") != j["nama"] or e.get("akun_debit") != j["debit"] \
            or e.get("akun_kredit") != j["kredit"] or e.get("jumlah_debit") != j["jumlah"] \
            or e.get("jumlah_kredit") != j["jumlah"]:
        bad.append((j["kode"], e, j))
cek("X-25: meta jurnal 6 = data Tabel 2", not bad, str(bad[:4]))
cek("X-25: K-1 menyesuaikan (P-6), K-2 tidak menyesuaikan",
    ws_d["D40"].value == "YA" and ws_d["D41"].value == "TIDAK"
    and "300" in str(ws_d.cell(40, 2).value) and "500" in str(ws_d.cell(41, 2).value),
    f"K-1={ws_d['D40'].value} K-2={ws_d['D41'].value}")

# ---- Posting jurnal ke trial balance (independen) ----
# Saldo: debit positif, kredit negatif.
saldo = {}
for a in tb:
    saldo[a["akun"]] = Fraction(a["debit"] - a["kredit"])
for j in jurnal:
    saldo[j["debit"]] = saldo.get(j["debit"], Fraction(0)) + Fraction(j["jumlah"])
    saldo[j["kredit"]] = saldo.get(j["kredit"], Fraction(0)) - Fraction(j["jumlah"])

pendapatan = -saldo["Pendapatan"]
hpp = saldo["HPP"]
laba_kotor = pendapatan - hpp
beban_op = sum(saldo[a] for a in saldo if a.startswith("Beban"))
laba_bersih = laba_kotor - beban_op
# Laba sebelum penyesuaian dihitung dari TB mentah (tanpa jurnal).
pendapatan_tb = sum(a["kredit"] for a in tb if a["akun"] == "Pendapatan")
hpp_tb = sum(a["debit"] for a in tb if a["akun"] == "HPP")
beban_tb = sum(a["debit"] for a in tb if a["akun"].startswith("Beban"))
laba_sebelum = pendapatan_tb - hpp_tb - beban_tb

piutang_bersih = saldo["Piutang Usaha"] - (-saldo.get("Cadangan Piutang Tak Tertagih", Fraction(0)))
aset_lancar = (saldo["Kas"] + saldo["Investasi Jangka Pendek"] + piutang_bersih
               + saldo["Piutang Karyawan"] + saldo["Persediaan"]
               + saldo["Asuransi Dibayar Dimuka"] + saldo["Perlengkapan Kantor"])
aset_tetap = saldo["Peralatan"] - (-saldo["Akumulasi Penyusutan Peralatan"])
total_aset = aset_lancar + aset_tetap
utang_lancar = -saldo["Utang Usaha"] - saldo["Utang Gaji"] - saldo["Utang Pajak"] - saldo["Utang Dividen"]
total_utang = utang_lancar - saldo["Utang Bank Jangka Panjang"]
modal_ld = -saldo["Modal Saham"] - saldo["Laba Ditahan Awal"] + laba_bersih
total_pasiva = total_utang + modal_ld
selisih = total_aset - total_pasiva

lr = meta.get("laporan_harapan", {}).get("laba_rugi", {})
nr = meta.get("laporan_harapan", {}).get("neraca", {})
cek("X-25: meta laba rugi = posting independen",
    lr.get("pendapatan") == pendapatan and lr.get("hpp") == hpp
    and lr.get("laba_kotor") == laba_kotor and lr.get("beban_operasi") == beban_op
    and lr.get("laba_bersih") == laba_bersih,
    f"meta={lr} hitung={pendapatan}/{hpp}/{laba_kotor}/{beban_op}/{laba_bersih}")
cek("X-25: meta neraca = posting independen (selisih 0)",
    nr.get("aset_lancar") == aset_lancar and nr.get("aset_tetap_bersih") == aset_tetap
    and nr.get("total_aset") == total_aset and nr.get("utang_lancar") == utang_lancar
    and nr.get("utang_jangka_panjang") == 3000000000 and nr.get("total_utang") == total_utang
    and nr.get("modal_laba_ditahan_akhir") == modal_ld and nr.get("total_pasiva") == total_pasiva
    and nr.get("selisih") == selisih == 0,
    f"meta={nr} hitung={aset_lancar}/{aset_tetap}/{total_aset}/{utang_lancar}/{total_utang}/{modal_ld}/{total_pasiva}/{selisih}")
cek("X-25: laba bersih sesudah != sebelum penyesuaian",
    laba_bersih != laba_sebelum and meta.get("laba_bersih_sebelum_penyesuaian") == laba_sebelum,
    f"sesudah={laba_bersih} sebelum={laba_sebelum}")

# ---- Rasio ----
rasio = {
    "rasio_lancar": r2(Fraction(aset_lancar, utang_lancar)),
    "margin_laba_bersih": r2(Fraction(laba_bersih, pendapatan)),
    "perputaran_piutang": r2(Fraction(pendapatan, piutang_bersih)),
    "perputaran_persediaan": r2(Fraction(hpp, saldo["Persediaan"])),
    "leverage": r2(Fraction(total_utang, total_aset)),
}
rh = meta.get("rasio_harapan", {})
cek("X-25: meta 5 rasio = hitungan half-up 2 desimal",
    all(rh.get(k) == v for k, v in rasio.items()), f"meta={rh} hitung={rasio}")
cek("X-25: rasio masuk akal (lancar > 1, margin 0-30%, putaran 1-12x, leverage 0-1)",
    rasio["rasio_lancar"] > 1 and 0 < rasio["margin_laba_bersih"] < 0.30
    and 1 <= rasio["perputaran_piutang"] <= 12 and 1 <= rasio["perputaran_persediaan"] <= 12
    and 0 < rasio["leverage"] < 1, str(rasio))

# ---- Evaluasi semantik contoh rumus rasio (pelajaran X-21) ----
sel = {"C16": pendapatan, "C17": hpp, "C20": laba_bersih, "C24": aset_lancar,
       "C26": total_aset, "C27": utang_lancar, "C29": total_utang}
contoh_rasio = [
    ("=ROUND(C24/C27,2)", "rasio_lancar"),
    ("=ROUND(C20/C16,2)", "margin_laba_bersih"),
    ("=ROUND(C16/1600000000,2)", "perputaran_piutang"),
    ("=ROUND(C17/3000000000,2)", "perputaran_persediaan"),
    ("=ROUND(C29/C26,2)", "leverage"),
]
bad = []
for rumus, kunci in contoh_rasio:
    m = re.match(r"=ROUND\((.+),2\)", rumus)
    expr = m.group(1)
    expr2 = re.sub(r"C\d+", lambda mm: str(sel[mm.group(0)]), expr)
    val = eval(expr2, {"__builtins__": {}}, {})
    if r2(Fraction(val).limit_denominator(10 ** 12)) != rh.get(kunci):
        bad.append((rumus, val, rh.get(kunci)))
cek("X-25: contoh rumus rasio di Instruksi mengevaluasi ke nilai meta",
    not bad, str(bad[:5]))
# Contoh rumus lain (pengurangan/penjumlahan/rujukan) dievaluasi juga.
contoh_lain = [
    ("=C16-C17", laba_kotor),
    ("=C18-C19", laba_bersih),
    ("=C24+C25", total_aset),
    ("=C30+(C31-C32+C20)", modal_ld),
    ("=C29+C33", total_pasiva),
    ("=C26-C34", selisih),
]
sel.update({"C18": laba_kotor, "C19": beban_op, "C25": aset_tetap, "C30": 2500000000,
            "C31": 1520000000, "C32": 400000000, "C33": modal_ld, "C34": total_pasiva})
bad = []
for rumus, harap in contoh_lain:
    expr = rumus[1:]
    expr2 = re.sub(r"C\d+", lambda mm: str(sel[mm.group(0)]), expr)
    val = eval(expr2, {"__builtins__": {}}, {})
    if val != harap:
        bad.append((rumus, val, harap))
cek("X-25: contoh rumus laporan di Instruksi mengevaluasi ke nilai meta",
    not bad, str(bad[:6]))

# ---- Tren ----
tren_data = []
for r in range(45, 48):
    tren_data.append({"tahun": ws_d.cell(r, 1).value, "laba": ws_d.cell(r, 2).value,
                      "ako": ws_d.cell(r, 3).value})
cek("X-25: tren 2024/2025 terisi, 2026 laba 'Diisi dari laporan'",
    tren_data[0]["laba"] == 1200000000 and tren_data[1]["laba"] == 1500000000
    and tren_data[2]["laba"] == "Diisi dari laporan"
    and [t["ako"] for t in tren_data] == [1600000000, 1900000000, 2100000000],
    str(tren_data))
th = {e["tahun"]: e for e in meta.get("tren_harapan", [])}
cek("X-25: meta tren 3 tahun = data + laba bersih laporan",
    all(th[t]["laba_bersih"] == (laba_bersih if t == 2026 else [1200000000, 1500000000][t - 2024])
        and th[t]["arus_kas_operasi"] == [1600000000, 1900000000, 2100000000][t - 2024]
        for t in (2024, 2025, 2026)),
    str(th))
cek("X-25: tren laba dan AKO naik 3 tahun berturut-turut",
    1200000000 < 1500000000 < laba_bersih and 1600000000 < 1900000000 < 2100000000,
    "tren tidak naik")
rk = meta.get("ringkasan_harapan", {})
cek("X-25: meta ringkasan = angka laporan (laba, aset, rasio, margin, K-2)",
    rk.get("laba_bersih") == laba_bersih and rk.get("total_aset") == total_aset
    and rk.get("rasio_lancar") == rasio["rasio_lancar"]
    and rk.get("margin_laba_bersih") == rasio["margin_laba_bersih"]
    and "Kebakaran" in str(rk.get("kejadian_k2", "")),
    str(rk))

# ---- Sel jawaban kuning kosong ----
ws_l = wb["Laporan dan Analisis"]
jawab_l = [(r, c) for r in range(7, 13) for c in (3, 5)]
jawab_l += [(r, 3) for r in range(16, 21)]
jawab_l += [(r, 3) for r in range(24, 30)] + [(r, 3) for r in range(33, 36)]
jawab_l += [(r, 3) for r in range(39, 44)]
jawab_l += [(49, 2), (53, 1)]
cek("X-25: 33 sel jawaban kuning kosong (12 + 5 + 9 + 5 + 1 + 1)",
    len(jawab_l) == 33 and all(ws_l.cell(r, c).value is None and is_yellow(ws_l.cell(r, c)) for r, c in jawab_l),
    f"n={len(jawab_l)}")
cek("X-25: Blok 3 TERISI meniru data (Modal 2.500jt, LD Awal 1.520jt, Koreksi 400jt)",
    ws_l["C30"].value == 2500000000 and ws_l["C31"].value == 1520000000 and ws_l["C32"].value == 400000000,
    f"C30={ws_l['C30'].value} C31={ws_l['C31'].value} C32={ws_l['C32'].value}")
cek("X-25: Blok 5 tren meniru data (2024/2025 terisi, 2026 AKO terisi)",
    ws_l["B47"].value == 1200000000 and ws_l["C47"].value == 1600000000
    and ws_l["B48"].value == 1500000000 and ws_l["C48"].value == 1900000000
    and ws_l["C49"].value == 2100000000,
    "ada data tren Blok 5 yang tidak sama dengan Data sheet")
cek("X-25: sel ringkasan A53 kuning kosong (merged A53:F53)",
    ws_l["A53"].value is None and is_yellow(ws_l["A53"]),
    f"A53={ws_l['A53'].value!r}")
stray = []
pemisah = {"Data Laporan": {4, 28, 37, 42}, "Laporan dan Analisis": {4, 13, 21, 36, 44, 50}}
for ws, jawab in ((ws_d, []), (ws_l, jawab_l)):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pemisah[ws.title]:
                continue
            if c.value is None and (c.row, c.column) not in jawab:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("X-25: tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-25: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
