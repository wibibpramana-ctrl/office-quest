#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Ekstra Sulit X-24 Office Quest.

Membaca .xlsx dari disk, menghitung ulang jawaban harapan dengan Fraction
dari data mentah di sheet Data Rantai Pasok, membandingkan dengan meta.json.
BUKAN salinan generator.
- SUMIF sah 2 ATAU 3 argumen (di sini bentuk 3-argumen, karena kolom
  kriteria (Kelompok, B) berbeda dari kolom yang dijumlah (Biaya, F)
  — pelajaran X-16); MAX/MIN sah 1+ argumen.
- Contoh rumus diperiksa dengan parser kedalaman kurung (pelajaran X-07),
  bukan regex koma naif, DAN dievaluasi secara semantik terhadap meta
  (pelajaran X-21): rumus yang merujuk range benar tetapi menghitung
  nilai yang salah tetap cacat.
"""
import json
import os
import re
import sys
from fractions import Fraction
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = "/home/hatch/workspace/goals/office-quest/files/tantangan-ekstra-sulit-x-24-office-quest"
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
        batas = {"ROUND": {2}, "IF": {3}, "COUNTIF": {2}, "SUMIF": {2, 3},
                 "SUMIFS": {3, 5, 7, 9, 11}, "MIN": {1, 2, 3, 4, 5},
                 "MAX": {1, 2, 3, 4, 5}, "SUM": {1, 2, 3, 4, 5}}
        if fn in batas and nargs not in batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {sorted(batas[fn])}): ...{teks[max(0, m.start() - 10):k + 5]}...")
    return salah


# ---------------- Evaluator mini untuk contoh rumus ----------------
# Mendukung: angka (termasuk 0.3 / 1%), referensi sel ('Sheet'!A1, $A$1,
# A1), range (A1:B2), operator + - * / %, kurung, SUMIF(range, krit, sum),
# SUM(range), MAX(range / beberapa argumen), MIN(...).
# Nilai sel diambil dari peta nilai (sheet, koordinat) yang dibangun dari
# data mentah + jawaban harapan hasil hitungan independen.
NILAI = {}


def col_to_num(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def num_to_col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def parse_ref(tok):
    tok = tok.replace("$", "")
    m = re.match(r"(?:'([^']+)'!)?([A-Z]+)(\d+)$", tok)
    if not m:
        return None
    sheet, col, row = m.group(1), m.group(2), int(m.group(3))
    return (sheet, col, row)


def range_cells(sheet, a, b):
    (_, c1, r1), (_, c2, r2) = parse_ref(a), parse_ref(b)
    out = []
    for r in range(r1, r2 + 1):
        for c in range(col_to_num(c1), col_to_num(c2) + 1):
            out.append((sheet, f"{num_to_col(c)}{r}"))
    return out


def get_val(sheet, coord):
    key = (sheet, coord.replace("$", ""))
    if key not in NILAI:
        raise KeyError(f"sel tidak ada di peta nilai: {key}")
    return NILAI[key]


def eval_expr(expr, sheet_default):
    """Evaluasi ekspresi rumus (tanpa '=' di depan)."""
    expr = expr.strip()
    # Ganti panggilan fungsi paling dalam (argumennya tanpa kurung) satu
    # per satu dengan nilainya, sampai tidak ada lagi — ini menangani
    # MAX(..)+MAX(..)-D22 yang BUKAN satu panggilan fungsi utuh.
    while True:
        m = re.search(r"(SUMIF|SUMIFS|SUM|MAX|MIN)\(([^()]*)\)", expr)
        if not m:
            break
        val = eval_fungsi(m.group(1), m.group(2), sheet_default)
        expr = expr[:m.start()] + f"Fraction({val.numerator}, {val.denominator})" + expr[m.end():]
    # Aritmetika: ganti referensi sel dengan nilainya, lalu eval aman
    def ganti(mo):
        tok = mo.group(0)
        ref = parse_ref(tok)
        if ref is None:
            return tok
        sheet = ref[0] or sheet_default
        v = get_val(sheet, ref[1] + str(ref[2]))
        if isinstance(v, str):
            return repr(v)
        if isinstance(v, float):
            return f"Fraction('{v}')"  # JANGAN Fraction(float) — racun (pelajaran X-04)
        return f"Fraction({v})"

    s = re.sub(r"(?:'[^']+'!)?\$?[A-Z]+\$?\d+", ganti, expr)
    s = s.replace("%", "/100")
    return eval(s, {"__builtins__": {}}, {"Fraction": Fraction})


def eval_fungsi(fn, isi, sheet_default):
    args, depth, cur = [], 0, ""
    for ch in isi:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch == "," and depth == 0:
            args.append(cur.strip())
            cur = ""
        else:
            cur += ch
    args.append(cur.strip())
    if fn == "SUMIF":
        rng, krit, sumrng = args[0], args[1], args[2]
        sh1 = re.match(r"(?:'([^']+)'!)?", rng)
        sheet = sh1.group(1) if sh1 and sh1.group(1) else sheet_default
        a, b = [x.strip() for x in rng.split(":")]
        sa, sb = [x.strip() for x in sumrng.split(":")]
        cells = range_cells(sheet, a, b)
        scells = range_cells(sheet, sa, sb)
        krit_val = eval_expr(krit, sheet_default) if not krit.startswith('"') else krit.strip('"')
        total = Fraction(0)
        for (c1, c2) in zip(cells, scells):
            if str(get_val(c1[0], c1[1])) == str(krit_val):
                total += Fraction(get_val(c2[0], c2[1]))
        return total
    if fn in ("SUM", "MAX", "MIN"):
        vals = []
        for a in args:
            if ":" in a:
                sh1 = re.match(r"(?:'([^']+)'!)?", a)
                sheet = sh1.group(1) if sh1 and sh1.group(1) else sheet_default
                p, q = [x.strip() for x in a.split(":")]
                vals += [Fraction(get_val(s, co)) for (s, co) in range_cells(sheet, p, q)]
            else:
                vals.append(eval_expr(a, sheet_default))
        if fn == "SUM":
            return sum(vals, Fraction(0))
        if fn == "MAX":
            return max(vals)
        return min(vals)
    raise ValueError(f"fungsi tidak didukung: {fn}")


# ---------------- Muat file ----------------
wb = load_workbook(os.path.join(BASE, "tantangan-ekstra-sulit-x-24-office-quest.xlsx"))
meta = json.load(open(os.path.join(BASE, "meta.json")))

print("== X-24 ==")
cek("X-24: 3 sheet nama benar",
    wb.sheetnames == ["Instruksi", "Data Rantai Pasok", "Simulasi Skenario"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("X-24: judul", ws_i["A1"].value == "X-24 — Simulasi Gangguan Rantai Pasok Tiga Skenario",
    str(ws_i["A1"].value))
cek("X-24: subjudul",
    ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("X-24: info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] == [
    "X-24", "Ekstra Sulit", "Miko", "Studi Kasus — Manajemen Risiko",
    "15.000 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Skor ≥ 80, termasuk pilihan skenario yang sesuai hitungan sendiri per kelompok produk",
    "Tidak ada satu jawaban untuk semua produk — memaksakan satu skenario untuk semua adalah kesalahan kasus ini.",
], str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("X-24: meta kode/tingkat/hadiah/skor",
    meta.get("kode_tantangan") == "X-24" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 80,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("X-24: meta sheets/slug",
    meta.get("sheets") == ["Instruksi", "Data Rantai Pasok", "Simulasi Skenario"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-24-office-quest", str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("X-24: 0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

bad_q, bad_a = [], []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad_q.append(m.group(0)[:80])
            bad_a += cek_argumen_rumus(c.value)
cek("X-24: contoh rumus pakai petik lurus", not bad_q, str(bad_q[:3]))
cek("X-24: contoh rumus argumen fungsinya benar", not bad_a, str(bad_a[:3]))

teks_instruksi = "\n".join(str(ws_i.cell(r, 1).value or "") for r in range(1, ws_i.max_row + 1))
contoh_wajib = [
    "='Data Rantai Pasok'!C7*6",
    "='Data Rantai Pasok'!D7-'Data Rantai Pasok'!E7",
    "='Data Rantai Pasok'!C7*'Data Rantai Pasok'!$E$18*'Data Rantai Pasok'!E7",
    "=E7*'Data Rantai Pasok'!$E$19*'Data Rantai Pasok'!$E$20",
    "='Data Rantai Pasok'!$E$16*('Data Rantai Pasok'!F7-'Data Rantai Pasok'!E7)*'Data Rantai Pasok'!C7*'Data Rantai Pasok'!$E$17",
    "='Data Rantai Pasok'!$E$16*D7*'Data Rantai Pasok'!C7*'Data Rantai Pasok'!$E$17",
    "=SUMIF($B$7:$B$12,$A16,$F$7:$F$12)",
    "=B16+D17",
    "=MAX(B16:D16)+MAX(B17:D17)-D22",
]
cek("X-24: contoh rumus kunci ada persis",
    all(f in teks_instruksi for f in contoh_wajib),
    f"hilang: {[f for f in contoh_wajib if f not in teks_instruksi]}")
cek("X-24: contoh rumus tanpa koma desimal (0.3 / 0.01, bukan 0,3 / 0,01)",
    not re.search(r"=[^ ]*0,3", teks_instruksi) and not re.search(r"=[^ ]*0,01", teks_instruksi),
    "ada koma desimal di contoh rumus")

# ---------------- Data mentah ----------------
ws_d = wb["Data Rantai Pasok"]
produk = []
for r in range(7, 13):
    produk.append({"produk": ws_d.cell(r, 1).value, "kelompok": ws_d.cell(r, 2).value,
                   "d": ws_d.cell(r, 3).value, "hj": ws_d.cell(r, 4).value,
                   "hu": ws_d.cell(r, 5).value, "hc": ws_d.cell(r, 6).value,
                   "wtu": ws_d.cell(r, 7).value, "wtc": ws_d.cell(r, 8).value})
param = {ws_d.cell(r, 1).value: ws_d.cell(r, 5).value for r in range(16, 21)}
prob = Fraction(str(param["Probabilitas Gangguan (dalam 6 bulan)"]))
lama = param["Lama Gangguan (bulan)"]
stok_bln = param["Stok Pengaman (bulan permintaan)"]
simpan = Fraction(str(param["Biaya Simpan (per bulan, atas nilai stok)"]))
periode = param["Periode Simulasi (bulan)"]
cek("X-24: 6 produk (3 Kritis + 3 Tidak Kritis)",
    len(produk) == 6 and sum(1 for p in produk if p["kelompok"] == "Kritis") == 3
    and sum(1 for p in produk if p["kelompok"] == "Tidak Kritis") == 3, str(produk))
cek("X-24: parameter 30% / 2 bln / 2 bln / 1% / 6 bln",
    prob == Fraction(3, 10) and lama == 2 and stok_bln == 2
    and simpan == Fraction(1, 100) and periode == 6,
    f"prob={prob} lama={lama} stok={stok_bln} simpan={simpan} periode={periode}")
cek("X-24: harga cadangan selalu > harga utama, harga jual > harga utama",
    all(p["hc"] > p["hu"] and p["hj"] > p["hu"] for p in produk),
    "ada harga yang tidak wajar")

# ---------------- Hitung ulang (independen) ----------------
ph = {e["produk"]: e for e in meta.get("produk_harapan", [])}
bad = []
hitung = {}
for p in produk:
    margin = p["hj"] - p["hu"]
    nilai_stok = p["d"] * stok_bln * p["hu"]
    a = Fraction(nilai_stok) * simpan * periode
    b = prob * (p["hc"] - p["hu"]) * p["d"] * lama
    c = prob * margin * p["d"] * lama
    hitung[p["produk"]] = {"permintaan_6_bulan": p["d"] * periode, "margin_per_unit": margin,
                           "nilai_stok": nilai_stok, "biaya_a": a, "biaya_b": b, "biaya_c": c}
    e = ph.get(p["produk"], {})
    if e.get("permintaan_6_bulan") != p["d"] * periode or e.get("margin_per_unit") != margin \
            or e.get("nilai_stok") != nilai_stok or e.get("biaya_a") != a \
            or e.get("biaya_b") != b or e.get("biaya_c") != c \
            or e.get("kelompok") != p["kelompok"]:
        bad.append((p["produk"], e, {"a": a, "b": b, "c": c}))
cek("X-24: meta 6 produk = hitungan independen (permintaan 6 bln, margin, nilai stok, A/B/C)",
    not bad, str(bad[:4]))
cek("X-24: semua biaya bilangan bulat rupiah",
    all(v.denominator == 1 for h in hitung.values() for v in (h["biaya_a"], h["biaya_b"], h["biaya_c"])),
    "ada biaya pecahan")

kh = {e["kelompok"]: e for e in meta.get("kelompok_harapan", [])}
bad = []
tot_kel = {}
for kl in ("Kritis", "Tidak Kritis"):
    ta = sum(hitung[p["produk"]]["biaya_a"] for p in produk if p["kelompok"] == kl)
    tb = sum(hitung[p["produk"]]["biaya_b"] for p in produk if p["kelompok"] == kl)
    tc = sum(hitung[p["produk"]]["biaya_c"] for p in produk if p["kelompok"] == kl)
    tot_kel[kl] = (ta, tb, tc)
    e = kh.get(kl, {})
    terpilih = min((("A — Stok Pengaman", ta), ("B — Supplier Cadangan", tb),
                    ("C — Terima Risiko", tc)), key=lambda x: x[1])[0]
    if e.get("total_a") != ta or e.get("total_b") != tb or e.get("total_c") != tc \
            or e.get("skenario_terpilih") != terpilih:
        bad.append((kl, e, ta, tb, tc, terpilih))
cek("X-24: meta 2 kelompok = hitungan independen (total A/B/C, skenario terpilih)",
    not bad, str(bad[:4]))
cek("X-24: dua kelompok BERBEDA jawabannya",
    kh.get("Kritis", {}).get("skenario_terpilih") != kh.get("Tidak Kritis", {}).get("skenario_terpilih"),
    f"Kritis={kh.get('Kritis', {}).get('skenario_terpilih')} vs Tidak Kritis={kh.get('Tidak Kritis', {}).get('skenario_terpilih')}")
cek("X-24: Kritis memilih A/B (bukan C), Tidak Kritis memilih C",
    kh.get("Kritis", {}).get("skenario_terpilih") in ("A — Stok Pengaman", "B — Supplier Cadangan")
    and kh.get("Tidak Kritis", {}).get("skenario_terpilih") == "C — Terima Risiko",
    "pilihan tidak sesuai rancangan")
for kl in ("Kritis", "Tidak Kritis"):
    vals = sorted(tot_kel[kl])
    cek(f"X-24: jarak termurah ke kedua di {kl} >= 10%",
        Fraction(vals[1] - vals[0], vals[0]) >= Fraction(1, 10),
        f"vals={vals} gap={float(Fraction(vals[1] - vals[0], vals[0])) * 100:.1f}%")

rk = meta.get("rekap_harapan", {})
ta_k, tb_k, tc_k = tot_kel["Kritis"]
ta_t, tb_t, tc_t = tot_kel["Tidak Kritis"]
total_harapan = min(ta_k, tb_k, tc_k) + min(ta_t, tb_t, tc_t)
penghematan = (max(ta_k, tb_k, tc_k) + max(ta_t, tb_t, tc_t)) - total_harapan
cek("X-24: meta rekap = hitungan (skenario per kelompok, total harapan, penghematan)",
    rk.get("skenario_kritis") == kh["Kritis"]["skenario_terpilih"]
    and rk.get("skenario_tidak_kritis") == kh["Tidak Kritis"]["skenario_terpilih"]
    and rk.get("total_biaya_harapan") == total_harapan
    and rk.get("penghematan_vs_termahal") == penghematan,
    f"meta={rk} hitung total={total_harapan} hemat={penghematan}")

# ---------------- Evaluasi semantik contoh rumus (pelajaran X-21) ----------------
# Peta nilai: Data mentah + jawaban harapan hasil hitungan independen.
for r in range(7, 13):
    for c in range(1, 9):
        NILAI[("Data Rantai Pasok", f"{chr(64 + c)}{r}")] = ws_d.cell(r, c).value
for r in range(16, 21):
    NILAI[("Data Rantai Pasok", f"E{r}")] = ws_d.cell(r, 5).value
for i, p in enumerate(produk):
    rr = 7 + i
    h = hitung[p["produk"]]
    NILAI[("Simulasi Skenario", f"A{rr}")] = p["produk"]
    NILAI[("Simulasi Skenario", f"B{rr}")] = p["kelompok"]
    NILAI[("Simulasi Skenario", f"C{rr}")] = h["permintaan_6_bulan"]
    NILAI[("Simulasi Skenario", f"D{rr}")] = h["margin_per_unit"]
    NILAI[("Simulasi Skenario", f"E{rr}")] = h["nilai_stok"]
    NILAI[("Simulasi Skenario", f"F{rr}")] = h["biaya_a"]
    NILAI[("Simulasi Skenario", f"G{rr}")] = h["biaya_b"]
    NILAI[("Simulasi Skenario", f"H{rr}")] = h["biaya_c"]
for i, kl in enumerate(("Kritis", "Tidak Kritis")):
    rr = 16 + i
    NILAI[("Simulasi Skenario", f"A{rr}")] = kl
    NILAI[("Simulasi Skenario", f"B{rr}")] = tot_kel[kl][0]
    NILAI[("Simulasi Skenario", f"C{rr}")] = tot_kel[kl][1]
    NILAI[("Simulasi Skenario", f"D{rr}")] = tot_kel[kl][2]
    NILAI[("Simulasi Skenario", f"E{rr}")] = kh[kl]["skenario_terpilih"]
NILAI[("Simulasi Skenario", "D20")] = kh["Kritis"]["skenario_terpilih"]
NILAI[("Simulasi Skenario", "D21")] = kh["Tidak Kritis"]["skenario_terpilih"]
NILAI[("Simulasi Skenario", "D22")] = total_harapan
NILAI[("Simulasi Skenario", "D23")] = penghematan

# Contoh rumus per produk (baris 7) harus mengevaluasi ke jawaban harapan produk 1.
contoh_semantik = [
    ("Permintaan 6 Bulan (C7)", "='Data Rantai Pasok'!C7*6", "Simulasi Skenario", hitung[produk[0]["produk"]]["permintaan_6_bulan"]),
    ("Margin (D7)", "='Data Rantai Pasok'!D7-'Data Rantai Pasok'!E7", "Simulasi Skenario", hitung[produk[0]["produk"]]["margin_per_unit"]),
    ("Nilai Stok (E7)", "='Data Rantai Pasok'!C7*'Data Rantai Pasok'!$E$18*'Data Rantai Pasok'!E7", "Simulasi Skenario", hitung[produk[0]["produk"]]["nilai_stok"]),
    ("Biaya A (F7)", "=E7*'Data Rantai Pasok'!$E$19*'Data Rantai Pasok'!$E$20", "Simulasi Skenario", hitung[produk[0]["produk"]]["biaya_a"]),
    ("Biaya B (G7)", "='Data Rantai Pasok'!$E$16*('Data Rantai Pasok'!F7-'Data Rantai Pasok'!E7)*'Data Rantai Pasok'!C7*'Data Rantai Pasok'!$E$17", "Simulasi Skenario", hitung[produk[0]["produk"]]["biaya_b"]),
    ("Biaya C (H7)", "='Data Rantai Pasok'!$E$16*D7*'Data Rantai Pasok'!C7*'Data Rantai Pasok'!$E$17", "Simulasi Skenario", hitung[produk[0]["produk"]]["biaya_c"]),
    ("Total Biaya A Kritis (B16)", "=SUMIF($B$7:$B$12,$A16,$F$7:$F$12)", "Simulasi Skenario", tot_kel["Kritis"][0]),
    ("Total Biaya Harapan (D22)", "=B16+D17", "Simulasi Skenario", total_harapan),
    ("Penghematan (D23)", "=MAX(B16:D16)+MAX(B17:D17)-D22", "Simulasi Skenario", penghematan),
]
bad = []
for nama, rumus, sheet, harap in contoh_semantik:
    try:
        hasil = eval_expr(rumus.lstrip("="), sheet)
    except Exception as exc:
        bad.append((nama, f"ERROR: {exc}"))
        continue
    if hasil != harap:
        bad.append((nama, f"menghasilkan {hasil}, bukan {harap}"))
cek("X-24: contoh rumus Biaya A/B/C + SUMIF + Rekap mengevaluasi ke nilai meta (semantik)",
    not bad, str(bad[:4]))

# ---------------- Sel jawaban kuning kosong ----------------
ws_s = wb["Simulasi Skenario"]
jawab_s = [(r, c) for r in range(7, 13) for c in (3, 4, 5, 6, 7, 8)]
jawab_s += [(r, c) for r in range(16, 18) for c in (2, 3, 4, 5, 6)]
jawab_s += [(r, 4) for r in range(20, 24)]
cek("X-24: 50 sel jawaban kuning kosong (36 + 10 + 4)",
    len(jawab_s) == 50 and all(ws_s.cell(r, c).value is None and is_yellow(ws_s.cell(r, c)) for r, c in jawab_s),
    f"n={len(jawab_s)}")
cek("X-24: Blok 1 meniru data (produk, kelompok)",
    all(ws_s.cell(r, 1).value == produk[r - 7]["produk"] and ws_s.cell(r, 2).value == produk[r - 7]["kelompok"]
        for r in range(7, 13)),
    "ada data Blok 1 yang tidak sama dengan Data sheet")
cek("X-24: Blok 2 kelompok Kritis + Tidak Kritis lengkap",
    [ws_s.cell(r, 1).value for r in range(16, 18)] == ["Kritis", "Tidak Kritis"],
    "label kelompok Blok 2 tidak lengkap")
stray = []
pemisah = {"Data Rantai Pasok": {4, 13, 21}, "Simulasi Skenario": {4, 13, 18}}
for ws, jawab in ((ws_d, []), (ws_s, jawab_s)):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pemisah[ws.title]:
                continue
            # Simulasi G:H baris 15-17: di luar Blok 2 (hanya A:F) — disengaja (pola X-18)
            if ws.title == "Simulasi Skenario" and 15 <= c.row <= 17 and c.column >= 7:
                continue
            if c.value is None and (c.row, c.column) not in jawab:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("X-24: tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-24: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
