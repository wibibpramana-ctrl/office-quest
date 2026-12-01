#!/usr/bin/env python3
"""Verifikasi INDEPENDEN: Tantangan Ekstra Sulit X-04 Office Quest.

Menghitung ulang SEMUA jawaban harapan dari konstanta desain (hardcode di sini,
TIDAK mengimpor generate.py) dengan Fraction/Decimal, lalu membandingkannya
dengan meta.json dan memeriksa struktur .xlsx dengan openpyxl.

Periksa:
 1. Tepat 3 sheet dengan nama benar.
 2. Tabel Asumsi lengkap (17 baris, nilai sesuai desain).
 3. 3 blok proyeksi x 5 baris; 105 sel jawaban proyeksi + 12 sel Penilaian +
    2 sel Keputusan semuanya kosong dan kuning (FFF3B0); tidak ada sel kosong
    lain di dalam rentang tabel data (baris pemisah antar-blok adalah baris
    sub-judul skenario yang terisi, bukan baris kosong).
 4. Jawaban harapan (meta.json) sama persis dengan hitungan independen ini;
    NPV dibandingkan dengan toleransi Rp1.000.000 (pembulatan fungsi NPV Excel).
 5. Semua arus kas kelipatan Rp1.000.000.
 6. NPV Normal > 0, Pesimis < 0, Optimis > 0.
 7. Payback Normal dan Optimis bilangan bulat 1-5 (dan TEPAT: kumulatif pada
    tahun itu sama persis dengan investasi awal); Pesimis "Tidak kembali dalam
    5 tahun".
 8. Bunga tahun ke-1 > bunga tahun ke-5.
 9. Template TIDAK berisi rumus (formulas = 0).
 10. Contoh rumus di Instruksi memakai petik lurus (tidak ada petik keriting
     di dalam contoh rumus) dan alamat selnya sesuai tata letak sebenarnya.
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-04-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

# ---- Konstanta desain (hardcode independen; sama dengan brief desain) ----
INVESTASI = 3_312_000_000
PINJAMAN = 1_500_000_000
BUNGA = Fraction(12, 100)
TENOR = 5
CICILAN_POKOK = PINJAMAN // TENOR
DISKONTO = Fraction(10, 100)
HPP_PCT = Fraction(40, 100)
SEWA = 600_000_000
GAJI = 360_000_000
SKEN = {
    "pesimis": (2_000_000_000, 0),
    "normal": (2_560_000_000, 25),
    "optimis": (2_640_000_000, 50),
}
JT = 1_000_000
YELLOW = "FFF3B0"

ok = True


def cek(nama, syarat, detail=""):
    global ok
    status = "LOLOS" if syarat else "GAGAL"
    if not syarat:
        ok = False
    print(f"[{status}] {nama}" + (f" — {detail}" if detail else ""))
    return syarat


def hitung(p1, g_persen):
    g = Fraction(g_persen, 100)
    out = []
    pen = Fraction(p1)
    saldo = PINJAMAN
    for t in range(1, 6):
        hpp = pen * HPP_PCT
        ako = pen - hpp - SEWA - GAJI
        bunga = Fraction(saldo) * BUNGA
        tot = bunga + CICILAN_POKOK
        arus = ako - tot
        out.append({
            "tahun": t, "penjualan": int(pen), "hpp": int(hpp),
            "arus_kas_operasi": int(ako), "bunga": int(bunga),
            "cicilan_pokok": CICILAN_POKOK, "total_cicilan": int(tot),
            "arus_setelah_cicilan": int(arus),
        })
        saldo -= CICILAN_POKOK
        pen = pen * (Fraction(1) + g)
    return out


def npv_exact(arus):
    s = Fraction(0)
    for t, a in enumerate(arus, 1):
        s += Fraction(a) / (Fraction(1) + DISKONTO) ** t
    return s - INVESTASI


def payback(arus):
    cum = 0
    for t, a in enumerate(arus, 1):
        cum += a
        if cum >= INVESTASI:
            return t, cum
    return "Tidak kembali dalam 5 tahun", cum


# ---- Hitungan independen ----
indep = {}
for key, (p1, g) in SKEN.items():
    rows = hitung(p1, g)
    arus = [r["arus_setelah_cicilan"] for r in rows]
    pb, cum_pb = payback(arus)
    indep[key] = {
        "tahun": rows,
        "total_arus_setelah_cicilan": sum(arus),
        "npv": npv_exact(arus),
        "payback": pb,
        "cum_payback": cum_pb,
    }

meta = json.load(open(META, encoding="utf-8"))
wb = load_workbook(XLSX)

# ---- 1. Sheet ----
cek("tepat 3 sheet", wb.sheetnames == ["Instruksi", "Asumsi & Proyeksi", "Penilaian"],
    str(wb.sheetnames))

# ---- 2. Tabel Asumsi (baris 6-22, nilai di D) ----
ws = wb["Asumsi & Proyeksi"]
asumsi_harapan = [
    (6, "Jumlah outlet", 10), (7, "Investasi awal (total)", INVESTASI),
    (8, "Pinjaman bank", PINJAMAN), (9, "Modal sendiri", INVESTASI - PINJAMAN),
    (10, "Suku bunga pinjaman", 0.12), (11, "Tenor pinjaman", 5),
    (12, "Cicilan pokok per tahun", CICILAN_POKOK),
    (13, "Tingkat diskonto NPV", 0.10), (14, "HPP", 0.40),
    (15, "Sewa per tahun", SEWA), (16, "Gaji per tahun", GAJI),
    (17, "Penjualan Tahun 1 \u2014 Pesimis", 2_000_000_000),
    (18, "Penjualan Tahun 1 \u2014 Normal", 2_560_000_000),
    (19, "Penjualan Tahun 1 \u2014 Optimis", 2_640_000_000),
    (20, "Pertumbuhan penjualan \u2014 Pesimis", 0.0),
    (21, "Pertumbuhan penjualan \u2014 Normal", 0.25),
    (22, "Pertumbuhan penjualan \u2014 Optimis", 0.50),
]
semua_asumsi = True
for rr, label, nilai in asumsi_harapan:
    got_label = ws.cell(row=rr, column=1).value
    got_nilai = ws.cell(row=rr, column=4).value
    if got_label != label or got_nilai != nilai:
        semua_asumsi = False
        print(f"   Asumsi baris {rr}: label={got_label!r} (harap {label!r}), "
              f"nilai={got_nilai!r} (harap {nilai!r})")
cek("tabel Asumsi lengkap 17 baris", semua_asumsi)
cek("pinjaman < investasi awal", PINJAMAN < INVESTASI,
    f"{PINJAMAN:,} < {INVESTASI:,}")

# ---- 3. Blok proyeksi + sel kuning ----
blok = {"pesimis": (26, 30), "normal": (32, 36), "optimis": (38, 42)}
YCOLS = [3, 4, 7, 8, 9, 10, 11]
sel_kuning = 0
sel_kuning_kosong = 0
masalah = []
for key, (r1, r2) in blok.items():
    label_harap = {"pesimis": "Pesimis", "normal": "Normal", "optimis": "Optimis"}[key]
    for rr in range(r1, r2 + 1):
        t_harap = rr - r1 + 1
        if ws.cell(row=rr, column=1).value != label_harap:
            masalah.append(f"{key} baris {rr}: skenario={ws.cell(row=rr, column=1).value!r}")
        if ws.cell(row=rr, column=2).value != t_harap:
            masalah.append(f"{key} baris {rr}: tahun={ws.cell(row=rr, column=2).value!r}")
        if ws.cell(row=rr, column=5).value != SEWA:
            masalah.append(f"{key} baris {rr}: sewa={ws.cell(row=rr, column=5).value!r}")
        if ws.cell(row=rr, column=6).value != GAJI:
            masalah.append(f"{key} baris {rr}: gaji={ws.cell(row=rr, column=6).value!r}")
        for col in range(1, 12):
            c = ws.cell(row=rr, column=col)
            fill = c.fill.fgColor.rgb if c.fill and c.fill.fgColor else None
            is_yellow = isinstance(fill, str) and fill.upper().endswith(YELLOW)
            if col in YCOLS:
                sel_kuning += 1
                if is_yellow and (c.value is None or c.value == ""):
                    sel_kuning_kosong += 1
                else:
                    masalah.append(f"{key} baris {rr} kol {col}: kuning={is_yellow} nilai={c.value!r}")
            else:
                if c.value is None or c.value == "":
                    masalah.append(f"{key} baris {rr} kol {col}: sel terisi kosong")
                if is_yellow:
                    masalah.append(f"{key} baris {rr} kol {col}: sel terisi berwarna kuning")
cek("105 sel jawaban proyeksi kosong + kuning", sel_kuning == 105 and sel_kuning_kosong == 105,
    f"kuning={sel_kuning}, kosong+kuning={sel_kuning_kosong}")
for m in masalah[:10]:
    print("   MASALAH:", m)
cek("tidak ada sel bermasalah di blok proyeksi", not masalah, f"{len(masalah)} masalah")

# Penilaian: baris 5-7, jawaban C,D,E,F (12 sel) + Keputusan 2 sel
pn = wb["Penilaian"]
pen_masalah = []
pen_kuning = 0
for rr in (5, 6, 7):
    if pn.cell(row=rr, column=2).value != INVESTASI:
        pen_masalah.append(f"Penilaian baris {rr}: investasi={pn.cell(row=rr, column=2).value!r}")
    for col in (3, 4, 5, 6):
        c = pn.cell(row=rr, column=col)
        fill = c.fill.fgColor.rgb if c.fill and c.fill.fgColor else None
        is_yellow = isinstance(fill, str) and fill.upper().endswith(YELLOW)
        pen_kuning += 1
        if not (is_yellow and (c.value is None or c.value == "")):
            pen_masalah.append(f"Penilaian baris {rr} kol {col}: kuning={is_yellow} nilai={c.value!r}")
for (rr, col) in [(10, 3), (11, 3)]:
    c = pn.cell(row=rr, column=col)
    fill = c.fill.fgColor.rgb if c.fill and c.fill.fgColor else None
    is_yellow = isinstance(fill, str) and fill.upper().endswith(YELLOW)
    if not (is_yellow and (c.value is None or c.value == "")):
        pen_masalah.append(f"Keputusan baris {rr}: kuning={is_yellow} nilai={c.value!r}")
cek("12 sel jawaban Penilaian + 2 sel Keputusan kosong + kuning",
    pen_kuning == 12 and not pen_masalah, f"{len(pen_masalah)} masalah")
for m in pen_masalah[:10]:
    print("   MASALAH:", m)

# ---- 4. meta.json vs hitungan independen ----
cek("meta kode/tingkat/hadiah/skor",
    meta.get("kode_tantangan") == "X-04" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 80,
    f"{meta.get('kode_tantangan')}/{meta.get('tingkat')}/{meta.get('hadiah_koin')}/{meta.get('skor_minimum')}")
cek("meta sheets", meta.get("sheets") == ["Instruksi", "Asumsi & Proyeksi", "Penilaian"])
cek("meta keputusan", meta.get("keputusan") == "Ambil", str(meta.get("keputusan")))

npv_diff = {}
for key in SKEN:
    m_sken = meta["skenario_harapan"][key]
    i_sken = indep[key]
    cek(f"{key}: penjualan_tahun_1 + pertumbuhan",
        m_sken["penjualan_tahun_1"] == SKEN[key][0]
        and m_sken["pertumbuhan_persen"] == SKEN[key][1])
    sama = True
    for r_meta, r_indep in zip(m_sken["tahun"], i_sken["tahun"]):
        for k in ("tahun", "penjualan", "hpp", "arus_kas_operasi", "bunga",
                  "cicilan_pokok", "total_cicilan", "arus_setelah_cicilan"):
            if r_meta[k] != r_indep[k]:
                sama = False
                print(f"   {key} thn {r_indep['tahun']} {k}: meta={r_meta[k]} indep={r_indep[k]}")
    cek(f"{key}: 5 tahun arus kas sama persis", sama)
    m_pen = meta["penilaian_harapan"][key]
    cek(f"{key}: total arus 5 thn",
        m_pen["total_arus_setelah_cicilan"] == i_sken["total_arus_setelah_cicilan"],
        f"{m_pen['total_arus_setelah_cicilan']:,}")
    diff = abs(int(m_pen["npv"]) - round(i_sken["npv"]))
    npv_diff[key] = (int(m_pen["npv"]), round(i_sken["npv"]), diff)
    cek(f"{key}: NPV (toleransi Rp1.000.000)", diff <= JT,
        f"meta={m_pen['npv']:,} indep={round(i_sken['npv']):,} selisih={diff:,}")
    cek(f"{key}: payback", m_pen["payback"] == i_sken["payback"],
        f"meta={m_pen['payback']!r} indep={i_sken['payback']!r}")

# ---- 5. Kelipatan Rp1.000.000 ----
semua_kelipatan = True
for key in SKEN:
    for r in indep[key]["tahun"]:
        for k in ("penjualan", "hpp", "arus_kas_operasi", "bunga", "cicilan_pokok",
                  "total_cicilan", "arus_setelah_cicilan"):
            if r[k] % JT != 0:
                semua_kelipatan = False
                print(f"   {key} thn {r['tahun']} {k}={r[k]:,} bukan kelipatan 1jt")
cek("semua arus kas kelipatan Rp1.000.000", semua_kelipatan)

# ---- 6. Tanda NPV ----
cek("NPV Normal > 0", indep["normal"]["npv"] > 0, f"{int(indep['normal']['npv']):,}")
cek("NPV Pesimis < 0", indep["pesimis"]["npv"] < 0, f"{int(indep['pesimis']['npv']):,}")
cek("NPV Optimis > 0", indep["optimis"]["npv"] > 0, f"{int(indep['optimis']['npv']):,}")

# ---- 7. Payback tepat ----
for key in ("normal", "optimis"):
    pb = indep[key]["payback"]
    cek(f"payback {key} bilangan bulat 1-5 dan TEPAT (= investasi)",
        isinstance(pb, int) and 1 <= pb <= 5 and indep[key]["cum_payback"] == INVESTASI,
        f"payback={pb}, kumulatif={indep[key]['cum_payback']:,}, investasi={INVESTASI:,}")
cek("payback pesimis tidak kembali dalam 5 tahun",
    indep["pesimis"]["payback"] == "Tidak kembali dalam 5 tahun"
    and indep["pesimis"]["total_arus_setelah_cicilan"] < INVESTASI,
    f"kumulatif 5 thn={indep['pesimis']['total_arus_setelah_cicilan']:,}")

# ---- 8. Bunga menurun ----
bunga_t1 = indep["normal"]["tahun"][0]["bunga"]
bunga_t5 = indep["normal"]["tahun"][4]["bunga"]
cek("bunga tahun ke-1 > bunga tahun ke-5", bunga_t1 > bunga_t5, f"{bunga_t1:,} > {bunga_t5:,}")

# ---- 9. Template tanpa rumus ----
n_formula = 0
for sh in wb.worksheets:
    for row in sh.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_formula += 1
cek("template formulas = 0", n_formula == 0, f"formulas={n_formula}")

# ---- 10. Contoh rumus di Instruksi: petik lurus + alamat benar ----
ins = wb["Instruksi"]
teks = "\n".join(str(c.value) for row in ins.iter_rows() for c in row if c.value)
rumus_contoh = re.findall(r"=[A-Z0-9$%(),.'!& \-]+", teks)
print("   Contoh rumus ditemukan:", rumus_contoh)
petik_keriting = any(q in t for t in rumus_contoh for q in ("\u201c", "\u201d", "\u2018", "\u2019"))
cek("contoh rumus tanpa petik keriting", not petik_keriting)
alamat_benar = all(a in teks for a in [
    "=C32*(1+25%)", "=C32*40%", "=C32-D32-E32-F32",
    "=12%*($D$8-$D$12*(B32-1))", "=$D$12", "=H32+I32", "=G32-J32",
    "=SUM('Asumsi & Proyeksi'!K32:K36)",
    "=NPV(10%,'Asumsi & Proyeksi'!K32:K36)-B6",
    '=IF(D6>0,"Layak","Tidak layak")',
])
cek("contoh rumus memakai alamat sebenarnya", alamat_benar)

print()
print("NPV per skenario (hitungan independen, dibulatkan ke rupiah):")
for key in ("pesimis", "normal", "optimis"):
    print(f"  {key}: NPV={int(indep[key]['npv']):,}  payback={indep[key]['payback']}  "
          f"total_arus={indep[key]['total_arus_setelah_cicilan']:,}")
print()
print("HASIL:", "SEMUA LOLOS" if ok else "ADA YANG GAGAL")
sys.exit(0 if ok else 1)
