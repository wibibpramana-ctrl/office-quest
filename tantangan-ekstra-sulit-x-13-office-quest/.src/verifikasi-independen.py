#!/usr/bin/env python3
"""Verifikasi independen X-13 — TIDAK mengimpor generator.

Membaca .xlsx dari disk, menghitung ulang semua jawaban harapan dengan
Fraction dari data mentah sheet "Laporan Anak Perusahaan", membandingkan
dengan meta.json. Memeriksa juga: nama sheet, judul/subjudul/info Instruksi,
0 rumus terisi, contoh rumus (petik lurus + jumlah argumen fungsi via parser
kedalaman kurung, pelajaran M-18/X-07), sel jawaban kuning kosong, dan tidak
ada sel kosong lain kecuali baris pemisah yang disengaja.
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-13-office-quest.xlsx")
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
        batas = {"ROUND": 2, "IF": 3, "COUNTIF": 2, "SUMIF": 2}
        if fn in batas and nargs != batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {batas[fn]})")
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-13 ==")
cek("X-13: 3 sheet nama benar",
    wb.sheetnames == ["Instruksi", "Laporan Anak Perusahaan", "Konsolidasi"],
    str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("X-13: judul", ws_i["A1"].value == "X-13 — Konsolidasi Multi Mata Uang",
    str(ws_i["A1"].value))
cek("X-13: subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("X-13: info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-13", "Ekstra Sulit", "Rina", "Studi Kasus — Konsolidasi / Selisih Kurs",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)", "Skor ≥ 85",
     "Memakai kurs yang salah untuk satu kelompok akun membuat selisih kursnya tidak masuk akal — dan itu yang dinilai."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("X-13: meta kode/tingkat/hadiah/skor",
    meta.get("kode_tantangan") == "X-13" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 85,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("X-13: meta sheets/slug",
    meta.get("sheets") == ["Instruksi", "Laporan Anak Perusahaan", "Konsolidasi"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-13-office-quest",
    str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("X-13: 0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

bad_q, bad_a, bad_koma = [], [], []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad_q.append(m.group(0)[:80])
                if re.search(r"\d,\d", m.group(0)):
                    bad_koma.append(m.group(0)[:80])
            bad_a += cek_argumen_rumus(c.value)
cek("X-13: contoh rumus pakai petik lurus", not bad_q, str(bad_q[:3]))
cek("X-13: contoh rumus tanpa koma desimal", not bad_koma, str(bad_koma[:3]))
cek("X-13: contoh rumus argumen fungsinya benar", not bad_a, str(bad_a[:3]))

# ---- Data mentah dari sheet Laporan ----
lp = wb["Laporan Anak Perusahaan"]
neraca = {}
for r in range(7, 19):
    neraca[lp.cell(r, 1).value] = lp.cell(r, 2).value
lr = {}
for r in range(22, 27):
    lr[lp.cell(r, 1).value] = lp.cell(r, 2).value
kurs = {}
for r in range(30, 33):
    kurs[lp.cell(r, 1).value] = lp.cell(r, 2).value
induk = {}
for r in range(36, 42):
    induk[lp.cell(r, 1).value] = lp.cell(r, 2).value

cek("X-13: neraca anak balance dalam USD",
    neraca["Total Aktiva"] == neraca["Total Utang"] + neraca["Total Modal"],
    f"{neraca['Total Aktiva']} vs {neraca['Total Utang']}+{neraca['Total Modal']}")
cek("X-13: Laba Bersih LR = Laba Bersih di neraca",
    lr["Laba Bersih"] == neraca["Laba Bersih Tahun Berjalan"],
    f"{lr['Laba Bersih']} vs {neraca['Laba Bersih Tahun Berjalan']}")
cek("X-13: Laba Kotor = Penjualan - HPP (USD)",
    lr["Laba Kotor"] == lr["Penjualan"] - lr["HPP"], str(lr["Laba Kotor"]))
cek("X-13: Investasi pada Anak = Modal Saham x Kurs Historis",
    induk["Investasi pada Anak Perusahaan"] == neraca["Modal Saham"] * kurs["Kurs Historis"],
    f"{induk['Investasi pada Anak Perusahaan']} vs {neraca['Modal Saham']}*{kurs['Kurs Historis']}")
cek("X-13: semua nilai USD kelipatan 2.000",
    all(v % 2000 == 0 for v in list(neraca.values()) + list(lr.values())),
    "ada nilai USD bukan kelipatan 2.000")
cek("X-13: kurs 16.000 / 15.000 / 15.500",
    kurs == {"Kurs Penutup": 16000, "Kurs Historis": 15000, "Kurs Rata-rata": 15500},
    str(kurs))
cek("X-13: induk balance (Aktiva = Utang + Modal)",
    induk["Aktiva Induk"] == induk["Utang Induk"] + induk["Modal Induk"],
    str(induk))

# ---- Hitung ulang independen ----
F = Fraction
JENIS = {"Kas": "Penutup", "Piutang": "Penutup", "Persediaan": "Penutup",
         "Aset Tetap": "Penutup", "Total Aktiva": "Penutup",
         "Utang Usaha": "Penutup", "Utang Bank": "Penutup", "Total Utang": "Penutup",
         "Modal Saham": "Historis"}
K = {"Penutup": F(kurs["Kurs Penutup"]), "Historis": F(kurs["Kurs Historis"]),
     "Rata-rata": F(kurs["Kurs Rata-rata"])}
terj = {}
for akun in ["Kas", "Piutang", "Persediaan", "Aset Tetap", "Total Aktiva",
             "Utang Usaha", "Utang Bank", "Total Utang", "Modal Saham"]:
    terj[akun] = {"usd": neraca[akun], "jenis_kurs": JENIS[akun],
                  "kurs": K[JENIS[akun]], "nilai_rp": F(neraca[akun]) * K[JENIS[akun]]}
lr_h = {}
for baris in ["Penjualan", "HPP", "Laba Kotor", "Beban Operasi", "Laba Bersih"]:
    lr_h[baris] = {"usd": lr[baris], "jenis_kurs": "Rata-rata",
                   "kurs": K["Rata-rata"], "nilai_rp": F(lr[baris]) * K["Rata-rata"]}
lda_awal = F(neraca["Laba Ditahan Awal"]) * K["Historis"]
lb_rp = lr_h["Laba Bersih"]["nilai_rp"]
lda_akhir = lda_awal + lb_rp
selisih = (terj["Total Aktiva"]["nilai_rp"] - terj["Total Utang"]["nilai_rp"]
           - terj["Modal Saham"]["nilai_rp"] - lda_akhir)
tma = terj["Modal Saham"]["nilai_rp"] + lda_akhir + selisih
pemb_anak = terj["Total Aktiva"]["nilai_rp"] - terj["Total Utang"]["nilai_rp"] - tma
akt_g = F(induk["Aktiva Induk"]) + terj["Total Aktiva"]["nilai_rp"] - F(induk["Investasi pada Anak Perusahaan"])
ut_g = F(induk["Utang Induk"]) + terj["Total Utang"]["nilai_rp"]
mod_g = F(induk["Modal Induk"]) + tma - F(induk["Investasi pada Anak Perusahaan"])
pemb_g = akt_g - ut_g - mod_g

th_meta = {e["akun"]: e for e in meta.get("terjemahan_harapan", [])}
bad = []
for akun, h in terj.items():
    e = th_meta.get(akun, {})
    for k in ("usd", "jenis_kurs", "kurs", "nilai_rp"):
        if e.get(k) != h[k]:
            bad.append((akun, k, e.get(k), h[k]))
cek("X-13: meta terjemahan_harapan 9 akun = hitungan independen", not bad,
    str(bad[:4]))
lr_meta = {e["baris"]: e for e in meta.get("laba_rugi_harapan", [])}
bad = []
for baris, h in lr_h.items():
    e = lr_meta.get(baris, {})
    for k in ("usd", "jenis_kurs", "kurs", "nilai_rp"):
        if e.get(k) != h[k]:
            bad.append((baris, k, e.get(k), h[k]))
cek("X-13: meta laba_rugi_harapan 5 baris = hitungan independen", not bad,
    str(bad[:4]))
cek("X-13: meta kurs_harapan",
    meta.get("kurs_harapan") == {"historis": 15000, "penutup": 16000, "rata_rata": 15500},
    str(meta.get("kurs_harapan")))
ldh = meta.get("laba_ditahan_harapan", {})
cek("X-13: meta laba_ditahan_harapan",
    ldh.get("awal_rp") == lda_awal and ldh.get("laba_bersih_rp") == lb_rp
    and ldh.get("akhir_rp") == lda_akhir and ldh.get("awal_usd") == neraca["Laba Ditahan Awal"],
    str(ldh))
cek("X-13: meta selisih_kurs = 280.000.000 (tidak nol)",
    meta.get("selisih_kurs") == selisih == 280000000,
    f"meta={meta.get('selisih_kurs')} hitung={selisih}")
kh = meta.get("konsolidasi_harapan", {})
cek("X-13: meta konsolidasi_harapan = hitungan independen",
    kh.get("total_modal_anak_rp") == tma and kh.get("pembuktian_neraca_anak") == pemb_anak
    and kh.get("total_aktiva_gabungan") == akt_g and kh.get("total_utang_gabungan") == ut_g
    and kh.get("total_modal_gabungan") == mod_g and kh.get("pembuktian_gabungan") == pemb_g
    and kh.get("investasi_pada_anak") == induk["Investasi pada Anak Perusahaan"],
    str(kh))
cek("X-13: kedua pembuktian = 0", pemb_anak == 0 and pemb_g == 0,
    f"anak={pemb_anak} gab={pemb_g}")
cek("X-13: total gabungan semuanya positif", akt_g > 0 and ut_g > 0 and mod_g > 0,
    f"{akt_g}/{ut_g}/{mod_g}")
cek("X-13: semua nilai Rp kelipatan 1.000.000",
    all(int(v) % 1000000 == 0 for v in
        [t["nilai_rp"] for t in terj.values()] + [l["nilai_rp"] for l in lr_h.values()]
        + [lda_awal, lb_rp, lda_akhir, selisih, tma, akt_g, ut_g, mod_g]),
    "ada nilai Rp bukan kelipatan 1.000.000")

# ---- Sel jawaban kuning kosong ----
ks = wb["Konsolidasi"]
jawab = [(r, c) for r in range(7, 16) for c in (4, 5)]
jawab += [(r, c) for r in range(19, 24) for c in (4, 5)]
jawab += [(r, 5) for r in range(27, 34)] + [(r, 5) for r in range(35, 39)]
cek("X-13: 39 sel jawaban kuning kosong (18+10+11)",
    len(jawab) == 39 and all(ks.cell(r, c).value is None and is_yellow(ks.cell(r, c)) for r, c in jawab),
    f"n={len(jawab)}")
cek("X-13: USD + Jenis Kurs terisi di Blok 1/2 (bukan kuning)",
    all(ks.cell(r, 2).value is not None and not is_yellow(ks.cell(r, 2))
        and ks.cell(r, 3).value is not None and not is_yellow(ks.cell(r, 3))
        for r in list(range(7, 16)) + list(range(19, 24))),
    "ada sel terisi yang salah")
cek("X-13: label Blok 3 (A:D) terisi, bukan kuning",
    all(ks.cell(r, 1).value is not None and not is_yellow(ks.cell(r, 1))
        for r in list(range(27, 34)) + list(range(35, 39))),
    "ada label Blok 3 yang kosong/kuning")
stray = []
pemisah = {"Laporan Anak Perusahaan": {4, 19, 27, 33},
           "Konsolidasi": {4, 16, 24}}
for ws, jawab_ws in ((lp, []), (ks, jawab)):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pemisah[ws.title]:
                continue
            if c.value is None and (c.row, c.column) not in jawab_ws:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("X-13: tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-13: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
