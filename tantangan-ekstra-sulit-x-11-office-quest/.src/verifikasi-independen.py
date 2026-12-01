#!/usr/bin/env python3
"""Verifikasi independen X-11 (oleh builder, TIDAK mengimpor generate.py):
membaca .xlsx dari disk, menghitung ulang jawaban dengan Fraction dari data
mentah sheet Data, membandingkan dengan meta.json; memeriksa contoh rumus
di Instruksi dengan parser kedalaman kurung (pelajaran X-07) dan petik
lurus (pelajaran M-18).
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-11-office-quest.xlsx")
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

print("== X-11 ==")
cek("3 sheet nama benar", wb.sheetnames == ["Instruksi", "Data Produksi & Overhead", "Perhitungan ABC"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul", ws_i["A1"].value == "X-11 — Harga Pokok Berbasis Aktivitas di Pabrik Empat Departemen", str(ws_i["A1"].value))
cek("subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT", str(ws_i["A2"].value))
cek("info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-11", "Ekstra Sulit", "Dito", "Studi Kasus — Activity-Based Costing",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)",
     "Skor ≥ 85",
     "Perbandingan metode lama vs ABC adalah inti pelajaran kasus ini."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode/tingkat/hadiah/skor", meta.get("kode_tantangan") == "X-11" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 85,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))

n_rumus = sum(1 for ws in wb for row in ws.iter_rows() for c in row
              if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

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

# ---- Data mentah ----
ds = wb["Data Produksi & Overhead"]
produk = []
for r in range(6, 12):
    produk.append({"nama": ds.cell(r, 1).value, "vol": ds.cell(r, 2).value,
                   "tk": Fraction(str(ds.cell(r, 3).value)), "mesin": Fraction(str(ds.cell(r, 4).value)),
                   "setup": ds.cell(r, 5).value, "insp": ds.cell(r, 6).value,
                   "kemas": ds.cell(r, 7).value, "mat": ds.cell(r, 8).value,
                   "bahan": ds.cell(r, 9).value, "upah": ds.cell(r, 10).value,
                   "jual": ds.cell(r, 11).value})
cek("6 produk, nama berbeda", len({p["nama"] for p in produk}) == 6, str([p["nama"] for p in produk]))
pools = {}
for r in range(15, 19):
    pools[ds.cell(r, 1).value] = ds.cell(r, 2).value
cek("4 pool = total overhead 600.000.000",
    pools == {"Setup Mesin": 150_000_000, "Inspeksi": 120_000_000,
              "Pengemasan": 180_000_000, "Penanganan Material": 150_000_000}
    and ds.cell(19, 2).value == 600_000_000, str(pools))
cek("tarif lama 30.000 di B22", ds.cell(22, 2).value == 30_000, str(ds.cell(22, 2).value))
tot_dl = sum(p["vol"] * p["tk"] for p in produk)
cek("total jam TK 20.000 (600jt / 20rb = 30rb)",
    tot_dl == 20_000 and Fraction(600_000_000, tot_dl) == 30_000, str(tot_dl))

# ---- Hitung ulang ----
tot = {"Setup Mesin": sum(p["setup"] for p in produk),
       "Inspeksi": sum(p["insp"] for p in produk),
       "Pengemasan": sum(p["kemas"] for p in produk),
       "Penanganan Material": sum(p["mat"] for p in produk)}
tarif = {"Setup Mesin": Fraction(pools["Setup Mesin"], tot["Setup Mesin"]),
         "Inspeksi": Fraction(pools["Inspeksi"], tot["Inspeksi"]),
         "Pengemasan": Fraction(pools["Pengemasan"], tot["Pengemasan"]),
         "Penanganan Material": Fraction(pools["Penanganan Material"], tot["Penanganan Material"])}
slug_akt = {"Setup Mesin": "setup_mesin", "Inspeksi": "inspeksi",
            "Pengemasan": "pengemasan", "Penanganan Material": "penanganan_material"}
th = meta["tarif_harapan"]
bad = []
for nama, s in slug_akt.items():
    if th[s]["total_pemicu"] != tot[nama] or th[s]["tarif"] != tarif[nama] or th[s]["pool"] != pools[nama]:
        bad.append((nama, th[s], tot[nama], tarif[nama]))
cek("tarif_harapan = hitungan (4/4, tarif bulat)", not bad and all(t.denominator == 1 for t in tarif.values()), str(bad))

ab = wb["Perhitungan ABC"]
cek("pool Blok 1 = Data", all(ab.cell(r, 2).value == pools[n] for r, n in
    ((6, "Setup Mesin"), (7, "Inspeksi"), (8, "Pengemasan"), (9, "Penanganan Material"))),
    str([ab.cell(r, 2).value for r in range(6, 10)]))
cek("satuan Blok 1", [ab.cell(r, 4).value for r in range(6, 10)] == ["kali", "kali", "unit", "kg"],
    str([ab.cell(r, 4).value for r in range(6, 10)]))

slug_prod = {"Kopi Sachet": "kopi_sachet", "Kopi Premium Kaleng": "kopi_premium_kaleng",
             "Teh Celup Kotak": "teh_celup_kotak", "Biskuit Kaleng Premium": "biskuit_kaleng_premium",
             "Gula Pasir 1 kg": "gula_pasir_1kg", "Susu UHT 1 L": "susu_uht_1l"}
ph = meta["produk_harapan"]
bad = []
tot_abc = Fraction(0)
for i, p in enumerate(produk):
    r = 13 + i
    oh = {"setup_mesin": tarif["Setup Mesin"] * p["setup"],
          "inspeksi": tarif["Inspeksi"] * p["insp"],
          "pengemasan": tarif["Pengemasan"] * p["kemas"],
          "penanganan_material": tarif["Penanganan Material"] * p["mat"]}
    tot_oh = sum(oh.values())
    hpp_abc = p["bahan"] + p["upah"] + tot_oh / p["vol"]
    hpp_lama = p["bahan"] + p["upah"] + Fraction(30_000) * p["tk"]
    tot_abc += tot_oh
    e = ph[slug_prod[p["nama"]]]
    exp = {"overhead_setup": oh["setup_mesin"], "overhead_inspeksi": oh["inspeksi"],
           "overhead_pengemasan": oh["pengemasan"], "overhead_material": oh["penanganan_material"],
           "total_overhead": tot_oh, "hpp_abc": hpp_abc, "hpp_lama": hpp_lama,
           "selisih": hpp_abc - hpp_lama,
           "status": "Rugi" if p["jual"] < hpp_abc else "Untung"}
    for k, v in exp.items():
        if e.get(k) != v:
            bad.append((p["nama"], k, e.get(k), v))
    # Blok 2 di file meniru data Data sheet.
    if not (ab.cell(r, 1).value == p["nama"] and ab.cell(r, 2).value == p["vol"]
            and ab.cell(r, 3).value == p["bahan"] and ab.cell(r, 4).value == p["upah"]
            and ab.cell(r, 13).value == p["jual"]):
        bad.append((p["nama"], "blok2-terisi", "tidak cocok dengan Data"))
cek("produk_harapan = hitungan (6/6) + Blok 2 meniru Data", not bad, str(bad[:5]))
cek("semua HPP bulat", all(Fraction(v["hpp_abc"]).denominator == 1 and Fraction(v["hpp_lama"]).denominator == 1
                           for v in ph.values()), "ada HPP tidak bulat")
cek("minimal 2 produk Rugi", sum(1 for v in ph.values() if v["status"] == "Rugi") >= 2,
    str({k: v["status"] for k, v in ph.items()}))
cek("produk sederhana HPP lama > HPP ABC", ph["kopi_sachet"]["selisih"] < 0, str(ph["kopi_sachet"]["selisih"]))
cek("produk rumit HPP lama < HPP ABC", ph["kopi_premium_kaleng"]["selisih"] > 0, str(ph["kopi_premium_kaleng"]["selisih"]))
cek("pembuktian: total ABC = pool, selisih 0",
    meta["pembuktian"] == {"selisih": 0, "total_overhead_abc": 600_000_000, "total_overhead_pool": 600_000_000}
    and tot_abc == 600_000_000, str(meta["pembuktian"]))

# ---- Sel jawaban kuning kosong ----
jawab = [(r, c) for r in range(6, 10) for c in (3, 5)]
jawab += [(r, c) for r in range(13, 19) for c in (5, 6, 7, 8, 9, 10, 11, 12, 14)]
jawab += [(21, 2), (23, 2)]
cek("64 sel jawaban kuning kosong (8 tarif + 54 produk + 2 pembuktian)",
    len(jawab) == 64 and all(ab.cell(r, c).value is None and is_yellow(ab.cell(r, c)) for r, c in jawab),
    f"n={len(jawab)}")
cek("pool Blok 2 terisi (B22 = 600.000.000, bukan kuning)",
    ab.cell(22, 2).value == 600_000_000 and not is_yellow(ab.cell(22, 2)), str(ab.cell(22, 2).value))
stray = []
for ws, jawab_ws, pemisah in ((ds, [], {12, 20}), (ab, jawab, {10, 19})):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pemisah:
                continue
            # Tabel 2 di Data hanya 4 kolom — E:K baris 14-19 di luar tabel, kosong disengaja
            # (pola yang sama seperti blok Rekap X-07 yang kosong di kolom kanan).
            if ws is ds and 14 <= c.row <= 19 and c.column >= 5:
                continue
            # Blok 1 di ABC hanya 5 kolom (F:N baris 5-9 di luar tabel) dan Blok 3
            # hanya 2 kolom (C:N baris 21-23 di luar tabel) — kosong disengaja.
            if ws is ab and 5 <= c.row <= 9 and c.column >= 6:
                continue
            if ws is ab and 21 <= c.row <= 23 and c.column >= 3:
                continue
            if c.value is None and (c.row, c.column) not in jawab_ws:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-11: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
