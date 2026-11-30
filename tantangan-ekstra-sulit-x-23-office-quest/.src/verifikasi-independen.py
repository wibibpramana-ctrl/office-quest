#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Ekstra Sulit X-23 Office Quest (xlsx).

Membaca .xlsx dari disk dan menghitung ulang jawaban dari data mentah di
sheet Data Proyek — TIDAK mengimpor generator. Selisih harga/volume,
kategori, kelebihan bayar per item (rumus efek harga + efek volume, dengan
IF untuk Fiktif), dan rekap per kategori + total dihitung ulang dengan
Fraction dan dibandingkan dengan meta.json.

Juga memeriksa contoh rumus di Instruksi dua lapis (pelajaran X-07/X-21):
 (a) sintaks — petik lurus dan jumlah argumen fungsi benar (parser
     kedalaman kurung);
 (b) semantik — contoh rumus Kelebihan Bayar dan Kategori dievaluasi pada
     satu baris contoh tiap kategori dan hasilnya dibandingkan dengan meta.
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-23-office-quest.xlsx")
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


def F(v):
    return Fraction(v) if isinstance(v, int) else Fraction(str(v))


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
        batas = {"IF": {3}, "AND": {2, 3, 4, 5}, "OR": {2, 3, 4, 5},
                 "COUNTIF": {2}, "SUMIF": {2, 3}, "SUM": {1, 2, 3, 4, 5},
                 "ROUND": {2}, "MIN": {1, 2, 3, 4, 5}, "MAX": {1, 2, 3, 4, 5}}
        if fn in batas and nargs not in batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {sorted(batas[fn])}): ...{teks[max(0, m.start()-10):k+5]}...")
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-23 ==")
cek("X-23: 3 sheet nama benar",
    wb.sheetnames == ["Instruksi", "Data Proyek", "Investigasi Mark-Up"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("X-23: judul",
    ws_i["A1"].value == "X-23 — Investigasi Mark-Up Proyek Konstruksi", str(ws_i["A1"].value))
cek("X-23: subjudul",
    ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("X-23: info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-23", "Ekstra Sulit", "Dito", "Studi Kasus — Audit Proyek",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)",
     "Skor ≥ 90",
     "Pasangan investigasi X-01, tapi di dunia proyek konstruksi."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("X-23: meta kode/tingkat/hadiah/skor",
    meta.get("kode_tantangan") == "X-23" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 90,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("X-23: meta sheets/slug",
    meta.get("sheets") == ["Instruksi", "Data Proyek", "Investigasi Mark-Up"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-23-office-quest", str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("X-23: 0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

bad_q, bad_a = [], []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad_q.append(m.group(0)[:80])
            bad_a += cek_argumen_rumus(c.value)
cek("X-23: contoh rumus pakai petik lurus", not bad_q, str(bad_q[:3]))
cek("X-23: contoh rumus argumen fungsinya benar", not bad_a, str(bad_a[:3]))

teks_instruksi = "\n".join(str(ws_i.cell(r, 1).value or "") for r in range(1, ws_i.max_row + 1))
cek("X-23: contoh rumus kunci ada persis",
    all(f in teks_instruksi for f in [
        "=C7-D7", "=F7-G7",
        "=IF(G7=0,\"Fiktif\",IF(AND(E7>0,H7>0),\"Keduanya\",IF(E7>0,\"Mark-Up Harga\",IF(H7>0,\"Volume Digembungkan\",\"Tidak Ada\"))))",
        "=IF(G7=0,K7,(C7-D7)*F7+(F7-G7)*D7)", "=F7*C7",
        "=COUNTIF($I$7:$I$156,$A160)", "=SUMIF($I$7:$I$156,$A160,$J$7:$J$156)",
        "=SUMIF($I$7:$I$156,$A160,$K$7:$K$156)", "=C165/D165"]),
    "ada contoh rumus yang hilang/berbeda")
cek("X-23: contoh rumus tanpa koma desimal",
    not re.search(r"=[^ ]*\d,\d", teks_instruksi), "ada koma desimal di contoh rumus")

# ---- Data mentah ----
ws_d = wb["Data Proyek"]
data = []
for r in range(7, 157):
    data.append({"kode": ws_d.cell(r, 1).value, "uraian": ws_d.cell(r, 2).value,
                 "satuan": ws_d.cell(r, 3).value, "vol_rab": ws_d.cell(r, 4).value,
                 "harga_rab": ws_d.cell(r, 5).value, "vol_bayar": ws_d.cell(r, 6).value,
                 "harga_bayar": ws_d.cell(r, 7).value, "vol_opname": ws_d.cell(r, 8).value,
                 "harga_pasar": ws_d.cell(r, 9).value})
cek("X-23: 150 item, kode unik, prefix kelompok benar",
    len(data) == 150 and len({d["kode"] for d in data}) == 150
    and all(d["kode"][:3] in ("STR", "ARS", "ME-", "FIN", "EXT") for d in data),
    f"n={len(data)}")
cek("X-23: Harga Dibayar = Harga RAB di semua item",
    all(d["harga_bayar"] == d["harga_rab"] for d in data), "ada harga dibayar != harga RAB")
cek("X-23: semua harga kelipatan Rp1.000, semua volume bilangan bulat",
    all(d["harga_rab"] % 1000 == 0 and d["harga_pasar"] % 1000 == 0 for d in data)
    and all(isinstance(d[k], int) for d in data for k in ("vol_rab", "vol_bayar", "vol_opname")),
    "ada harga/volume tidak bersih")
cek("X-23: 5 kelompok x 30 item",
    all(sum(1 for d in data if d["kode"].startswith(p)) == 30 for p in ("STR", "ARS", "ME-", "FIN", "EXT")),
    "jumlah per kelompok bukan 30")

# ---- Hitung ulang (independen) ----
def kategori_hitung(d):
    if d["vol_opname"] == 0 and d["vol_bayar"] > 0:
        return "Fiktif"
    sh = d["harga_rab"] - d["harga_pasar"]
    sv = d["vol_bayar"] - d["vol_opname"]
    if sh > 0 and sv > 0:
        return "Keduanya"
    if sh > 0:
        return "Mark-Up Harga"
    if sv > 0:
        return "Volume Digembungkan"
    return "Tidak Ada"


ih = {e["kode"]: e for e in meta.get("item_harapan", [])}
bad = []
hitung = {}
for d in data:
    sh = d["harga_rab"] - d["harga_pasar"]
    sv = d["vol_bayar"] - d["vol_opname"]
    kat = kategori_hitung(d)
    jml = d["vol_bayar"] * d["harga_bayar"]
    if kat == "Fiktif":
        kel = jml
    else:
        kel = (d["harga_bayar"] - d["harga_pasar"]) * d["vol_bayar"] + sv * d["harga_pasar"]
    hitung[d["kode"]] = {"sh": sh, "sv": sv, "kat": kat, "kel": kel, "jml": jml}
    e = ih.get(d["kode"], {})
    if e.get("selisih_harga") != sh or e.get("selisih_volume") != sv \
            or e.get("kategori") != kat or e.get("kelebihan_bayar") != kel \
            or e.get("jumlah_dibayar") != jml or e.get("uraian") != d["uraian"]:
        bad.append((d["kode"], e, sh, sv, kat, kel, jml))
cek("X-23: meta 150 item = hitungan independen (selisih, kategori, kelebihan, dibayar)",
    not bad, str(bad[:4]))
cek("X-23: kelebihan bayar per item >= 0, item bersih = 0",
    all(h["kel"] >= 0 for h in hitung.values())
    and all(h["kel"] == 0 for h in hitung.values() if h["kat"] == "Tidak Ada"),
    "ada kelebihan negatif atau item bersih != 0")
from collections import Counter
cnt = Counter(h["kat"] for h in hitung.values())
cek("X-23: jumlah per kategori sesuai yang ditanam (Fiktif 5, Mark-Up 20, Volume 15, Keduanya 6, Bersih 104)",
    cnt["Fiktif"] == 5 and cnt["Mark-Up Harga"] == 20 and cnt["Volume Digembungkan"] == 15
    and cnt["Keduanya"] == 6 and cnt["Tidak Ada"] == 104, str(dict(cnt)))

# ---- Rekap ----
rk = meta.get("rekap_harapan", {})
kat_meta = {e["kategori"]: e for e in rk.get("kategori", [])}
bad = []
for kat in ("Mark-Up Harga", "Volume Digembungkan", "Fiktif", "Keduanya", "Tidak Ada"):
    grup = [h for h in hitung.values() if h["kat"] == kat]
    e = kat_meta.get(kat, {})
    if e.get("jumlah_item") != len(grup) \
            or e.get("kelebihan_bayar") != sum(h["kel"] for h in grup) \
            or e.get("total_dibayar") != sum(h["jml"] for h in grup):
        bad.append((kat, e, len(grup), sum(h["kel"] for h in grup), sum(h["jml"] for h in grup)))
tot_kel = sum(h["kel"] for h in hitung.values())
tot_jml = sum(h["jml"] for h in hitung.values())
cek("X-23: meta rekap per kategori = hitungan", not bad, str(bad[:4]))
cek("X-23: total per kategori = total keseluruhan",
    sum(e["kelebihan_bayar"] for e in kat_meta.values()) == tot_kel == rk.get("total_kelebihan")
    and sum(e["total_dibayar"] for e in kat_meta.values()) == tot_jml == rk.get("total_dibayar")
    and sum(e["jumlah_item"] for e in kat_meta.values()) == 150 == rk.get("total_item"),
    f"meta total={rk.get('total_kelebihan')}/{rk.get('total_dibayar')} hitung={tot_kel}/{tot_jml}")
cek("X-23: persen kelebihan = total kelebihan / total dibayar (4 desimal)",
    F(rk.get("persen_kelebihan", 0)) == Fraction(tot_kel, tot_jml).limit_denominator(10000)
    or abs(float(rk.get("persen_kelebihan", 0)) - tot_kel / tot_jml) < 0.00005,
    f"meta={rk.get('persen_kelebihan')} hitung={tot_kel / tot_jml:.6f}")

# ---- Evaluasi semantik contoh rumus (pelajaran X-21) ----
# Contoh Kelebihan Bayar: =IF(G7=0,K7,(C7-D7)*F7+(F7-G7)*D7) — evaluasi pada
# satu baris contoh tiap kategori, memakai nilai Data (K = F*C).
contoh_kat = {}
for d in data:
    kat = hitung[d["kode"]]["kat"]
    if kat not in contoh_kat:
        contoh_kat[kat] = d
bad = []
for kat, d in contoh_kat.items():
    k_jml = d["vol_bayar"] * d["harga_rab"]
    if d["vol_opname"] == 0:
        hasil = k_jml
    else:
        hasil = (d["harga_rab"] - d["harga_pasar"]) * d["vol_bayar"] \
            + (d["vol_bayar"] - d["vol_opname"]) * d["harga_pasar"]
    if hasil != hitung[d["kode"]]["kel"]:
        bad.append((kat, d["kode"], hasil, hitung[d["kode"]]["kel"]))
    # Contoh rumus Kategori (IF bersarang) pada baris yang sama.
    sh, sv = hitung[d["kode"]]["sh"], hitung[d["kode"]]["sv"]
    if d["vol_opname"] == 0:
        kat_rumus = "Fiktif"
    elif sh > 0 and sv > 0:
        kat_rumus = "Keduanya"
    elif sh > 0:
        kat_rumus = "Mark-Up Harga"
    elif sv > 0:
        kat_rumus = "Volume Digembungkan"
    else:
        kat_rumus = "Tidak Ada"
    if kat_rumus != kat:
        bad.append((kat, d["kode"], "kategori rumus", kat_rumus))
cek("X-23: contoh rumus Kelebihan Bayar + Kategori mengevaluasi ke nilai meta (1 baris per kategori)",
    not bad, str(bad[:4]))

# ---- Sel jawaban kuning kosong ----
ws_v = wb["Investigasi Mark-Up"]
jawab_v = [(r, c) for r in range(7, 157) for c in (5, 8, 9, 10, 11)]
jawab_v += [(r, c) for r in range(160, 165) for c in (2, 3, 4)]
jawab_v += [(165, 2), (165, 3), (165, 4), (166, 3)]
cek("X-23: 769 sel jawaban kuning kosong (750 + 15 + 3 + 1)",
    len(jawab_v) == 769 and all(ws_v.cell(r, c).value is None and is_yellow(ws_v.cell(r, c)) for r, c in jawab_v),
    f"n={len(jawab_v)}")
cek("X-23: Blok 1 meniru data (kode, uraian, harga RAB/pasar, volume dibayar/opname)",
    all(ws_v.cell(r, 1).value == data[r - 7]["kode"] and ws_v.cell(r, 2).value == data[r - 7]["uraian"]
        and ws_v.cell(r, 3).value == data[r - 7]["harga_rab"]
        and ws_v.cell(r, 4).value == data[r - 7]["harga_pasar"]
        and ws_v.cell(r, 6).value == data[r - 7]["vol_bayar"]
        and ws_v.cell(r, 7).value == data[r - 7]["vol_opname"] for r in range(7, 157)),
    "ada data Blok 1 yang tidak sama dengan Data sheet")
cek("X-23: Blok 2 kategori terisi sesuai urutan meta",
    [ws_v.cell(r, 1).value for r in range(160, 165)] ==
    ["Mark-Up Harga", "Volume Digembungkan", "Fiktif", "Keduanya", "Tidak Ada"],
    "label kategori Blok 2 tidak sesuai")
stray = []
pemisah = {"Data Proyek": {4, 157}, "Investigasi Mark-Up": {4, 157}}
for ws, jawab in ((ws_d, []), (ws_v, jawab_v)):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pemisah[ws.title]:
                continue
            if c.value is None and (c.row, c.column) not in jawab:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("X-23: tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-23: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
