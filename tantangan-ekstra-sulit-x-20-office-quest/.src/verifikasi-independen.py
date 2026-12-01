#!/usr/bin/env python3
"""Verifikasi independen X-20 (Batch 4, Ekstra Sulit) — BUKAN salinan generator.
Membaca .xlsx dari disk, menghitung ulang jawaban dengan Fraction dari data
mentah di sheet Data Energi, membandingkan dengan meta.json.
Catatan: area kosong di luar tabel yang lebih sempit adalah disengaja
(pola X-07/X-11/X-18): Blok 1 Audit hanya memakai kolom A:F, sedangkan
sheet selebar 8 kolom karena Blok 3/4 butuh 8 kolom — G:H baris 6-18 kosong.
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-20-office-quest.xlsx")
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
        batas = {"ROUND": {2}, "IF": {3}, "COUNTIF": {2}, "SUMIF": {2, 3}}
        if fn in batas and nargs not in batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {batas[fn]}): ...{teks[max(0, m.start()-10):k+5]}...")
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-20 ==")
cek("X-20: 3 sheet nama benar", wb.sheetnames == ["Instruksi", "Data Energi", "Audit Energi"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("X-20: judul", ws_i["A1"].value == "X-20 — Audit Energi dan Efisiensi Pabrik", str(ws_i["A1"].value))
cek("X-20: subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT", str(ws_i["A2"].value))
cek("X-20: info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-20", "Ekstra Sulit", "Dito", "Studi Kasus — Efisiensi Operasional",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian) + EKS-15 Topi Fedora Eksklusif Direktur",
     "Skor ≥ 80",
     "Angka kuncinya adalah per unit, bukan total tagihan — total selalu naik bila produksi naik."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("X-20: meta kode/tingkat/hadiah/skor/EKS-15", meta.get("kode_tantangan") == "X-20" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 80
    and meta.get("hadiah_item_eksklusif") == "EKS-15 Topi Fedora Eksklusif Direktur",
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum", "hadiah_item_eksklusif")}))
cek("X-20: meta sheets/slug", meta.get("sheets") == ["Instruksi", "Data Energi", "Audit Energi"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-20-office-quest", str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("X-20: 0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

bad_q, bad_a = [], []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad_q.append(m.group(0)[:80])
            bad_a += cek_argumen_rumus(c.value)
cek("X-20: contoh rumus pakai petik lurus", not bad_q, str(bad_q[:3]))
cek("X-20: contoh rumus argumen fungsinya benar", not bad_a, str(bad_a[:3]))

teks_instruksi = "\n".join(str(ws_i.cell(r, 1).value or "") for r in range(1, ws_i.max_row + 1))
cek("X-20: contoh rumus kunci ada persis",
    all(f in teks_instruksi for f in ["=C7*D7", "=C7/B7", "=E7", "=E18", "=E22-E21", "=E23/E21",
                                       "=(B18-B7)*F7*D7", "=C18*(D18-D7)", "=B18*(F18-F7)*D7",
                                       "=E25+E26+E27", "=C32-B32", "=D32/B32", "=D32*F32",
                                       "=G32*$D$18", "=E24", "=(B18-B7)/B7"]),
    "ada contoh rumus yang hilang/berbeda")
cek("X-20: contoh rumus tanpa koma desimal (1.5, bukan 1,5)",
    not re.search(r"=\S*?\d,\d", teks_instruksi), "ada koma desimal di contoh rumus")

# ---- Data mentah ----
ws_d = wb["Data Energi"]
bulan = [ws_d.cell(r, 1).value for r in range(7, 19)]
prod = [ws_d.cell(r, 2).value for r in range(7, 19)]
kons = [ws_d.cell(r, 3).value for r in range(7, 19)]
tarif = [ws_d.cell(r, 4).value for r in range(7, 19)]
lini = []
for r in range(22, 26):
    lini.append({"lini": ws_d.cell(r, 1).value, "awal": ws_d.cell(r, 2).value,
                 "akhir": ws_d.cell(r, 3).value, "prod_thn": ws_d.cell(r, 4).value})
cek("X-20: 12 bulan Jan-Des 2026", len(bulan) == 12 and bulan[0].startswith("Januari") and bulan[-1].startswith("Desember"),
    str(bulan[:2]) + str(bulan[-1:]))
cek("X-20: produksi Jan 10.000 -> Des 11.000 (+10% persis)",
    prod[0] == 10000 and prod[11] == 11000 and Fraction(prod[11] - prod[0], prod[0]) == Fraction(1, 10),
    f"{prod[0]}/{prod[11]}")
cek("X-20: tarif Jan 1.650 -> Des 1.800", tarif[0] == 1650 and tarif[11] == 1800, f"{tarif[0]}/{tarif[11]}")
cek("X-20: konsumsi Jan 24.000, Des 30.800", kons[0] == 24000 and kons[11] == 30800, f"{kons[0]}/{kons[11]}")
cek("X-20: produksi kelipatan 100, tarif kelipatan 25",
    all(p % 100 == 0 for p in prod) and all(t % 25 == 0 for t in tarif), "ada nilai di luar syarat")
cek("X-20: jumlah kWh/unit awal lini 2,4 dan akhir 2,8",
    sum(F(l["awal"]) for l in lini) == Fraction("2.4") and sum(F(l["akhir"]) for l in lini) == Fraction("2.8"),
    f"awal={sum(F(l['awal']) for l in lini)} akhir={sum(F(l['akhir']) for l in lini)}")
cek("X-20: produksi lini = total produksi tahunan 126.500",
    sum(l["prod_thn"] for l in lini) == sum(prod) == 126500,
    f"lini={sum(l['prod_thn'] for l in lini)} tahunan={sum(prod)}")

# ---- Hitung ulang bulanan ----
bh = {e["bulan"]: e for e in meta.get("bulanan_harapan", [])}
bad = []
for i in range(12):
    nama = BULAN_NAMA = bulan[i].replace(" 2026", "")
    kwhu = Fraction(kons[i], prod[i])
    tag = kons[i] * tarif[i]
    e = bh.get(nama, {})
    if e.get("produksi") != prod[i] or e.get("konsumsi") != kons[i] or e.get("tarif") != tarif[i] \
            or e.get("tagihan") != tag or F(e.get("kwh_per_unit", 0)) != kwhu:
        bad.append((nama, e, int(tag), float(kwhu)))
    if (kwhu * 10).denominator != 1:
        bad.append((nama, "kWh/unit bukan 1 desimal", kwhu))
cek("X-20: meta bulanan 12 bulan = hitungan (tagihan, kWh/unit)", not bad, str(bad[:4]))

# ---- Dekomposisi ----
dk = meta.get("dekomposisi_harapan", {})
tag_jan, tag_des = kons[0] * tarif[0], kons[11] * tarif[11]
ev = (prod[11] - prod[0]) * Fraction(kons[0], prod[0]) * tarif[0]
et = kons[11] * (tarif[11] - tarif[0])
ee = prod[11] * (Fraction(kons[11], prod[11]) - Fraction(kons[0], prod[0])) * tarif[0]
cek("X-20: meta dekomposisi = hitungan (3 efek + pembuktian)",
    dk.get("tagihan_januari") == tag_jan and dk.get("tagihan_desember") == tag_des
    and dk.get("kenaikan") == tag_des - tag_jan
    and F(dk.get("kenaikan_persen", 0)) == Fraction(2, 5)
    and dk.get("efek_volume") == int(ev) and dk.get("efek_tarif") == int(et)
    and dk.get("efek_efisiensi") == int(ee) and dk.get("pembuktian") == int(ev + et + ee),
    f"meta={dk} hitung={tag_jan}/{tag_des}/{int(ev)}/{int(et)}/{int(ee)}")
cek("X-20: pembuktian = kenaikan tagihan persis (15.840.000)",
    int(ev + et + ee) == tag_des - tag_jan == 15_840_000,
    f"{int(ev + et + ee)} vs {tag_des - tag_jan}")
cek("X-20: kenaikan tagihan 40% persis, volume 10% persis",
    Fraction(tag_des - tag_jan, tag_jan) == Fraction(2, 5)
    and Fraction(prod[11] - prod[0], prod[0]) == Fraction(1, 10), "persen tidak persis")

# ---- Lini ----
lh = {e["lini"]: e for e in meta.get("lini_harapan", [])}
bad = []
for l in lini:
    naik = F(l["akhir"]) - F(l["awal"])
    persen = naik / F(l["awal"]) if l["awal"] else Fraction(0)
    kelebihan = naik * l["prod_thn"]
    hemat = kelebihan * tarif[11]
    e = lh.get(l["lini"], {})
    if F(e.get("kwh_awal", 0)) != F(l["awal"]) or F(e.get("kwh_akhir", 0)) != F(l["akhir"]) \
            or F(e.get("kenaikan", 0)) != naik \
            or round(float(persen), 4) != e.get("kenaikan_persen") \
            or e.get("produksi_per_tahun") != l["prod_thn"] \
            or e.get("kelebihan_kwh") != int(kelebihan) or e.get("potensi_hemat") != int(hemat):
        bad.append((l["lini"], e, float(naik), round(float(persen), 4), int(kelebihan), int(hemat)))
cek("X-20: meta 4 lini = hitungan (kenaikan, %, kelebihan, hemat)", not bad, str(bad[:4]))
persen_lini = [round(float((F(l["akhir"]) - F(l["awal"])) / F(l["awal"])), 4) for l in lini]
cek("X-20: kenaikan % 4 lini semua berbeda",
    len(set(persen_lini)) == 4, str(persen_lini))
terburuk = max(lini, key=lambda l: (F(l["akhir"]) - F(l["awal"])) / F(l["awal"]))
cek("X-20: tepat 1 lini terburuk dengan jarak jelas (Perakitan 66,67% vs #2 20%)",
    terburuk["lini"] == "Lini Perakitan"
    and sorted(persen_lini, reverse=True)[0] - sorted(persen_lini, reverse=True)[1] >= 0.2,
    f"{terburuk['lini']} {sorted(persen_lini, reverse=True)}")
rek = meta.get("rekap_harapan", {})
hemat_terburuk = int((F(terburuk["akhir"]) - F(terburuk["awal"])) * terburuk["prod_thn"] * tarif[11])
cek("X-20: meta rekap = hitungan (lini terburuk, hemat 14.400.000, 2 persen)",
    rek.get("lini_terburuk") == "Lini Perakitan" and rek.get("potensi_hemat_tahunan") == hemat_terburuk == 14_400_000
    and F(rek.get("kenaikan_tagihan_persen", 0)) == Fraction(2, 5)
    and F(rek.get("kenaikan_volume_persen", 0)) == Fraction(1, 10),
    f"meta={rek} hitung hemat={hemat_terburuk}")

# ---- Sel jawaban kuning kosong ----
ws_a = wb["Audit Energi"]
jawab_a = [(r, c) for r in range(7, 19) for c in (5, 6)]
jawab_a += [(r, 5) for r in range(21, 29)]
jawab_a += [(r, c) for r in range(32, 36) for c in (4, 5, 7, 8)]
jawab_a += [(r, 6) for r in range(38, 42)]
cek("X-20: 52 sel jawaban kuning kosong (24+8+16+4)",
    len(jawab_a) == 52 and all(ws_a.cell(r, c).value is None and is_yellow(ws_a.cell(r, c)) for r, c in jawab_a),
    f"n={len(jawab_a)}")
cek("X-20: Blok 1 meniru data (produksi, konsumsi, tarif)",
    all(ws_a.cell(r, 2).value == prod[r - 7] and ws_a.cell(r, 3).value == kons[r - 7]
        and ws_a.cell(r, 4).value == tarif[r - 7] for r in range(7, 19)),
    "ada data Blok 1 yang tidak sama dengan Data Energi")
cek("X-20: Blok 3 meniru data lini",
    all(ws_a.cell(r, 2).value == lini[r - 32]["awal"] and ws_a.cell(r, 3).value == lini[r - 32]["akhir"]
        and ws_a.cell(r, 6).value == lini[r - 32]["prod_thn"]
        and ws_a.cell(r, 1).value == lini[r - 32]["lini"] for r in range(32, 36)),
    "ada data Blok 3 yang tidak sama dengan Data Energi")
stray = []
pemisah = {"Data Energi": {4, 19}, "Audit Energi": {4, 19, 29, 36}}
luar = {("Audit Energi", r, c) for r in range(6, 19) for c in (7, 8)}  # Blok 1 hanya A:F; sheet 8 kolom karena Blok 3/4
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
                stray.append(f"{ws.title}!{c.coordinate}")
cek("X-20: tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-20: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
