#!/usr/bin/env python3
"""Verifikasi independen X-15 (Batch 4, Ekstra Sulit).

Membaca .xlsx dari disk, menghitung ulang jawaban dengan Fraction dari data
mentah di sheet Data Distribusi, membandingkan dengan meta.json — termasuk
pencarian menyeluruh 3^8 penugasan untuk usulan terbaik yang memenuhi
kapasitas. TIDAK mengimpor generator.
"""
import itertools
import json
import re
import sys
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


def cek_argumen_rumus(teks):
    """Daftar fungsi yang jumlah argumennya salah (parser kedalaman kurung).

    Aturan Excel yang benar: ROUND 2 argumen, IF 3 argumen, COUNTIF 2 argumen,
    SUMIF 2 ATAU 3 argumen (sum_range opsional — contoh SUMIF 3 argumen ada di
    brief X-15 sendiri). SUMIFS minimal 3 argumen (range + 1 pasang kriteria).
    """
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
        if fn == "ROUND" and nargs != 2:
            salah.append(f"ROUND punya {nargs} argumen (harusnya 2)")
        if fn == "IF" and nargs != 3:
            salah.append(f"IF punya {nargs} argumen (harusnya 3)")
        if fn == "COUNTIF" and nargs != 2:
            salah.append(f"COUNTIF punya {nargs} argumen (harusnya 2)")
        if fn == "SUMIF" and nargs not in (2, 3):
            salah.append(f"SUMIF punya {nargs} argumen (harusnya 2 atau 3)")
        if fn == "SUMIFS" and (nargs < 3 or nargs % 2 == 0):
            salah.append(f"SUMIFS punya {nargs} argumen (harusnya ganjil >= 3)")
    return salah


p = f"{BASE}/tantangan-ekstra-sulit-x-15-office-quest"
wb = openpyxl.load_workbook(f"{p}/tantangan-ekstra-sulit-x-15-office-quest.xlsx")
meta = json.load(open(f"{p}/meta.json"))

print("== X-15 ==")
cek("X-15: 3 sheet nama benar", wb.sheetnames == ["Instruksi", "Data Distribusi", "Optimasi"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("X-15: judul", ws_i["A1"].value == "X-15 — Optimasi Biaya Distribusi Nasional", str(ws_i["A1"].value))
cek("X-15: subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT", str(ws_i["A2"].value))
cek("X-15: info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-15", "Ekstra Sulit", "Jio", "Studi Kasus — Logistik / Optimasi",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)",
     "Skor ≥ 80, dan biaya usulan harus benar-benar lebih rendah dari biaya saat ini dengan kapasitas tidak dilanggar",
     "Boleh dikerjakan dengan tabel coba-coba yang rapi; tidak wajib memakai Solver, tapi hasil akhirnya harus terbukti lebih murah."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("X-15: meta kode/tingkat/hadiah/skor", meta.get("kode_tantangan") == "X-15" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 80,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("X-15: meta sheets/slug", meta.get("sheets") == ["Instruksi", "Data Distribusi", "Optimasi"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-15-office-quest", str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("X-15: 0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

bad_q, bad_a = [], []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad_q.append(m.group(0)[:80])
            bad_a += cek_argumen_rumus(c.value)
cek("X-15: contoh rumus pakai petik lurus", not bad_q, str(bad_q[:3]))
cek("X-15: contoh rumus argumen fungsinya benar", not bad_a, str(bad_a[:3]))

teks_instruksi = "\n".join(str(ws_i.cell(r, 1).value or "") for r in range(1, ws_i.max_row + 1))
cek("X-15: contoh rumus kunci ada persis",
    all(f in teks_instruksi for f in ["=C7*D7", "=E7", "=SUM(C34:C41)",
                                       '=SUMIF($B$34:$B$41,"Jakarta",$D$34:$D$41)',
                                       '=IF(B45<=C45,"OK","Melebihi")',
                                       "=E7, Biaya Surabaya =E8, Biaya Medan =E9",
                                       '=IF(B51="Jakarta",C51,IF(B51="Surabaya",D51,E51))',
                                       "=SUM(F51:F58)",
                                       '=SUMIF($B$51:$B$58,"Jakarta",$G$51:$G$58)',
                                       "=C67-C68", "=C69/C67"]),
    "ada contoh rumus yang hilang/berbeda")

# ---- Data mentah ----
ws_d = wb["Data Distribusi"]
GUDANG = ["Jakarta", "Surabaya", "Medan"]
wilayah = [ws_d.cell(r, 1).value for r in range(6, 14)]
tarif = {w: {g: ws_d.cell(6 + i, 2 + j).value for j, g in enumerate(GUDANG)}
         for i, w in enumerate(wilayah)}
vol = {ws_d.cell(r, 1).value: ws_d.cell(r, 2).value for r in range(17, 25)}
kap = {ws_d.cell(r, 1).value: ws_d.cell(r, 2).value for r in range(28, 31)}
saat_ini = {ws_d.cell(r, 1).value: ws_d.cell(r, 2).value for r in range(34, 42)}
cek("X-15: 8 wilayah unik", len(set(wilayah)) == 8, str(wilayah))
cek("X-15: 3 gudang (Jakarta/Surabaya/Medan)", set(kap) == set(GUDANG), str(set(kap)))
cek("X-15: semua tarif kelipatan 500",
    all(t % 500 == 0 for w in wilayah for t in tarif[w].values()), "ada tarif bukan kelipatan 500")
cek("X-15: semua volume kelipatan 10", all(v % 10 == 0 for v in vol.values()), "ada volume bukan kelipatan 10")
cek("X-15: total kapasitas >= total volume",
    sum(kap.values()) >= sum(vol.values()), f"{sum(kap.values())} vs {sum(vol.values())}")
cek("X-15: penugasan saat ini = gudang terdekat (Jakarta 2, Surabaya 3, Medan 3)",
    [saat_ini[w] for w in wilayah] == ["Jakarta", "Jakarta", "Surabaya", "Surabaya",
                                        "Surabaya", "Medan", "Medan", "Medan"],
    str([saat_ini[w] for w in wilayah]))

def biaya(w, g):
    return vol[w] * tarif[w][g]

def vol_gudang(p):
    return {g: sum(vol[w] for w in wilayah if p[w] == g) for g in GUDANG}

def layak(p):
    vg = vol_gudang(p)
    return all(vg[g] <= kap[g] for g in GUDANG)

def total(p):
    return sum(biaya(w, p[w]) for w in wilayah)

# ---- Kombinasi ----
mh = meta.get("kombinasi_harapan", [])
cek("X-15: meta kombinasi_harapan 24 entri", len(mh) == 24, f"n={len(mh)}")
bad = []
for e in mh:
    if e.get("tarif") != tarif[e["wilayah"]][e["gudang"]] or e.get("volume") != vol[e["wilayah"]] \
            or e.get("biaya") != biaya(e["wilayah"], e["gudang"]):
        bad.append((e, biaya(e["wilayah"], e["gudang"])))
cek("X-15: meta 24 kombinasi = hitungan (tarif x volume)", not bad, str(bad[:4]))
cek("X-15: semua biaya kombinasi kelipatan 1.000",
    all(e["biaya"] % 1000 == 0 for e in mh), "ada biaya bukan kelipatan 1.000")

# ---- Saat ini ----
ps = meta.get("penugasan_saat_ini", {})
bad = []
for e in ps.get("per_wilayah", []):
    if e.get("gudang") != saat_ini[e["wilayah"]] or e.get("biaya") != biaya(e["wilayah"], saat_ini[e["wilayah"]]) \
            or e.get("volume") != vol[e["wilayah"]]:
        bad.append((e, biaya(e["wilayah"], saat_ini[e["wilayah"]])))
cek("X-15: meta penugasan saat ini per wilayah = hitungan", not bad, str(bad[:4]))
cek("X-15: meta total biaya saat ini = 68.750.000",
    ps.get("total_biaya") == total(saat_ini) == 68_750_000,
    f"meta={ps.get('total_biaya')} hitung={total(saat_ini)}")
vg_cur = vol_gudang(saat_ini)
cek("X-15: meta volume per gudang saat ini = hitungan",
    ps.get("volume_per_gudang") == vg_cur, f"meta={ps.get('volume_per_gudang')} hitung={vg_cur}")
cek("X-15: status kapasitas saat ini semua OK",
    ps.get("status_kapasitas") == {g: "OK" for g in GUDANG} and layak(saat_ini),
    str(ps.get("status_kapasitas")))
lebih_murah = [w for w in wilayah if min(tarif[w], key=tarif[w].get) != saat_ini[w]]
cek("X-15: minimal 3 wilayah lebih murah dari gudang lain",
    len(lebih_murah) >= 3, f"hanya {len(lebih_murah)}: {lebih_murah}")

# ---- Usulan referensi: pencarian menyeluruh 3^8 ----
terbaik = None
for combo in itertools.product(GUDANG, repeat=len(wilayah)):
    p = dict(zip(wilayah, combo))
    if not layak(p):
        continue
    b = total(p)
    if terbaik is None or b < terbaik[0]:
        terbaik = (b, p)
biaya_opt, usulan = terbaik
ur = meta.get("usulan_referensi", {})
bad = []
for e in ur.get("per_wilayah", []):
    if e.get("gudang") != usulan[e["wilayah"]] or e.get("biaya") != biaya(e["wilayah"], usulan[e["wilayah"]]):
        bad.append((e, usulan[e["wilayah"]]))
cek("X-15: meta usulan referensi per wilayah = optimum pencarian menyeluruh", not bad, str(bad[:4]))
cek("X-15: meta total biaya usulan = optimum 59.400.000",
    ur.get("total_biaya") == biaya_opt == 59_400_000,
    f"meta={ur.get('total_biaya')} hitung={biaya_opt}")
hemat = total(saat_ini) - biaya_opt
cek("X-15: meta penghematan = 9.350.000", ur.get("penghematan") == hemat == 9_350_000,
    f"meta={ur.get('penghematan')} hitung={hemat}")
cek("X-15: penghematan >= 10% (13,6%)",
    Fraction(hemat, total(saat_ini)) >= Fraction(1, 10)
    and Fraction(str(ur.get("penghematan_persen"))) == Fraction(17, 125),
    f"meta={ur.get('penghematan_persen')} hitung={Fraction(hemat, total(saat_ini))}")
vg_opt = vol_gudang(usulan)
cek("X-15: meta volume per gudang usulan = hitungan",
    ur.get("volume_per_gudang") == vg_opt, f"meta={ur.get('volume_per_gudang')} hitung={vg_opt}")
cek("X-15: status kapasitas usulan semua OK",
    ur.get("status_kapasitas") == {g: "OK" for g in GUDANG} and layak(usulan),
    str(ur.get("status_kapasitas")))

# ---- Sel jawaban kuning kosong ----
ws_o = wb["Optimasi"]
jawab_o = [(r, 5) for r in range(7, 31)]
jawab_o += [(r, 3) for r in range(34, 42)] + [(42, 3)]
jawab_o += [(r, 2) for r in range(45, 48)] + [(r, 4) for r in range(45, 48)]
jawab_o += [(r, c) for r in range(51, 59) for c in (2, 3, 4, 5, 6)] + [(59, 6)]
jawab_o += [(r, 2) for r in range(62, 65)] + [(r, 4) for r in range(62, 65)]
jawab_o += [(r, 3) for r in range(67, 71)]
cek("X-15: 90 sel jawaban kuning kosong (24+15+47+4)",
    len(jawab_o) == 90 and all(ws_o.cell(r, c).value is None and is_yellow(ws_o.cell(r, c)) for r, c in jawab_o),
    f"n={len(jawab_o)}")
cek("X-15: Blok 1 meniru data (wilayah, gudang, tarif, volume)",
    all(ws_o.cell(r, 1).value == wilayah[(r - 7) // 3]
        and ws_o.cell(r, 2).value == GUDANG[(r - 7) % 3]
        and ws_o.cell(r, 3).value == tarif[wilayah[(r - 7) // 3]][GUDANG[(r - 7) % 3]]
        and ws_o.cell(r, 4).value == vol[wilayah[(r - 7) // 3]] for r in range(7, 31)),
    "ada data Blok 1 yang tidak sama dengan Data sheet")
cek("X-15: Blok 2 meniru penugasan saat ini + volume",
    all(ws_o.cell(r, 1).value == wilayah[r - 34] and ws_o.cell(r, 2).value == saat_ini[wilayah[r - 34]]
        and ws_o.cell(r, 4).value == vol[wilayah[r - 34]] for r in range(34, 42)),
    "ada data Blok 2 yang tidak sama dengan Data sheet")
cek("X-15: Blok 3 meniru wilayah + volume",
    all(ws_o.cell(r, 1).value == wilayah[r - 51] and ws_o.cell(r, 7).value == vol[wilayah[r - 51]]
        for r in range(51, 59)),
    "ada data Blok 3 yang tidak sama dengan Data sheet")
cek("X-15: kapasitas TERISI di kedua blok volume",
    all(ws_o.cell(r, 3).value == kap[GUDANG[r - 45]] for r in range(45, 48))
    and all(ws_o.cell(r, 3).value == kap[GUDANG[r - 62]] for r in range(62, 65)),
    "ada kapasitas yang salah")
cek("X-15: keterangan Blok 4 terisi",
    all(ws_o.cell(r, 4).value is not None for r in range(67, 71)),
    "ada keterangan Blok 4 yang kosong")
stray = []
pemisah_data = {14, 25, 31}
pemisah_op = {4, 31, 48, 65}
# Area kosong di luar tabel yang lebih sempit (disengaja, pola blok Rekap X-07/X-11):
# Data: kolom C:D baris 15-41 (Tabel 2/3/4 hanya memakai A:B).
# Optimasi: Blok 1 hanya memakai A:E (F:G baris 5-30 kosong);
# Blok 2 + sub-blok volume hanya memakai A:D (E:G baris 32-47 dan 60-64 kosong).
luar = {("Data Distribusi", r, c) for r in range(15, 42) for c in (3, 4)}
luar |= {("Optimasi", r, c) for r in range(5, 31) for c in (6, 7)}
luar |= {("Optimasi", r, c) for r in range(32, 48) for c in (5, 6, 7)}
luar |= {("Optimasi", r, c) for r in range(60, 65) for c in (5, 6, 7)}
for ws, jawab in ((ws_d, []), (ws_o, jawab_o)):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if ws is ws_d and c.row in pemisah_data:
                continue
            if ws is ws_o and c.row in pemisah_op:
                continue
            if (ws.title, c.row, c.column) in luar:
                continue
            if c.value is None and (c.row, c.column) not in jawab:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("X-15: tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-15: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
