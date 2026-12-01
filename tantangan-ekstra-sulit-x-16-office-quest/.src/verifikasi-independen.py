#!/usr/bin/env python3
"""Verifikasi independen X-16 (Batch 4, Ekstra Sulit) — BUKAN salinan generate.py.

Membaca .xlsx dari disk, menghitung ulang jawaban dengan Fraction dari data
mentah di sheet Kartu Biaya Job, membandingkan dengan meta.json.
Catatan: SUMIF di Excel sah dengan 2 ATAU 3 argumen; contoh di Instruksi
memakai 3 argumen (kriteria dan jumlah beda kolom) — parser di sini
menerima keduanya. Periksa jumlah argumen dengan parser kedalaman kurung.
"""
import json
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = "/home/hatch/workspace/goals/office-quest/files/tantangan-ekstra-sulit-x-16-office-quest"
XLSX = BASE + "/tantangan-ekstra-sulit-x-16-office-quest.xlsx"
META = BASE + "/meta.json"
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

    SUMIF sah 2 atau 3 argumen; COUNTIF 2; ROUND 2; IF 3.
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
        batas = {"ROUND": {2}, "IF": {3}, "COUNTIF": {2}, "SUMIF": {2, 3}, "SUM": {1}}
        if fn in batas and nargs not in batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {sorted(batas[fn])}): ...{teks[max(0, m.start()-10):k+5]}...")
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-16 ==")
cek("X-16: 3 sheet nama benar", wb.sheetnames == ["Instruksi", "Kartu Biaya Job", "Audit WIP"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("X-16: judul", ws_i["A1"].value == "X-16 — Audit Persediaan WIP dan Harga Pokok Manufaktur", str(ws_i["A1"].value))
cek("X-16: subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT", str(ws_i["A2"].value))
cek("X-16: info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-16", "Ekstra Sulit", "Miko", "Studi Kasus — Akuntansi Manufaktur",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)",
     "Skor ≥ 85",
     "Job yang belum selesai tidak boleh ikut menjadi HPP — kesalahan itulah yang ditanam di kasus ini."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("X-16: meta kode/tingkat/hadiah/skor", meta.get("kode_tantangan") == "X-16" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 85,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("X-16: meta sheets/slug", meta.get("sheets") == ["Instruksi", "Kartu Biaya Job", "Audit WIP"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-16-office-quest", str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("X-16: 0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

bad_q, bad_a = [], []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad_q.append(m.group(0)[:80])
            bad_a += cek_argumen_rumus(c.value)
cek("X-16: contoh rumus pakai petik lurus", not bad_q, str(bad_q[:3]))
cek("X-16: contoh rumus argumen fungsinya benar", not bad_a, str(bad_a[:3]))
teks_instruksi = "\n".join(str(ws_i.cell(r, 1).value or "") for r in range(1, ws_i.max_row + 1))
cek("X-16: contoh rumus kunci ada persis",
    all(f in teks_instruksi for f in ["='Kartu Biaya Job'!$B$5*D6", "=B6+C6+E6",
                                       '=SUMIF($G$6:$G$17,"Selesai — Terjual",$F$6:$F$17)',
                                       "=E25-E23", "=E21", "=E28-E27", "=E30-E29", "=E30-E31",
                                       "=SUM(F6:F17)"]),
    "ada contoh rumus yang hilang/berbeda")
cek("X-16: Instruksi TIDAK membocorkan kesalahan yang ditanam",
    "tertinggal" not in teks_instruksi.lower() and "Job 104" not in teks_instruksi
    and "Job 102" not in teks_instruksi,
    "Instruksi membocorkan job tertinggal")

# ---- Data mentah ----
ws_d = wb["Kartu Biaya Job"]
tarif = ws_d["B5"].value
cek("X-16: tarif overhead 20.000/jam", tarif == 20000, f"tarif={tarif}")
jobs = []
for r in range(9, 21):
    jobs.append({"job": ws_d.cell(r, 1).value, "bahan": ws_d.cell(r, 2).value,
                 "tk": ws_d.cell(r, 3).value, "jam": ws_d.cell(r, 4).value,
                 "status": ws_d.cell(r, 5).value})
cek("X-16: 12 job unik Job 101..112",
    len(jobs) == 12 and [j["job"] for j in jobs] == [f"Job {n}" for n in range(101, 113)],
    str([j["job"] for j in jobs]))
cek("X-16: kelompok status 5 Terjual + 3 Belum Terjual + 4 Belum Selesai",
    sum(1 for j in jobs if j["status"] == "Selesai — Terjual") == 5
    and sum(1 for j in jobs if j["status"] == "Selesai — Belum Terjual") == 3
    and sum(1 for j in jobs if j["status"] == "Belum Selesai") == 4,
    str({s: sum(1 for j in jobs if j["status"] == s) for s in set(j["status"] for j in jobs)}))
cek("X-16: bahan/TK kelipatan 100rb, jam kelipatan 5",
    all(j["bahan"] % 100000 == 0 and j["tk"] % 100000 == 0 and j["jam"] % 5 == 0 for j in jobs),
    "ada nilai di luar syarat")
laporan = {ws_d.cell(r, 1).value: ws_d.cell(r, 2).value for r in range(24, 27)}
cek("X-16: angka dilaporkan terisi", set(laporan) == {"WIP Dilaporkan (Rp)", "HPP Dilaporkan (Rp)", "Laba Dilaporkan (Rp)"},
    str(laporan))

# ---- Hitung ulang independen ----
jh = meta.get("job_harapan", {})
bad = []
for j in jobs:
    key = "job_" + j["job"].split()[1]
    e = jh.get(key, {})
    ov = Fraction(tarif) * j["jam"]
    tot = Fraction(j["bahan"]) + Fraction(j["tk"]) + ov
    if e.get("overhead") != ov or e.get("total_biaya") != tot \
            or e.get("bahan_langsung") != j["bahan"] or e.get("tenaga_kerja_langsung") != j["tk"] \
            or e.get("jam_tenaga_kerja") != j["jam"] or e.get("status") != j["status"]:
        bad.append((j["job"], e, ov, tot))
    if tot % 100000 != 0:
        bad.append((j["job"], "total bukan kelipatan 100rb", tot))
cek("X-16: meta 12 job = hitungan independen (overhead + total)", not bad, str(bad[:4]))

def total_status(status):
    return sum(Fraction(j["bahan"]) + Fraction(j["tk"]) + Fraction(tarif) * j["jam"]
               for j in jobs if j["status"] == status)

tot_terjual = total_status("Selesai — Terjual")
tot_belum = total_status("Selesai — Belum Terjual")
tot_wip = total_status("Belum Selesai")
tot_semua = tot_terjual + tot_belum + tot_wip
rek = meta.get("rekap_harapan", {})
cek("X-16: meta total 3 kelompok = hitungan",
    rek.get("total_terjual") == tot_terjual and rek.get("total_belum_terjual") == tot_belum
    and rek.get("total_wip_benar") == tot_wip and rek.get("total_semua_job") == tot_semua,
    f"meta={rek.get('total_terjual')}/{rek.get('total_belum_terjual')}/{rek.get('total_wip_benar')} hitung={tot_terjual}/{tot_belum}/{tot_wip}")
cek("X-16: ketiga total kelompok berbeda", len({tot_terjual, tot_belum, tot_wip}) == 3,
    f"{tot_terjual}/{tot_belum}/{tot_wip}")
cek("X-16: meta wip/hpp/laba dilaporkan = angka di sheet Data",
    rek.get("wip_dilaporkan") == laporan["WIP Dilaporkan (Rp)"]
    and rek.get("hpp_dilaporkan") == laporan["HPP Dilaporkan (Rp)"]
    and rek.get("laba_dilaporkan") == laporan["Laba Dilaporkan (Rp)"] == 500000000,
    str({k: rek.get(k) for k in ("wip_dilaporkan", "hpp_dilaporkan", "laba_dilaporkan")}))
cek("X-16: meta selisih WIP/HPP = hitungan, keduanya > 0",
    rek.get("selisih_wip") == rek["wip_dilaporkan"] - tot_wip and rek["selisih_wip"] > 0
    and rek.get("selisih_hpp") == tot_terjual - rek["hpp_dilaporkan"] and rek["selisih_hpp"] > 0,
    f"selisih_wip={rek.get('selisih_wip')} selisih_hpp={rek.get('selisih_hpp')}")
cek("X-16: meta hpp_benar = total Terjual", rek.get("hpp_benar") == tot_terjual, str(rek.get("hpp_benar")))
cek("X-16: meta laba benar = laba dilaporkan - selisih HPP, > 0",
    rek.get("laba_benar") == rek["laba_dilaporkan"] - rek["selisih_hpp"] and rek["laba_benar"] > 0,
    str(rek.get("laba_benar")))
cek("X-16: meta penurunan laba = selisih HPP",
    rek.get("penurunan_laba") == rek["laba_dilaporkan"] - rek["laba_benar"] == rek["selisih_hpp"],
    str(rek.get("penurunan_laba")))

# ---- BUKTI klasifikasi salah ----
terjual = sorted([j for j in jobs if j["status"] == "Selesai — Terjual"],
                 key=lambda j: Fraction(j["bahan"]) + Fraction(j["tk"]) + Fraction(tarif) * j["jam"], reverse=True)
dua_terbesar = [j["job"] for j in terjual[:2]]
cek("X-16: job_tertinggal di meta = dua job Terjual terbesar",
    meta.get("job_tertinggal") == dua_terbesar, f"meta={meta.get('job_tertinggal')} hitung={dua_terbesar}")
biaya_tertinggal = sum(Fraction(j["bahan"]) + Fraction(j["tk"]) + Fraction(tarif) * j["jam"]
                       for j in terjual[:2])
cek("X-16: BUKTI WIP Dilaporkan = WIP Benar + Belum Terjual + 2 Terjual tertinggal",
    rek["wip_dilaporkan"] == tot_wip + tot_belum + biaya_tertinggal,
    f"{rek['wip_dilaporkan']} vs {tot_wip + tot_belum + biaya_tertinggal}")
cek("X-16: BUKTI HPP Dilaporkan = biaya 3 Terjual lainnya",
    rek["hpp_dilaporkan"] == tot_terjual - biaya_tertinggal,
    f"{rek['hpp_dilaporkan']} vs {tot_terjual - biaya_tertinggal}")

# ---- Sel jawaban kuning kosong ----
ws_a = wb["Audit WIP"]
cek("X-16: Blok 1 meniru data (job, bahan, TK, jam, status)",
    all(ws_a.cell(r, 1).value == jobs[r - 6]["job"] and ws_a.cell(r, 2).value == jobs[r - 6]["bahan"]
        and ws_a.cell(r, 3).value == jobs[r - 6]["tk"] and ws_a.cell(r, 4).value == jobs[r - 6]["jam"]
        and ws_a.cell(r, 7).value == jobs[r - 6]["status"] for r in range(6, 18)),
    "ada data Blok 1 yang tidak sama dengan Kartu Biaya Job")
jawab_a = [(r, c) for r in range(6, 18) for c in (5, 6)]
jawab_a += [(r, 5) for r in (21, 22, 23, 24, 26, 28, 29, 31, 32)]
cek("X-16: 33 sel jawaban kuning kosong (24 biaya job + 9 rekap)",
    len(jawab_a) == 33 and all(ws_a.cell(r, c).value is None and is_yellow(ws_a.cell(r, c)) for r, c in jawab_a),
    f"n={len(jawab_a)}")
cek("X-16: 3 rekap TERISI bukan kuning (WIP/HPP/Laba Dilaporkan)",
    all(ws_a.cell(r, 5).value == laporan[n] and not is_yellow(ws_a.cell(r, 5))
        for r, n in ((25, "WIP Dilaporkan (Rp)"), (27, "HPP Dilaporkan (Rp)"), (30, "Laba Dilaporkan (Rp)"))),
    "ada sel terisi yang kuning/kosong")
cek("X-16: label Blok 2 (A:D) terisi dan bukan kuning",
    all(ws_a.cell(r, 1).value is not None and not is_yellow(ws_a.cell(r, 1)) for r in range(21, 33)),
    "ada label Blok 2 kosong")
stray = []
pemisah = {"Kartu Biaya Job": {6, 21}, "Audit WIP": {18}}
for ws, jawab in ((ws_d, []), (ws_a, jawab_a)):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pemisah[ws.title]:
                continue
            if c.value is None and (c.row, c.column) not in jawab:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("X-16: tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-16: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
