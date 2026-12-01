#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Ekstra Sulit X-18 Office Quest.

Membaca .xlsx dari disk, menghitung ulang jawaban harapan dengan Fraction
dari data mentah di sheet Data Cabang, membandingkan dengan meta.json.
BUKAN salinan generator.
- SUMIF sah 2 ATAU 3 argumen (di sini bentuk 3-argumen, karena kolom
  kriteria (Rekomendasi, C) berbeda dari kolom yang dijumlah (Laba, B)
  — pelajaran X-16); RANK sah 2 atau 3 argumen.
- Contoh rumus diperiksa dengan parser kedalaman kurung (pelajaran X-07),
  bukan regex koma naif.
"""
import json
import re
import sys
from fractions import Fraction
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = "/home/hatch/workspace/goals/office-quest/files/tantangan-ekstra-sulit-x-18-office-quest"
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
        batas = {"ROUND": {2}, "IF": {3}, "COUNTIF": {2}, "SUMIF": {2, 3}, "RANK": {2, 3}}
        if fn in batas and nargs not in batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {sorted(batas[fn])}): ...{teks[max(0, m.start()-10):k+5]}...")
    return salah


wb = load_workbook(f"{BASE}/tantangan-ekstra-sulit-x-18-office-quest.xlsx")
meta = json.load(open(f"{BASE}/meta.json"))

print("== X-18 ==")
cek("X-18: 3 sheet nama benar", wb.sheetnames == ["Instruksi", "Data Cabang", "Analisis Turnaround"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("X-18: judul", ws_i["A1"].value == "X-18 — Turnaround Retail yang Rugi: Cabang Mana Ditutup?", str(ws_i["A1"].value))
cek("X-18: subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT", str(ws_i["A2"].value))
cek("X-18: info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-18", "Ekstra Sulit", "Pak Bima", "Studi Kasus — Restrukturisasi Bisnis",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian) + EKS-14 Lencana Krisis Teratasi",
     "Skor ≥ 80, termasuk rekomendasi yang konsisten dengan laba kontribusi hitungan sendiri",
     "Jebakan klasiknya nyata: cabang yang terlihat rugi setelah alokasi biaya pusat bisa jadi justru penopang laba."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("X-18: meta kode/tingkat/hadiah/skor/EKS-14", meta.get("kode_tantangan") == "X-18"
    and meta.get("tingkat") == "Ekstra Sulit" and meta.get("hadiah_koin") == 15000
    and meta.get("skor_minimum") == 80
    and meta.get("hadiah_item_eksklusif") == "EKS-14 Lencana Krisis Teratasi",
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum", "hadiah_item_eksklusif")}))
cek("X-18: meta sheets/slug", meta.get("sheets") == ["Instruksi", "Data Cabang", "Analisis Turnaround"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-18-office-quest", str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("X-18: 0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

bad_q, bad_a = [], []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad_q.append(m.group(0)[:80])
            bad_a += cek_argumen_rumus(c.value)
cek("X-18: contoh rumus pakai petik lurus", not bad_q, str(bad_q[:3]))
cek("X-18: contoh rumus argumen fungsinya benar (SUMIF/RANK 3 argumen sah)", not bad_a, str(bad_a[:3]))

teks_instruksi = "\n".join(str(ws_i.cell(r, 1).value or "") for r in range(1, ws_i.max_row + 1))
cek("X-18: contoh rumus kunci ada persis",
    all(f in teks_instruksi for f in ["=B7-C7-D7", "=E7-F7", "=RANK(E7,$E$7:$E$14,0)", "=E7",
                                       '=IF(B18<0,"Tutup","Pertahankan")', "=SUM(E7:E14)", "=E28-E29",
                                       '=SUMIF($C$18:$C$25,"Pertahankan",$B$18:$B$25)', "=E31-E29", "=E32-E30"]),
    "ada contoh rumus yang hilang/berbeda")

# ---- Data mentah ----
ws_d = wb["Data Cabang"]
cabang = []
for r in range(7, 15):
    cabang.append({"cabang": ws_d.cell(r, 1).value, "penjualan": ws_d.cell(r, 2).value,
                   "hpp": ws_d.cell(r, 3).value, "biaya_langsung": ws_d.cell(r, 4).value,
                   "alokasi": ws_d.cell(r, 5).value})
cek("X-18: 8 cabang unik", len(cabang) == 8 and len({c["cabang"] for c in cabang}) == 8,
    f"n={len(cabang)}")
total_pusat = ws_d["C17"].value
cek("X-18: total biaya pusat di Data = 560.000.000",
    total_pusat == 560_000_000, f"Data C17={total_pusat}")
cek("X-18: total alokasi 8 cabang = total biaya pusat",
    sum(c["alokasi"] for c in cabang) == total_pusat,
    f"alokasi={sum(c['alokasi'] for c in cabang)} pusat={total_pusat}")

# ---- Hitung ulang ----
ch = {e["cabang"]: e for e in meta.get("cabang_harapan", [])}
bad = []
kons = []
for c in cabang:
    e = ch.get(c["cabang"], {})
    kon = c["penjualan"] - c["hpp"] - c["biaya_langsung"]
    setlh = kon - c["alokasi"]
    kons.append(kon)
    if e.get("penjualan") != c["penjualan"] or e.get("hpp") != c["hpp"] \
            or e.get("biaya_langsung") != c["biaya_langsung"] or e.get("alokasi_biaya_pusat") != c["alokasi"] \
            or e.get("laba_kontribusi") != kon or e.get("laba_setelah_alokasi") != setlh:
        bad.append((c["cabang"], e, kon, setlh))
urut = sorted(cabang, key=lambda c: -(c["penjualan"] - c["hpp"] - c["biaya_langsung"]))
for i, c in enumerate(urut, 1):
    e = ch.get(c["cabang"], {})
    rek = "Tutup" if (c["penjualan"] - c["hpp"] - c["biaya_langsung"]) < 0 else "Pertahankan"
    if e.get("peringkat") != i or e.get("rekomendasi") != rek:
        bad.append((c["cabang"], "peringkat/rekomendasi", e.get("peringkat"), i, e.get("rekomendasi"), rek))
cek("X-18: meta 8 cabang = hitungan (kontribusi, setelah alokasi, peringkat, rekomendasi)", not bad,
    str(bad[:4]) + (f" ... total {len(bad)}" if len(bad) > 4 else ""))
cek("X-18: laba kontribusi semua berbeda, kelipatan 1.000.000",
    len(set(kons)) == 8 and all(k % 1_000_000 == 0 for k in kons), str(kons))
cek("X-18: tepat 2 cabang kontribusi negatif, 6 positif",
    sum(1 for k in kons if k < 0) == 2 and sum(1 for k in kons if k > 0) == 6, str(kons))
jebakan = [(c["cabang"], c["penjualan"] - c["hpp"] - c["biaya_langsung"],
            c["penjualan"] - c["hpp"] - c["biaya_langsung"] - c["alokasi"]) for c in cabang
           if (c["penjualan"] - c["hpp"] - c["biaya_langsung"]) > 0
           and (c["penjualan"] - c["hpp"] - c["biaya_langsung"] - c["alokasi"]) < 0]
cek("X-18: minimal 2 cabang jebakan (kontribusi positif, setelah alokasi negatif)",
    len(jebakan) >= 2, str(jebakan))
cek("X-18: cabang jebakan = Yogyakarta + Makassar",
    {j[0] for j in jebakan} == {"Yogyakarta", "Makassar"}, str(jebakan))

rek = meta.get("rekap_harapan", {})
tot_kon = sum(kons)
laba_ini = tot_kon - total_pusat
kept = sum(k for k in kons if k >= 0)
laba_sdh = kept - total_pusat
dampak = laba_sdh - laba_ini
cek("X-18: meta rekap = hitungan (total kontribusi, laba saat ini, dipertahankan, sesudah, dampak)",
    rek.get("total_laba_kontribusi") == tot_kon and rek.get("total_biaya_pusat") == total_pusat
    and rek.get("laba_saat_ini") == laba_ini and rek.get("total_kontribusi_dipertahankan") == kept
    and rek.get("laba_sesudah") == laba_sdh and rek.get("dampak") == dampak,
    f"meta={rek} hitung=({tot_kon}, {total_pusat}, {laba_ini}, {kept}, {laba_sdh}, {dampak})")
cek("X-18: laba saat ini negatif dan dampak > 0", laba_ini < 0 and dampak > 0,
    f"saat ini={laba_ini} dampak={dampak}")

# ---- Sel jawaban kuning kosong ----
ws_a = wb["Analisis Turnaround"]
jawab_a = [(r, c) for r in range(7, 15) for c in (5, 7, 8)]
jawab_a += [(r, c) for r in range(18, 26) for c in (2, 3)]
jawab_a += [(r, 5) for r in (28, 30, 31, 32, 33)]
cek("X-18: 45 sel jawaban kuning kosong (24+16+5)",
    len(jawab_a) == 45 and all(ws_a.cell(r, c).value is None and is_yellow(ws_a.cell(r, c)) for r, c in jawab_a),
    f"n={len(jawab_a)}")
cek("X-18: Total Biaya Pusat di Blok 3 TERISI bukan kuning (560.000.000)",
    ws_a["E29"].value == 560_000_000 and not is_yellow(ws_a["E29"]),
    f"E29={ws_a['E29'].value}")
cek("X-18: Blok 1 meniru data (cabang, penjualan, HPP, biaya langsung, alokasi)",
    all(ws_a.cell(r, 1).value == cabang[r - 7]["cabang"] and ws_a.cell(r, 2).value == cabang[r - 7]["penjualan"]
        and ws_a.cell(r, 3).value == cabang[r - 7]["hpp"] and ws_a.cell(r, 4).value == cabang[r - 7]["biaya_langsung"]
        and ws_a.cell(r, 6).value == cabang[r - 7]["alokasi"] for r in range(7, 15)),
    "ada data Blok 1 yang tidak sama dengan Data Cabang")
cek("X-18: Blok 2 cabang meniru Blok 1",
    all(ws_a.cell(r, 1).value == cabang[r - 18]["cabang"] for r in range(18, 26)),
    "ada nama cabang Blok 2 yang tidak sama")
stray = []
pemisah = {"Data Cabang": {4, 15}, "Analisis Turnaround": {4, 15, 26}}
luar = {("Data Cabang", 17, 5)}  # E17: ekor baris di luar blok Total Biaya Pusat (A:D)
luar |= {("Analisis Turnaround", r, c) for r in range(16, 26) for c in range(4, 9)}
luar |= {("Analisis Turnaround", r, c) for r in range(27, 34) for c in (7, 8)}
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
cek("X-18: tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-18: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
