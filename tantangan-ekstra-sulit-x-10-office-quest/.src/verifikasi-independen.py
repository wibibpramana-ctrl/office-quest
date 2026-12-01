#!/usr/bin/env python3
"""Verifikasi independen X-10 (TIDAK mengimpor generate.py).

Membaca .xlsx dari disk, menghitung ulang jawaban dengan Fraction dari data
mentah di sheet "Laporan & Proyeksi", membandingkan dengan meta.json.
Contoh rumus di Instruksi diperiksa dengan parser kedalaman kurung
(pelajaran X-07: koma desimal "1,5" di dalam rumus membuat ROUND punya
3 argumen; regex koma naif salah menuduh "F5,500000").
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-10-office-quest.xlsx")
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
    # Persen di .xlsx tersimpan sebagai float (0.12, 0.06) — Fraction(float)
    # TIDAK sama dengan pecahan desimalnya (pelajaran U-18/X-04).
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
        batas = {"ROUND": 2, "IF": 3, "COUNTIF": 2, "SUMIF": 2}
        if fn in batas and nargs != batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {batas[fn]}): ...{teks[max(0, m.start() - 10):k + 5]}...")
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-10 ==")
cek("3 sheet nama benar", wb.sheetnames == ["Instruksi", "Laporan & Proyeksi", "Restrukturisasi"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul", ws_i["A1"].value == "X-10 — Restrukturisasi Utang yang Melanggar Kovenan", str(ws_i["A1"].value))
cek("subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT", str(ws_i["A2"].value))
cek("info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-10", "Ekstra Sulit", "Pak Bima", "Studi Kasus — Restrukturisasi Keuangan",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)",
     "Skor ≥ 85",
     "Jadwal angsurannya harus benar secara bunga menurun, bukan dibagi rata."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode/tingkat/hadiah/skor", meta.get("kode_tantangan") == "X-10" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 85,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("meta sheets/slug", meta.get("sheets") == ["Instruksi", "Laporan & Proyeksi", "Restrukturisasi"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-10-office-quest", str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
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
cek("contoh rumus argumen fungsinya benar (IF 3, COUNTIF 2)", not bad_a, str(bad_a[:3]))

# ---- Data mentah (dibaca dari file) ----
ws_l = wb["Laporan & Proyeksi"]
utang = ws_l["D6"].value
ebitda = ws_l["D7"].value
batas = F(ws_l["D8"].value)
bunga_skrg = F(ws_l["D9"].value)
sisa_tenor = ws_l["D10"].value
ako = [ws_l.cell(r, 4).value for r in range(12, 17)]
tenor_a, bunga_a = ws_l["D19"].value, F(ws_l["D20"].value)
tenor_b, bunga_b = ws_l["D21"].value, F(ws_l["D22"].value)
cek("data: utang 6.000jt, EBITDA 1.000jt, batas 4,0x, bunga 12%, sisa tenor 3",
    utang == 6_000_000_000 and ebitda == 1_000_000_000 and batas == 4
    and bunga_skrg == Fraction(12, 100) and sisa_tenor == 3,
    f"{utang} {ebitda} {batas} {bunga_skrg} {sisa_tenor}")
cek("data: AKO Tahun 1-5 = 2.000/2.100/2.200/2.300/2.400 jt",
    ako == [2_000_000_000, 2_100_000_000, 2_200_000_000, 2_300_000_000, 2_400_000_000], str(ako))
cek("data: Skenario A tenor 8 bunga 12%; Skenario B tenor 3 bunga 6%",
    tenor_a == 8 and bunga_a == Fraction(12, 100) and tenor_b == 3 and bunga_b == Fraction(6, 100),
    f"{tenor_a} {bunga_a} {tenor_b} {bunga_b}")

# ---- Hitung ulang independen ----
rasio = Fraction(utang, ebitda)
status = "Melanggar" if rasio > batas else "Aman"
kov = meta.get("kovenan_harapan", {})
cek("kovenan: rasio = 6,0", F(kov.get("rasio")) == rasio, f"meta={kov.get('rasio')} hitung={rasio}")
cek("kovenan: status Melanggar", kov.get("status") == status == "Melanggar", str(kov.get("status")))
cek("kovenan: rasio > batas", rasio > batas, f"{rasio} vs {batas}")
cek("kovenan: total_utang/ebitda/batas = data",
    kov.get("total_utang") == utang and kov.get("ebitda") == ebitda and F(kov.get("batas")) == batas, str(kov))

hitung = {}
for key, tenor, bunga in (("a", tenor_a, bunga_a), ("b", tenor_b, bunga_b)):
    pokok = Fraction(utang, tenor)
    saldo = utang
    rows = []
    for t in range(1, tenor + 1):
        b = saldo * bunga
        total = b + pokok
        akhir = saldo - pokok
        ak = ako[t - 1] if t <= len(ako) else None
        mampu = "Tidak diuji" if ak is None else ("Ya" if total <= ak else "Tidak")
        rows.append({"tahun": t, "saldo_awal": int(saldo), "bunga": int(b),
                     "cicilan_pokok": int(pokok), "total_angsuran": int(total),
                     "saldo_akhir": int(akhir), "arus_kas_operasi": ak, "mampu": mampu})
        saldo = akhir
    diuji = [r for r in rows if r["mampu"] != "Tidak diuji"]
    hitung[key] = {"tahun": rows, "total_bunga": sum(r["bunga"] for r in rows),
                   "lolos": "Ya" if all(r["mampu"] == "Ya" for r in diuji) else "Tidak",
                   "cicilan_pokok": int(pokok)}

sh = meta.get("skenario_harapan", {})
for key in ("a", "b"):
    ms = sh.get(key, {})
    bad = []
    for i, th in enumerate(hitung[key]["tahun"]):
        mt = ms.get("tahun", [])[i] if i < len(ms.get("tahun", [])) else {}
        for k in ["tahun", "saldo_awal", "bunga", "cicilan_pokok", "total_angsuran",
                  "saldo_akhir", "arus_kas_operasi", "mampu"]:
            if mt.get(k) != th[k]:
                bad.append((th["tahun"], k, mt.get(k), th[k]))
    cek(f"meta skenario {key.upper()} = hitungan independen ({len(hitung[key]['tahun'])} tahun x 8 kolom)",
        not bad, str(bad[:5]))
    cek(f"meta total_bunga {key.upper()} = hitungan",
        ms.get("total_bunga") == hitung[key]["total_bunga"],
        f"meta={ms.get('total_bunga')} hitung={hitung[key]['total_bunga']}")
    cek(f"meta lolos {key.upper()} = hitungan",
        ms.get("lolos") == hitung[key]["lolos"], f"meta={ms.get('lolos')} hitung={hitung[key]['lolos']}")
    cek(f"meta tenor/bunga/cicilan {key.upper()} = data",
        ms.get("tenor") == (tenor_a if key == "a" else tenor_b)
        and ms.get("bunga_persen") == (12 if key == "a" else 6)
        and ms.get("cicilan_pokok") == hitung[key]["cicilan_pokok"], str(ms.get("tenor")))

cek("A lolos semua tahun yang diuji", hitung["a"]["lolos"] == "Ya", str(hitung["a"]["lolos"]))
cek("B gagal Tahun 1", hitung["b"]["tahun"][0]["mampu"] == "Tidak", str(hitung["b"]["tahun"][0]["mampu"]))
cek("Bunga menurun tiap tahun di kedua skenario",
    all(all(hitung[k]["tahun"][i]["bunga"] > hitung[k]["tahun"][i + 1]["bunga"]
            for i in range(len(hitung[k]["tahun"]) - 1)) for k in ("a", "b")),
    "ada bunga tidak menurun")
cek("Saldo Akhir tahun terakhir = 0 di kedua skenario",
    hitung["a"]["tahun"][-1]["saldo_akhir"] == 0 and hitung["b"]["tahun"][-1]["saldo_akhir"] == 0,
    f"{hitung['a']['tahun'][-1]['saldo_akhir']} {hitung['b']['tahun'][-1]['saldo_akhir']}")
cek("Total Bunga A > Total Bunga B",
    hitung["a"]["total_bunga"] > hitung["b"]["total_bunga"],
    f"{hitung['a']['total_bunga']} vs {hitung['b']['total_bunga']}")
cek("Semua nilai uang kelipatan 1.000.000",
    all(v % 1_000_000 == 0 for h in hitung.values() for r in h["tahun"]
        for v in (r["saldo_awal"], r["bunga"], r["cicilan_pokok"], r["total_angsuran"], r["saldo_akhir"])),
    "ada nilai bukan kelipatan 1jt")
cek("meta keputusan A (satu-satunya yang lolos)", meta.get("keputusan") == "A", str(meta.get("keputusan")))
alasan = meta.get("alasan_harapan", "")
cek("alasan menyebut fakta kunci",
    all(f in alasan for f in ["1.470.000.000", "2.000.000.000", "2.360.000.000",
                              "3.240.000.000", "720.000.000"]),
    alasan[:120])

# ---- Sel jawaban kuning kosong ----
ws_r = wb["Restrukturisasi"]
jawab = [(7, 3), (9, 3)]
jawab += [(r, c) for r in range(13, 21) for c in (3, 4, 5, 6, 8)] + [(r, 2) for r in range(14, 21)]
jawab += [(r, c) for r in range(24, 27) for c in (3, 4, 5, 6, 8)] + [(25, 2), (26, 2)]
jawab += [(r, 3) for r in range(29, 35)]
cek("72 sel jawaban kuning kosong",
    len(jawab) == 72 and all(ws_r.cell(r, c).value is None and is_yellow(ws_r.cell(r, c)) for r, c in jawab),
    f"n={len(jawab)}")
cek("Saldo Awal Tahun 1 terisi di kedua skenario (bukan jawaban)",
    ws_r["B13"].value == 6_000_000_000 and ws_r["B24"].value == 6_000_000_000
    and not is_yellow(ws_r["B13"]) and not is_yellow(ws_r["B24"]),
    f"B13={ws_r['B13'].value} B24={ws_r['B24'].value}")
cek("Kovenan C5/C6/C8 terisi bukan kuning",
    ws_r["C5"].value == 6_000_000_000 and ws_r["C6"].value == 1_000_000_000
    and F(ws_r["C8"].value) == 4
    and not any(is_yellow(ws_r[c]) for c in ("C5", "C6", "C8")),
    "ada sel kovenan yang salah")
cek("AKO Tahun 1-5 terisi di Skenario A (G13:G17)",
    [ws_r.cell(r, 7).value for r in range(13, 18)] == ako, str([ws_r.cell(r, 7).value for r in range(13, 18)]))
cek("AKO Tahun 6-8 berisi '—' (bukan kuning, bukan kosong)",
    all(ws_r.cell(r, 7).value == "—" and not is_yellow(ws_r.cell(r, 7)) for r in range(18, 21)),
    str([ws_r.cell(r, 7).value for r in range(18, 21)]))
cek("AKO Tahun 1-3 terisi di Skenario B (G24:G26)",
    [ws_r.cell(r, 7).value for r in range(24, 27)] == ako[:3], str([ws_r.cell(r, 7).value for r in range(24, 27)]))
stray = []
for ws, jwb, pemisah in ((ws_l, [], set()), (ws_r, jawab, {10, 21, 27})):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pemisah:
                continue
            if c.value is None and (c.row, c.column) not in jwb:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL: {ok} lulus, {fail} gagal")
print(f"Rasio = {float(rasio):.1f}x ({status}); A: angsuran Thn1 = {hitung['a']['tahun'][0]['total_angsuran']:,}, "
      f"total bunga = {hitung['a']['total_bunga']:,}, lolos = {hitung['a']['lolos']}; "
      f"B: angsuran Thn1 = {hitung['b']['tahun'][0]['total_angsuran']:,}, "
      f"total bunga = {hitung['b']['total_bunga']:,}, lolos = {hitung['b']['lolos']}")
sys.exit(1 if fail else 0)
