#!/usr/bin/env python3
"""Verifikasi independen X-17 (BUKAN salinan generator).

Membaca .xlsx dari disk, menghitung ulang jawaban dengan Fraction dari data
mentah di sheet "Data Piutang dan Aset", membandingkan dengan meta.json.
Juga memeriksa: sel jawaban kuning kosong, tidak ada sel kosong liar,
contoh rumus di Instruksi (petik lurus + jumlah argumen fungsi benar,
parser kedalaman kurung — pelajaran X-07).
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-17-office-quest.xlsx")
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
    """Daftar fungsi yang jumlah argumennya salah (parser kedalaman kurung).
    MAX: 2 atau lebih; ROUND: 2; IF: 3; COUNTIF/SUMIF: 2 atau 3."""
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
            salah.append(f"ROUND {nargs} argumen: ...{teks[max(0, m.start() - 10):k + 5]}...")
        elif fn == "IF" and nargs != 3:
            salah.append(f"IF {nargs} argumen: ...{teks[max(0, m.start() - 10):k + 5]}...")
        elif fn in ("COUNTIF", "SUMIF") and nargs not in (2, 3):
            salah.append(f"{fn} {nargs} argumen: ...{teks[max(0, m.start() - 10):k + 5]}...")
        elif fn == "MAX" and nargs < 2:
            salah.append(f"MAX {nargs} argumen: ...{teks[max(0, m.start() - 10):k + 5]}...")
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-17 ==")
cek("X-17: 3 sheet nama benar",
    wb.sheetnames == ["Instruksi", "Data Piutang dan Aset", "Perhitungan Cadangan"],
    str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("X-17: judul", ws_i["A1"].value == "X-17 — Cadangan Kerugian Piutang dan Penurunan Nilai Aset",
    str(ws_i["A1"].value))
cek("X-17: subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("X-17: info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-17", "Ekstra Sulit", "Rina", "Studi Kasus — Penilaian / Cadangan",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)", "Skor ≥ 85",
     "Pelanggan pailit tidak boleh hanya dicadangkan dengan persen umum — harus khusus."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("X-17: meta kode/tingkat/hadiah/skor",
    meta.get("kode_tantangan") == "X-17" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 85,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("X-17: meta sheets/slug",
    meta.get("sheets") == ["Instruksi", "Data Piutang dan Aset", "Perhitungan Cadangan"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-17-office-quest",
    str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("X-17: 0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

bad_q, bad_a = [], []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad_q.append(m.group(0)[:80])
            bad_a += cek_argumen_rumus(c.value)
cek("X-17: contoh rumus pakai petik lurus", not bad_q, str(bad_q[:3]))
cek("X-17: contoh rumus argumen fungsinya benar", not bad_a, str(bad_a[:3]))

teks_instruksi = "\n".join(str(ws_i.cell(r, 1).value or "") for r in range(1, ws_i.max_row + 1))
cek("X-17: contoh rumus kunci ada persis",
    all(f in teks_instruksi for f in ["=B10-'Data Piutang dan Aset'!B15", "=B6", "=C6*D6",
                                       "='Data Piutang dan Aset'!B15*100%", "=SUM(E6:E10)+E11",
                                       "=E12-F15", "=MAX(C20,D20)", "=MAX(B20-E20,0)",
                                       "=SUM(F20:F21)", "=F16", "=F22", "=F25+F26"]),
    "ada contoh rumus yang hilang/berbeda")

# ---- Data mentah ----
ws_d = wb["Data Piutang dan Aset"]
aging = []
for r in range(7, 12):
    aging.append({"kelompok": ws_d.cell(r, 1).value, "saldo": ws_d.cell(r, 2).value,
                  "persen": Fraction(str(ws_d.cell(r, 3).value))})
cek("X-17: 5 kelompok aging, persen berjenjang naik",
    len(aging) == 5 and [a["persen"] for a in aging] == [Fraction(1, 100), Fraction(5, 100),
                                                         Fraction(10, 100), Fraction(25, 100),
                                                         Fraction(50, 100)],
    str([str(a["persen"]) for a in aging]))
cek("X-17: semua saldo kelipatan 1.000.000, total piutang 1.000.000.000",
    all(a["saldo"] % 1000000 == 0 for a in aging) and sum(a["saldo"] for a in aging) == 1000000000,
    str(sum(a["saldo"] for a in aging)))
cek("X-17: pelanggan pailit PT Sinar Abadi 24.000.000 di B15, cadangan khusus 100% di C15",
    ws_d["A15"].value == "PT Sinar Abadi" and ws_d["B15"].value == 24000000
    and ws_d["C15"].value == 1.0,
    f"{ws_d['A15'].value}/{ws_d['B15'].value}/{ws_d['C15'].value}")
cek("X-17: saldo pailit < saldo kelompok > 90 hari",
    24000000 < aging[-1]["saldo"], f"pailit=24000000 saldo>90={aging[-1]['saldo']}")
cek("X-17: catatan pailit termasuk di > 90 hari tertulis",
    "SUDAH termasuk" in str(ws_d["A16"].value) and "> 90 hari" in str(ws_d["A16"].value),
    str(ws_d["A16"].value)[:80])
cek("X-17: cadangan sudah ada 50.000.000 di C19",
    ws_d["C19"].value == 50000000, str(ws_d["C19"].value))
mesin = []
for r in (23, 24):
    mesin.append({"mesin": ws_d.cell(r, 1).value, "buku": ws_d.cell(r, 2).value,
                  "jual": ws_d.cell(r, 3).value, "pakai": ws_d.cell(r, 4).value})
cek("X-17: 2 mesin lengkap",
    [m["mesin"] for m in mesin] == ["Mesin Cetak A", "Mesin Potong B"],
    str([m["mesin"] for m in mesin]))

# ---- Hitung ulang (Fraction) ----
ah = {e["kelompok"]: e for e in meta.get("aging_harapan", [])}
bad = []
cad = []
for i, a in enumerate(aging):
    e = ah.get(a["kelompok"], {})
    s2 = a["saldo"] - 24000000 if i == 4 else a["saldo"]
    c = s2 * a["persen"]
    cad.append(int(c))
    if e.get("saldo") != a["saldo"] or abs(e.get("persen_cadangan", -1) - float(a["persen"])) > 1e-9 \
            or e.get("saldo_setelah_pailit") != s2 or e.get("cadangan") != int(c):
        bad.append((a["kelompok"], e, s2, int(c)))
    if c.denominator != 1:
        bad.append((a["kelompok"], "cadangan tidak bulat", c))
cek("X-17: meta aging 5 kelompok = hitungan (saldo setelah pailit, cadangan)", not bad,
    str(bad[:4]))
cek("X-17: cadangan tiap kelompok berbeda",
    len(set(cad)) == 5, str(cad))
cek("X-17: meta cadangan pailit = saldo pailit (100%)",
    meta.get("cadangan_pailit") == 24000000, str(meta.get("cadangan_pailit")))
total_dibutuhkan = sum(cad) + 24000000
cek("X-17: meta total cadangan dibutuhkan = hitungan",
    meta.get("total_cadangan_dibutuhkan") == total_dibutuhkan,
    f"meta={meta.get('total_cadangan_dibutuhkan')} hitung={total_dibutuhkan}")
cek("X-17: meta beban cadangan = total - sudah ada > 0",
    meta.get("beban_cadangan") == total_dibutuhkan - 50000000 and meta.get("beban_cadangan") > 0,
    str(meta.get("beban_cadangan")))
mh = {e["mesin"]: e for e in meta.get("mesin_harapan", [])}
bad = []
tot_rugi = 0
for m in mesin:
    e = mh.get(m["mesin"], {})
    terp = max(m["jual"], m["pakai"])
    rugi = max(m["buku"] - terp, 0)
    tot_rugi += rugi
    if e.get("nilai_terpulihkan") != terp or e.get("kerugian") != rugi \
            or e.get("nilai_buku") != m["buku"] or e.get("nilai_jual_bersih") != m["jual"] \
            or e.get("nilai_pakai") != m["pakai"]:
        bad.append((m["mesin"], e, terp, rugi))
cek("X-17: meta mesin 2 = hitungan (terpulihkan, kerugian)", not bad, str(bad[:4]))
cek("X-17: tepat 1 mesin rugi, 1 mesin 0; mesin rugi jual != pakai (MAX menguji)",
    mh["Mesin Cetak A"]["kerugian"] > 0 and mh["Mesin Potong B"]["kerugian"] == 0
    and mh["Mesin Cetak A"]["nilai_jual_bersih"] != mh["Mesin Cetak A"]["nilai_pakai"],
    str({k: mh[k]["kerugian"] for k in mh}))
cek("X-17: meta total kerugian = hitungan",
    meta.get("total_kerugian") == tot_rugi, f"meta={meta.get('total_kerugian')} hitung={tot_rugi}")
cek("X-17: meta total beban = beban cadangan + total kerugian",
    meta.get("total_beban") == (total_dibutuhkan - 50000000) + tot_rugi,
    f"meta={meta.get('total_beban')} hitung={(total_dibutuhkan - 50000000) + tot_rugi}")

# ---- Sel jawaban kuning kosong ----
ws_p = wb["Perhitungan Cadangan"]
jawab_p = [(r, 3) for r in range(6, 11)] + [(r, 5) for r in range(6, 11)]
jawab_p += [(11, 5), (12, 5), (16, 6)]
jawab_p += [(r, 5) for r in (20, 21)] + [(r, 6) for r in (20, 21)]
jawab_p += [(22, 6), (25, 6), (26, 6), (27, 6)]
cek("X-17: 21 sel jawaban kuning kosong (10+2+1+4+1+3)",
    len(jawab_p) == 21 and all(ws_p.cell(r, c).value is None and is_yellow(ws_p.cell(r, c)) for r, c in jawab_p),
    f"n={len(jawab_p)}")
cek("X-17: Blok 1 meniru data (kelompok, saldo, %)",
    all(ws_p.cell(r, 1).value == aging[r - 6]["kelompok"]
        and ws_p.cell(r, 2).value == aging[r - 6]["saldo"]
        and abs(ws_p.cell(r, 4).value - float(aging[r - 6]["persen"])) < 1e-9
        for r in range(6, 11)),
    "ada data Blok 1 yang tidak sama dengan Data sheet")
cek("X-17: Blok 3 meniru data mesin",
    all(ws_p.cell(r, 1).value == mesin[r - 20]["mesin"]
        and ws_p.cell(r, 2).value == mesin[r - 20]["buku"]
        and ws_p.cell(r, 3).value == mesin[r - 20]["jual"]
        and ws_p.cell(r, 4).value == mesin[r - 20]["pakai"] for r in (20, 21)),
    "ada data Blok 3 yang tidak sama dengan Data sheet")
cek("X-17: Cadangan Sudah Ada TERISI di F15 (bukan kuning)",
    ws_p["F15"].value == 50000000 and not is_yellow(ws_p["F15"]),
    f"{ws_p['F15'].value}")
stray = []
pemisah = {"Data Piutang dan Aset": {4, 12, 17, 20}, "Perhitungan Cadangan": {13, 17, 23}}
for ws, jawab in ((ws_d, []), (ws_p, jawab_p)):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pemisah[ws.title]:
                continue
            if c.value is None and (c.row, c.column) not in jawab:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("X-17: tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-17: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
