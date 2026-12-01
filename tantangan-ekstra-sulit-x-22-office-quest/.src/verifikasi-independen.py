#!/usr/bin/env python3
"""Verifikasi independen X-22 — dibaca dari .xlsx, dihitung ulang dengan
Fraction dari data mentah sheet Data Usaha, dibandingkan dengan meta.json.
BUKAN salinan generator: pajak progresif dihitung lapis demi lapis di sini
dengan daftar lapis sendiri, dan contoh rumus Instruksi diperiksa dengan
parser kedalaman kurung.
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-22-office-quest.xlsx")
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
        batas = {"ROUND": {2}, "IF": {3}, "COUNTIF": {2, 3}, "SUMIF": {2, 3},
                 "MIN": {1, 2, 3, 4, 5}, "MAX": {1, 2, 3, 4, 5}}
        if fn in batas and nargs not in batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen: ...{teks[max(0, m.start()-10):k+5]}...")
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-22 ==")
cek("3 sheet nama benar", wb.sheetnames == ["Instruksi", "Data Usaha", "Perbandingan Bentuk Usaha"],
    str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul", ws_i["A1"].value == "X-22 — Perencanaan Bentuk Usaha: PT, CV, atau Perorangan?",
    str(ws_i["A1"].value))
cek("subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-22", "Ekstra Sulit", "Bu Olla", "Studi Kasus — Perencanaan Pajak & Bisnis",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)",
     "Skor ≥ 80, termasuk rekomendasi yang sesuai hitungan sendiri",
     "Jawabannya sengaja tidak sama untuk semua tingkat laba — di situlah nilai kasusnya."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode/tingkat/hadiah/skor", meta.get("kode_tantangan") == "X-22"
    and meta.get("tingkat") == "Ekstra Sulit" and meta.get("hadiah_koin") == 15000
    and meta.get("skor_minimum") == 80,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("meta sheets/slug", meta.get("sheets") == ["Instruksi", "Data Usaha", "Perbandingan Bentuk Usaha"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-22-office-quest", str(meta.get("sheets")))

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
cek("contoh rumus argumen fungsinya benar", not bad_a, str(bad_a[:3]))

teks_instruksi = "\n".join(str(ws_i.cell(r, 1).value or "") for r in range(1, ws_i.max_row + 1))
cek("contoh rumus kunci ada persis",
    all(f in teks_instruksi for f in [
        "=5%*60000000+15%*190000000+25%*250000000+30%*(C6-54000000-500000000)",
        "=22%*C9", "=0.5%*D6", "=MIN(E6,F6)", "=E7", "=H6+I6",
        "=MIN(J6,J9,J12)", "=MAX(J6,J9,J12)-MIN(J6,J9,J12)"]),
    "ada contoh rumus yang hilang/berbeda")
bad_koma = []
for m in re.finditer(r"=-?[A-Za-z0-9('][^\s]*", teks_instruksi):
    if re.search(r"\d,\d", m.group(0)):
        bad_koma.append(m.group(0)[:80])
cek("contoh rumus tanpa koma desimal (0,5% / 0,005) — hanya di dalam rumus",
    not bad_koma, str(bad_koma[:3]))
cek("Instruksi menyebut catatan 2028 (masa berlaku Perorangan habis, omzet sudah > 4,8 M)",
    "2028" in teks_instruksi and "4.800.000.000" in teks_instruksi,
    "catatan 2028 tidak ada di Instruksi")

# ---- Data mentah dari sheet Data Usaha ----
ws_d = wb["Data Usaha"]
tahun_data = {}
for r in range(7, 10):
    tahun_data[ws_d.cell(r, 1).value] = {"laba": ws_d.cell(r, 2).value, "omzet": ws_d.cell(r, 3).value}
cek("laba/omzet 3 tahun sesuai desain",
    tahun_data == {2026: {"laba": 800_000_000, "omzet": 4_000_000_000},
                   2027: {"laba": 1_200_000_000, "omzet": 5_000_000_000},
                   2028: {"laba": 1_800_000_000, "omzet": 6_000_000_000}},
    str(tahun_data))
teks_data = "\n".join(str(ws_d.cell(r, 1).value or "") for r in range(1, ws_d.max_row + 1))
cek("aturan pajak lengkap tertulis (PTKP, lapis, flat 22%, UMKM 0,5%, batas 4,8 M, batas waktu)",
    all(s in teks_data for s in ["PTKP Rp54.000.000", "5% s.d. Rp60.000.000",
                                  "22% flat", "0,5% × Omzet", "Rp4.800.000.000",
                                  "s.d. 2027", "2026–2029", "2026–2028"]),
    "ada aturan yang tidak tertulis di Data sheet")
kepatuhan = {ws_d.cell(r, 1).value: ws_d.cell(r, 2).value for r in range(21, 24)}
cek("biaya kepatuhan Perorangan 2jt / CV 8jt / PT 15jt",
    kepatuhan == {"Perorangan": 2_000_000, "CV": 8_000_000, "PT": 15_000_000}, str(kepatuhan))

# ---- Hitung ulang independen (daftar lapis ditulis ulang di sini) ----
def progresif(laba):
    pkp = laba - 54_000_000
    lapis = [(60_000_000, Fraction(5, 100)), (250_000_000, Fraction(15, 100)),
             (500_000_000, Fraction(25, 100)), (5_000_000_000, Fraction(30, 100)),
             (None, Fraction(35, 100))]
    total = Fraction(0)
    bawah = 0
    for batas, tarif in lapis:
        kena = pkp - bawah if batas is None else min(pkp, batas) - bawah
        if kena > 0:
            total += kena * tarif
        if batas is not None:
            bawah = batas
        if pkp <= bawah:
            break
    return total


def tersedia(bentuk, tahun, omzet):
    if omzet > 4_800_000_000:
        return False
    if bentuk == "Perorangan":
        return tahun <= 2027
    if bentuk == "CV":
        return 2026 <= tahun <= 2029
    return 2026 <= tahun <= 2028


bh = {(e["bentuk"], e["tahun"]): e for e in meta.get("bentuk_harapan", [])}
bad = []
tot = {}
for bentuk in ("Perorangan", "CV", "PT"):
    for tahun in (2026, 2027, 2028):
        laba = tahun_data[tahun]["laba"]
        omzet = tahun_data[tahun]["omzet"]
        pf = progresif(laba) if bentuk == "Perorangan" else Fraction(laba) * Fraction(22, 100)
        ok_umkm = tersedia(bentuk, tahun, omzet)
        um = Fraction(omzet) * Fraction(1, 200) if ok_umkm else Fraction(0)
        pil = min(pf, um) if ok_umkm else pf
        total = pil + kepatuhan[bentuk]
        tot[(bentuk, tahun)] = total
        e = bh.get((bentuk, tahun), {})
        if e.get("pajak_progresif_atau_flat") != pf or e.get("pajak_umkm") != um \
                or e.get("umkm_tersedia") != ok_umkm \
                or e.get("keterangan_umkm") != ("Tersedia" if ok_umkm else "Tidak Tersedia") \
                or e.get("pajak_dipilih") != pil or e.get("total_beban") != total \
                or e.get("laba") != laba or e.get("omzet") != omzet \
                or e.get("biaya_kepatuhan") != kepatuhan[bentuk]:
            bad.append((bentuk, tahun, e, pf, um, pil, total))
cek("meta 9 bentuk-tahun = hitungan independen", not bad, str(bad[:4]))
cek("UMKM hanya tersedia 2026 (omzet 2027-2028 > 4,8 M)",
    sum(1 for (b, t), e in bh.items() if e.get("umkm_tersedia")) == 3
    and all(e.get("umkm_tersedia") for (b, t), e in bh.items() if t == 2026)
    and not any(e.get("umkm_tersedia") for (b, t), e in bh.items() if t != 2026),
    "pola ketersediaan UMKM salah")
cek("semua pajak/total bilangan bulat rupiah",
    all(Fraction(e["pajak_progresif_atau_flat"]).denominator == 1
        and Fraction(e["pajak_umkm"]).denominator == 1
        and Fraction(e["pajak_dipilih"]).denominator == 1
        and Fraction(e["total_beban"]).denominator == 1 for e in bh.values()),
    "ada nilai pecahan")

rek = {e["tahun"]: e for e in meta.get("rekap_harapan", [])}
bad = []
for tahun in (2026, 2027, 2028):
    t3 = {b: tot[(b, tahun)] for b in ("Perorangan", "CV", "PT")}
    murah = min(t3, key=t3.get)
    e = rek.get(tahun, {})
    if e.get("bentuk_termurah") != murah or e.get("total_beban_termurah") != t3[murah] \
            or e.get("selisih_dengan_termahal") != max(t3.values()) - min(t3.values()):
        bad.append((tahun, e, murah, t3))
    if len(set(t3.values())) != 3:
        bad.append((tahun, "total beban seri", t3))
cek("meta rekap 3 tahun = hitungan (termurah, total, selisih)", not bad, str(bad[:4]))
cek("rekomendasi 2026 Perorangan, 2027 CV, 2028 CV; berubah 2027",
    rek[2026]["bentuk_termurah"] == "Perorangan" and rek[2027]["bentuk_termurah"] == "CV"
    and rek[2028]["bentuk_termurah"] == "CV" and meta.get("tahun_berubah") == 2027,
    f"{rek[2026]['bentuk_termurah']}/{rek[2027]['bentuk_termurah']}/{rek[2028]['bentuk_termurah']}/{meta.get('tahun_berubah')}")

# ---- Sel jawaban kuning kosong ----
ws_p = wb["Perbandingan Bentuk Usaha"]
jawab_p = [(r, c) for r in range(6, 15) for c in (5, 6, 7, 8, 10)]
jawab_p += [(r, c) for r in range(18, 21) for c in (2, 3, 4)]
jawab_p += [(22, 4)]
cek("55 sel jawaban kuning kosong (45+9+1)",
    len(jawab_p) == 55 and all(ws_p.cell(r, c).value is None and is_yellow(ws_p.cell(r, c)) for r, c in jawab_p),
    f"n={len(jawab_p)}")
cek("Blok 1 meniru data (bentuk, tahun, laba, omzet, kepatuhan)",
    all(ws_p.cell(r, 1).value == b and ws_p.cell(r, 2).value == t
        and ws_p.cell(r, 3).value == tahun_data[t]["laba"]
        and ws_p.cell(r, 4).value == tahun_data[t]["omzet"]
        and ws_p.cell(r, 9).value == kepatuhan[b]
        for r, (b, t) in zip(range(6, 15),
                             [(b, t) for b in ("Perorangan", "CV", "PT") for t in (2026, 2027, 2028)])),
    "ada data Blok 1 yang tidak sama dengan Data Usaha")
cek("Blok 2 meniru tahun",
    [ws_p.cell(r, 1).value for r in range(18, 21)] == [2026, 2027, 2028],
    str([ws_p.cell(r, 1).value for r in range(18, 21)]))
stray = []
pemisah = {"Data Usaha": {4, 10, 18}, "Perbandingan Bentuk Usaha": {15, 21}}
luar = {("Perbandingan Bentuk Usaha", r, c) for r in range(16, 23) for c in range(5, 11)}
for ws, jawab in ((ws_d, []), (ws_p, jawab_p)):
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
cek("tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-22: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
