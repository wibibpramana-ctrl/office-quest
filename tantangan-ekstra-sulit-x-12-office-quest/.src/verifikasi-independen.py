#!/usr/bin/env python3
"""Verifikasi independen X-12 (Batch 4, Ekstra Sulit).

Membaca .xlsx dari disk, menghitung ulang SELURUH rantai anggaran
(penjualan -> produksi -> pembelian -> tenaga kerja -> overhead -> kas
-> laba rugi) dengan Fraction dari nilai mentah sheet "Asumsi & Data
Awal", membandingkan dengan meta.json. Tidak mengimpor generator.
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-12-office-quest.xlsx")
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
        batas = {"ROUND": 2, "IF": 3, "COUNTIF": 2, "SUMIF": 2}
        if fn in batas and nargs != batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {batas[fn]})")
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-12 ==")
cek("3 sheet nama benar",
    wb.sheetnames == ["Instruksi", "Asumsi & Data Awal", "Anggaran Induk"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul", ws_i["A1"].value == "X-12 — Anggaran Induk Satu Kuartal Penuh", str(ws_i["A1"].value))
cek("subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] == [
    "X-12", "Ekstra Sulit", "Pak Bima", "Studi Kasus — Master Budget",
    "15.000 koin  (tanpa XP — XP hanya dari tugas harian) + EKS-13 Jas Direktur Hitam Lis Emas",
    "Skor ≥ 85",
    "Tantangan berantai terpanjang di katalog; pemeriksa mengecek mata rantai antar anggarannya, bukan hanya angka akhir."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode/tingkat/hadiah/skor/item",
    meta.get("kode_tantangan") == "X-12" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 85
    and meta.get("item_eksklusif") == "EKS-13 Jas Direktur Hitam Lis Emas",
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum", "item_eksklusif")}))
cek("meta sheets/slug", meta.get("sheets") == ["Instruksi", "Asumsi & Data Awal", "Anggaran Induk"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-12-office-quest", str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

# Contoh rumus di Instruksi: petik lurus + argumen fungsi benar + tanpa koma desimal.
bad_q, bad_a, bad_koma = [], [], []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=[^\s]*", c.value):
                tok = m.group(0)
                if any(ch in tok for ch in "“”‘’"):
                    bad_q.append(tok[:80])
                if re.search(r"\d,\d", tok):
                    bad_koma.append(tok[:80])
            bad_a += cek_argumen_rumus(c.value)
cek("contoh rumus pakai petik lurus", not bad_q, str(bad_q[:3]))
cek("contoh rumus argumen fungsinya benar", not bad_a, str(bad_a[:3]))
cek("contoh rumus tanpa koma desimal (1,5)", not bad_koma, str(bad_koma[:3]))
teks_i = "\n".join(str(ws_i.cell(r, 1).value or "") for r in range(1, ws_i.max_row + 1))
cek("Instruksi menyebut kebutuhan April dari prakiraan April",
    "kebutuhan April, yaitu prakiraan April" in teks_i, "penjelasan kebutuhan April hilang")
cek("Instruksi menyebut HPP per Unit memakai total kuartal",
    "Total Overhead kuartal" in teks_i and "Total Unit Diproduksi kuartal" in teks_i,
    "penjelasan HPP per Unit hilang")

# ---- Asumsi dari file ----
da = wb["Asumsi & Data Awal"]
A = {}
for r in range(7, 17):
    A[da.cell(r, 1).value] = da.cell(r, 2).value
for r in range(20, 27):
    A[da.cell(r, 1).value] = da.cell(r, 2).value
for r in range(30, 39):
    A[da.cell(r, 1).value] = da.cell(r, 2).value
harga = A["Harga Jual per Unit (Rp)"]
jual = {"januari": A["Penjualan Januari (unit)"], "februari": A["Penjualan Februari (unit)"],
        "maret": A["Penjualan Maret (unit)"]}
apr = A["Prakiraan Penjualan April (unit)"]
cek("persediaan awal Jan = 20% x penjualan Jan",
    A["Persediaan Awal Januari (unit)"] == F(jual["januari"]) * F(A["Persediaan Akhir Target (% penjualan bulan berikut)"]),
    str(A["Persediaan Awal Januari (unit)"]))
pers_akhir_jan = int(F(jual["februari"]) * F(A["Persediaan Akhir Target (% penjualan bulan berikut)"]))
keb_jan = (jual["januari"] + pers_akhir_jan - A["Persediaan Awal Januari (unit)"]) * A["Bahan per Unit (kg)"]
cek("persediaan awal bahan Jan = 10% x kebutuhan Jan",
    A["Persediaan Awal Bahan Januari (kg)"]
    == int(F(keb_jan) * F(A["Persediaan Akhir Bahan Target (% kebutuhan bulan berikut)"])),
    str(A["Persediaan Awal Bahan Januari (kg)"]))

# ---- Hitung ulang rantai dari asumsi file ----
BLN = ["januari", "februari", "maret"]
bahan = A["Bahan per Unit (kg)"]
harga_bahan = A["Harga Bahan per kg (Rp)"]
upah = A["Upah per Unit (Rp)"]
ov_var = A["Overhead Variabel per Unit (Rp)"]
ov_tetap = A["Overhead Tetap per Bulan (Rp)"]
penjualan = {b: jual[b] * harga for b in BLN}
pers_awal = {"januari": A["Persediaan Awal Januari (unit)"]}
pers_akhir = {}
prod = {}
for i, b in enumerate(BLN):
    nxt = jual[BLN[i + 1]] if i < 2 else apr
    pers_akhir[b] = int(F(nxt) * F(A["Persediaan Akhir Target (% penjualan bulan berikut)"]))
    if i > 0:
        pers_awal[b] = pers_akhir[BLN[i - 1]]
    prod[b] = jual[b] + pers_akhir[b] - pers_awal[b]
kebutuhan = {b: prod[b] * bahan for b in BLN}
keb_apr = apr * bahan
pb_awal = {"januari": A["Persediaan Awal Bahan Januari (kg)"]}
pb_akhir = {}
beli = {}
for i, b in enumerate(BLN):
    nxt = kebutuhan[BLN[i + 1]] if i < 2 else keb_apr
    pb_akhir[b] = int(F(nxt) * F(A["Persediaan Akhir Bahan Target (% kebutuhan bulan berikut)"]))
    if i > 0:
        pb_awal[b] = pb_akhir[BLN[i - 1]]
    beli[b] = kebutuhan[b] + pb_akhir[b] - pb_awal[b]
biaya_beli = {b: beli[b] * harga_bahan for b in BLN}
tk = {b: prod[b] * upah for b in BLN}
ov = {b: prod[b] * ov_var + ov_tetap for b in BLN}
saldo_awal = {"januari": A["Saldo Kas Awal Januari (Rp)"]}
kas = {}
for i, b in enumerate(BLN):
    terima = (Fraction(3, 5) * penjualan[b]
              + (A["Piutang Awal (Rp)"] if i == 0
                 else Fraction(2, 5) * penjualan[BLN[i - 1]]))
    bayar = (Fraction(1, 2) * biaya_beli[b]
             + (A["Utang Usaha Awal (Rp)"] if i == 0
                else Fraction(1, 2) * biaya_beli[BLN[i - 1]]))
    peralatan = A[f"Pembelian Peralatan — {b.capitalize()} (Rp)"]
    akhir = (saldo_awal[b] + int(terima) - int(bayar) - tk[b] - ov[b]
             - A["Beban Administrasi per Bulan (Rp)"] - peralatan)
    kas[b] = {"saldo_awal": saldo_awal[b], "penerimaan": int(terima),
              "pembayaran_pembelian": int(bayar), "biaya_tenaga_kerja": tk[b],
              "total_overhead": ov[b],
              "beban_administrasi": A["Beban Administrasi per Bulan (Rp)"],
              "pembelian_peralatan": peralatan, "saldo_akhir": akhir,
              "saldo_minimum": A["Saldo Kas Minimum (Rp)"],
              "surplus": akhir - A["Saldo Kas Minimum (Rp)"]}
    if i < 2:
        saldo_awal[BLN[i + 1]] = akhir
tot_prod = sum(prod.values())
tot_ov = sum(ov.values())
hpp_unit = int(F(bahan) * harga_bahan + upah + F(tot_ov) / tot_prod)
lr = {}
for b in BLN:
    hpp = hpp_unit * jual[b]
    lr[b] = {"penjualan": penjualan[b], "hpp_per_unit": hpp_unit, "unit_terjual": jual[b],
             "hpp": hpp, "laba_kotor": penjualan[b] - hpp,
             "beban_administrasi": A["Beban Administrasi per Bulan (Rp)"],
             "laba_bersih": penjualan[b] - hpp - A["Beban Administrasi per Bulan (Rp)"]}
tot_jual = sum(jual.values())
tot_penj = sum(penjualan.values())
lr["total"] = {"penjualan": tot_penj, "hpp_per_unit": hpp_unit, "unit_terjual": tot_jual,
               "hpp": hpp_unit * tot_jual, "laba_kotor": tot_penj - hpp_unit * tot_jual,
               "beban_administrasi": 3 * A["Beban Administrasi per Bulan (Rp)"],
               "laba_bersih": tot_penj - hpp_unit * tot_jual - 3 * A["Beban Administrasi per Bulan (Rp)"]}

# ---- Bandingkan dengan meta.json ----
ah = meta.get("anggaran_harapan", {})
bad = []
for b in BLN:
    for k, v in ah["penjualan"][b].items():
        if {"unit_terjual": jual[b], "harga_jual": harga, "penjualan": penjualan[b]}[k] != v:
            bad.append(("penjualan", b, k, v))
    for k, v in ah["produksi"][b].items():
        if {"unit_terjual": jual[b], "persediaan_akhir": pers_akhir[b],
            "persediaan_awal": pers_awal[b], "unit_diproduksi": prod[b]}[k] != v:
            bad.append(("produksi", b, k, v))
    for k, v in ah["pembelian_bahan"][b].items():
        if {"unit_diproduksi": prod[b], "bahan_per_unit": bahan, "kebutuhan_bahan": kebutuhan[b],
            "persediaan_akhir_bahan": pb_akhir[b], "persediaan_awal_bahan": pb_awal[b],
            "pembelian_bahan": beli[b], "harga_per_kg": harga_bahan,
            "biaya_pembelian": biaya_beli[b]}[k] != v:
            bad.append(("pembelian_bahan", b, k, v))
    for k, v in ah["tenaga_kerja"][b].items():
        if {"unit_diproduksi": prod[b], "upah_per_unit": upah, "biaya_tenaga_kerja": tk[b]}[k] != v:
            bad.append(("tenaga_kerja", b, k, v))
    for k, v in ah["overhead"][b].items():
        if {"unit_diproduksi": prod[b], "overhead_variabel": prod[b] * ov_var,
            "overhead_tetap": ov_tetap, "total_overhead": ov[b]}[k] != v:
            bad.append(("overhead", b, k, v))
    for k, v in ah["kas"][b].items():
        if kas[b][k] != v:
            bad.append(("kas", b, k, v))
cek("meta anggaran_harapan = hitungan independen (6 blok x 3 bulan)", not bad,
    str(bad[:6]) + (f" ... total {len(bad)}" if len(bad) > 6 else ""))
cek("meta total penjualan kuartal", ah.get("penjualan_total") == tot_penj, str(ah.get("penjualan_total")))
cek("meta total unit diproduksi", ah.get("total_unit_diproduksi") == tot_prod, str(ah.get("total_unit_diproduksi")))
cek("meta total biaya pembelian", ah.get("total_biaya_pembelian") == sum(biaya_beli.values()),
    str(ah.get("total_biaya_pembelian")))
cek("meta total biaya tenaga kerja", ah.get("total_biaya_tenaga_kerja") == sum(tk.values()),
    str(ah.get("total_biaya_tenaga_kerja")))
cek("meta total overhead", ah.get("total_overhead") == tot_ov, str(ah.get("total_overhead")))
cek("meta hpp_per_unit = 33.000 (bulat)", meta.get("hpp_per_unit") == hpp_unit == 33000,
    f"meta={meta.get('hpp_per_unit')} hitung={hpp_unit}")
lrh = meta.get("laba_rugi_harapan", {})
bad_lr = [(b, k, lrh.get(b, {}).get(k), v) for b in BLN + ["total"] for k, v in lr[b].items()
          if lrh.get(b, {}).get(k) != v]
cek("meta laba_rugi_harapan = hitungan independen (3 bulan + total)", not bad_lr, str(bad_lr[:6]))
cek("saldo akhir kas >= minimum semua bulan", all(kas[b]["saldo_akhir"] >= A["Saldo Kas Minimum (Rp)"] for b in BLN),
    str({b: kas[b]["saldo_akhir"] for b in BLN}))
cek("surplus positif semua bulan", all(kas[b]["surplus"] > 0 for b in BLN),
    str({b: kas[b]["surplus"] for b in BLN}))
cek("laba bersih anggaran > 0", lr["total"]["laba_bersih"] > 0, str(lr["total"]["laba_bersih"]))
cek("semua nilai uang kelipatan 1jt",
    all(v % 1_000_000 == 0 for v in list(penjualan.values()) + list(biaya_beli.values())
        + list(tk.values()) + list(ov.values()) + [kas[b]["saldo_akhir"] for b in BLN]
        + [lr["total"]["hpp"], lr["total"]["laba_kotor"], lr["total"]["laba_bersih"]]),
    "ada nilai bukan kelipatan 1jt")
# Mata rantai: tiap blok memakai hasil blok sebelumnya (nilai rujukan sama).
cek("rantai: Unit Diproduksi blok 3 = blok 2",
    all(ah["pembelian_bahan"][b]["unit_diproduksi"] == ah["produksi"][b]["unit_diproduksi"] for b in BLN),
    "nilai rujukan beda")
cek("rantai: Unit Diproduksi blok 4/5 = blok 2",
    all(ah["tenaga_kerja"][b]["unit_diproduksi"] == ah["produksi"][b]["unit_diproduksi"]
        and ah["overhead"][b]["unit_diproduksi"] == ah["produksi"][b]["unit_diproduksi"] for b in BLN),
    "nilai rujukan beda")
cek("rantai: Biaya TK & Overhead blok 6 = blok 4/5",
    all(ah["kas"][b]["biaya_tenaga_kerja"] == ah["tenaga_kerja"][b]["biaya_tenaga_kerja"]
        and ah["kas"][b]["total_overhead"] == ah["overhead"][b]["total_overhead"] for b in BLN),
    "nilai rujukan beda")
cek("rantai: Penjualan & Unit Terjual blok 7 = blok 1",
    all(lrh[b]["penjualan"] == ah["penjualan"][b]["penjualan"]
        and lrh[b]["unit_terjual"] == ah["penjualan"][b]["unit_terjual"] for b in BLN),
    "nilai rujukan beda")

# ---- Sel jawaban kuning kosong ----
ag = wb["Anggaran Induk"]
jawab = []
jawab += [(9, c) for c in (2, 3, 4)]
jawab += [(13, c) for c in (2, 3, 4)] + [(14, c) for c in (2, 3, 4)] + [(15, c) for c in (3, 4)] + [(16, c) for c in (2, 3, 4)]
jawab += [(20, c) for c in (2, 3, 4)] + [(22, c) for c in (2, 3, 4)] + [(23, c) for c in (2, 3, 4)]
jawab += [(24, c) for c in (3, 4)] + [(25, c) for c in (2, 3, 4)] + [(27, c) for c in (2, 3, 4)]
jawab += [(31, c) for c in (2, 3, 4)] + [(33, c) for c in (2, 3, 4)]
jawab += [(37, c) for c in (2, 3, 4)] + [(38, c) for c in (2, 3, 4)] + [(40, c) for c in (2, 3, 4)]
jawab += [(44, c) for c in (3, 4)] + [(45, c) for c in (2, 3, 4)] + [(46, c) for c in (2, 3, 4)]
jawab += [(47, c) for c in (2, 3, 4)] + [(48, c) for c in (2, 3, 4)] + [(51, c) for c in (2, 3, 4)]
jawab += [(53, c) for c in (2, 3, 4)]
jawab += [(r, c) for r in range(57, 64) for c in (2, 3, 4, 5)]
cek("94 sel jawaban kuning kosong (7 blok)",
    len(jawab) == 94 and all(ag.cell(r, c).value is None and is_yellow(ag.cell(r, c)) for r, c in jawab),
    f"n={len(jawab)}")
cek("sel TERISI bukan kuning (nilai asumsi disalin)",
    all(ag.cell(r, c).value is not None and not is_yellow(ag.cell(r, c))
        for (r, c) in [(7, 2), (7, 3), (7, 4), (8, 2), (8, 3), (8, 4), (15, 2), (21, 2), (21, 3), (21, 4),
                       (24, 2), (26, 2), (26, 3), (26, 4), (32, 2), (32, 3), (32, 4),
                       (39, 2), (39, 3), (39, 4), (44, 2), (49, 2), (49, 3), (49, 4),
                       (50, 2), (50, 3), (50, 4), (52, 2), (52, 3), (52, 4)]),
    "ada sel terisi yang salah")
stray = []
pemisah = {4, 10, 17, 28, 34, 41, 54}
for row in ag.iter_rows():
    for c in row:
        if isinstance(c, MergedCell):
            continue
        if c.row in pemisah:
            continue
        if c.column == 5 and c.row < 55:  # Blok 1-6 tidak memakai kolom Total Kuartal
            continue
        if c.value is None and (c.row, c.column) not in jawab:
            stray.append(f"Anggaran Induk!{c.coordinate}")
cek("tidak ada sel kosong lain di Anggaran Induk", not stray, str(stray[:8]))

print(f"\nTOTAL X-12: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
