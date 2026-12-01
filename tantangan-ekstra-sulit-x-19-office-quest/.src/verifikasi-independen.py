#!/usr/bin/env python3
"""Verifikasi independen X-19 (oleh builder, dibaca ulang dari .xlsx di disk).

Menghitung ulang simulasi 24 bulan dengan Fraction dari data mentah di
sheet "Data Proyek" (bukan dari generator), lalu membandingkan dengan
meta.json; memeriksa sel jawaban kuning kosong, sel kosong liar, dan
contoh rumus di Instruksi (parser kedalaman kurung — pelajaran X-07).
"""
import json
import re
import sys
from fractions import Fraction
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = "/home/hatch/workspace/goals/office-quest/files/tantangan-ekstra-sulit-x-19-office-quest"
XLSX = BASE + "/tantangan-ekstra-sulit-x-19-office-quest.xlsx"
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
    """Kembalikan daftar fungsi yang jumlah argumennya salah (parser kedalaman kurung)."""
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
                 "MIN": None, "MAX": None, "SUM": None, "NPV": {2}}
        if fn in batas and batas[fn] is not None and nargs not in batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {sorted(batas[fn])}): ...{teks[max(0, m.start()-10):k+5]}...")
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-19 ==")
cek("3 sheet nama benar", wb.sheetnames == ["Instruksi", "Data Proyek", "Model Arus Kas"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul", ws_i["A1"].value == "X-19 — Model Keuangan Proyek Properti 24 Bulan", str(ws_i["A1"].value))
cek("subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT", str(ws_i["A2"].value))
cek("info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-19", "Ekstra Sulit", "Pak Bima", "Studi Kasus — Keuangan Proyek",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)", "Skor ≥ 85",
     "Model bulanan terpanjang di katalog; satu bulan yang bergeser mengubah bunga dan kasnya."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode/tingkat/hadiah/skor", meta.get("kode_tantangan") == "X-19" and meta.get("tingkat") == "Ekstra Sulit"
    and meta.get("hadiah_koin") == 15000 and meta.get("skor_minimum") == 85,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

# ---- Contoh rumus di Instruksi ----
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
    all(f in teks_instruksi for f in ["=F7", "=1%*(B7+C7)", "=B7+C7-E7", "=J7+C7-D7-E7-G7-H7-I7",
                                       "=K7", "=L7+K8", "=-MIN(L7:L30)", "=SUM(J7:J30)",
                                       "=SUM(G7:G30)+SUM(H7:H30)+SUM(I7:I30)", "=SUM(D7:D30)", "=F36-F37-F38"]),
    "ada contoh rumus yang hilang/berbeda")
cek("tanpa koma desimal di dalam rumus (1,5 / 0,01)", not re.search(r"=\S*\d,\d", teks_instruksi),
    "ditemukan koma desimal di rumus")

# ---- Data mentah dari sheet Data Proyek (independen dari generator) ----
ds = wb["Data Proyek"]
cek("Data: jumlah unit 40", ds["B8"].value == 40, str(ds["B8"].value))
cek("Data: harga unit 500jt", ds["B9"].value == 500_000_000, str(ds["B9"].value))
cek("Data: tanah 4000jt B1", ds["C14"].value == 4_000_000_000, str(ds["C14"].value))
cek("Data: konstruksi 300jt B2-13", ds["C15"].value == 300_000_000, str(ds["C15"].value))
cek("Data: biaya lain 200jt B1", ds["C16"].value == 200_000_000, str(ds["C16"].value))
cek("Data: fasilitas 6000jt", ds["B20"].value == 6_000_000_000, str(ds["B20"].value))
cek("Data: penarikan B1/B4/B7 @2000jt",
    (ds["B23"].value, ds["B24"].value, ds["B25"].value) == (2_000_000_000, 2_000_000_000, 2_000_000_000),
    str((ds["B23"].value, ds["B24"].value, ds["B25"].value)))
cek("Data: pelunasan 6000jt B24", ds["B26"].value == 6_000_000_000, str(ds["B26"].value))
cek("Data: penjualan 0 / 2 / 4 unit",
    (ds["B30"].value, ds["B31"].value, ds["B32"].value) == (0, 2, 4)
    and (ds["C30"].value, ds["C31"].value, ds["C32"].value) == (0, 1_000_000_000, 2_000_000_000),
    str((ds["B30"].value, ds["B31"].value, ds["B32"].value)))
cek("Data: aturan bunga tertulis (1% x saldo sesudah penarikan)",
    "1%" in str(ds["B21"].value) and "1%" in str(ds["B22"].value),
    str((ds["B21"].value, ds["B22"].value)))

# ---- Simulasi independen dari data mentah ----
harga = ds["B9"].value
unit = ds["B8"].value
tanah = ds["C14"].value
konstr = ds["C15"].value
lain = ds["C16"].value
penarikan = {1: ds["B23"].value, 4: ds["B24"].value, 7: ds["B25"].value}
pelunasan = {24: ds["B26"].value}
saldo_pinjam = Fraction(0)
saldo_kas = Fraction(0)
sim = []
for b in range(1, 25):
    awal = saldo_pinjam
    tarik = Fraction(penarikan.get(b, 0))
    lunas = Fraction(pelunasan.get(b, 0))
    bunga = (awal + tarik) * Fraction(1, 100)
    akhir = awal + tarik - lunas
    tnh = Fraction(tanah if b == 1 else 0)
    kst = Fraction(konstr if 2 <= b <= 13 else 0)
    ln = Fraction(lain if b == 1 else 0)
    trm = Fraction(2 * harga if 10 <= b <= 19 else 4 * harga if 20 <= b <= 24 else 0)
    akb = trm + tarik - bunga - lunas - tnh - kst - ln
    saldo_kas += akb
    sim.append({"bulan": f"Bulan {b}", "bunga": int(bunga), "saldo_pinjaman_akhir": int(akhir),
                "arus_kas_bersih": int(akb), "saldo_kas_kumulatif": int(saldo_kas)})
    saldo_pinjam = akhir

cek("meta 24 bulan = simulasi independen", meta.get("arus_kas_harapan") == sim,
    "ada bulan yang berbeda dari simulasi")
cek("saldo pinjaman akhir Bulan 24 = 0", sim[-1]["saldo_pinjaman_akhir"] == 0, str(sim[-1]["saldo_pinjaman_akhir"]))
cek("total penarikan = total pelunasan", sum(penarikan.values()) == sum(pelunasan.values()) == 6_000_000_000,
    f"{sum(penarikan.values())} vs {sum(pelunasan.values())}")
tot_trm = sum(2 * harga if 10 <= b <= 19 else 4 * harga if 20 <= b <= 24 else 0 for b in range(1, 25))
cek("total penerimaan = unit x harga", tot_trm == unit * harga == 20_000_000_000, str(tot_trm))
cek("saldo kas pernah negatif dan akhir positif",
    min(a["saldo_kas_kumulatif"] for a in sim) < 0 and sim[-1]["saldo_kas_kumulatif"] > 0,
    f"min={min(a['saldo_kas_kumulatif'] for a in sim)} akhir={sim[-1]['saldo_kas_kumulatif']}")
terendah = min(a["saldo_kas_kumulatif"] for a in sim)
cek("bulan terendah tunggal", sum(1 for a in sim if a["saldo_kas_kumulatif"] == terendah) == 1,
    f"terendah={terendah}")
rek = meta.get("rekap_harapan", {})
cek("meta rekap = hitungan",
    rek.get("bulan_kebutuhan_terbesar") == [a["bulan"] for a in sim if a["saldo_kas_kumulatif"] == terendah][0]
    and rek.get("kebutuhan_kas_terbesar") == -terendah
    and rek.get("total_penerimaan") == tot_trm
    and rek.get("total_biaya") == tanah + 12 * konstr + lain
    and rek.get("total_bunga") == sum(a["bunga"] for a in sim)
    and rek.get("laba_proyek") == sim[-1]["saldo_kas_kumulatif"] > 0,
    str(rek))
cek("semua nilai kelipatan Rp1.000.000",
    all(v % 1_000_000 == 0 for a in sim for v in
        (a["bunga"], a["saldo_pinjaman_akhir"], a["arus_kas_bersih"], a["saldo_kas_kumulatif"])),
    "ada nilai bukan kelipatan 1jt")

# ---- Sel jawaban kuning kosong di Model Arus Kas ----
mk = wb["Model Arus Kas"]
jawab = [(r, c) for r in range(7, 31) for c in (2, 4, 6, 11, 12)]
jawab += [(r, 6) for r in range(34, 40)]
cek("126 sel jawaban kuning kosong (120 + 6)",
    len(jawab) == 126 and all(mk.cell(r, c).value is None and is_yellow(mk.cell(r, c)) for r, c in jawab),
    f"n={len(jawab)}")
cek("kolom TERISI meniru Data (penarikan/pelunasan/biaya/penerimaan)",
    all(mk.cell(6 + b, 3).value == penarikan.get(b, 0)
        and mk.cell(6 + b, 5).value == pelunasan.get(b, 0)
        and mk.cell(6 + b, 7).value == (tanah if b == 1 else 0)
        and mk.cell(6 + b, 8).value == (konstr if 2 <= b <= 13 else 0)
        and mk.cell(6 + b, 9).value == (lain if b == 1 else 0)
        and mk.cell(6 + b, 10).value == (2 * harga if 10 <= b <= 19 else 4 * harga if 20 <= b <= 24 else 0)
        for b in range(1, 25)),
    "ada kolom TERISI yang tidak sama dengan Data")
cek("label bulan 1-24 + kalender",
    all(mk.cell(6 + b, 1).value == f"Bulan {b} ({['Januari 2027','Februari 2027','Maret 2027','April 2027','Mei 2027','Juni 2027','Juli 2027','Agustus 2027','September 2027','Oktober 2027','November 2027','Desember 2027','Januari 2028','Februari 2028','Maret 2028','April 2028','Mei 2028','Juni 2028','Juli 2028','Agustus 2028','September 2028','Oktober 2028','November 2028','Desember 2028'][b-1]})"
        for b in range(1, 25)),
    "label bulan salah")
cek("label Rekap 6 baris",
    [mk.cell(r, 1).value for r in range(34, 40)] ==
    ["Bulan Kebutuhan Kas Terbesar", "Kebutuhan Kas Terbesar (Rp)", "Total Penerimaan (Rp)",
     "Total Biaya (Rp)", "Total Bunga (Rp)", "Laba Proyek (Rp)"],
    str([mk.cell(r, 1).value for r in range(34, 40)]))

stray = []
pemisah = {"Data Proyek": {4, 11, 17, 27}, "Model Arus Kas": {4, 31}}
for ws, jawab_ws in ((ds, []), (mk, jawab)):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pemisah[ws.title]:
                continue
            if c.value is None and (c.row, c.column) not in jawab_ws:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-19: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
