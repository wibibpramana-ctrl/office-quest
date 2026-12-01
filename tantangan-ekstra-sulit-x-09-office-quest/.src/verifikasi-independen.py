#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Ekstra Sulit X-09 Office Quest (xlsx).

Membaca .xlsx dari disk dan menghitung ulang jawaban dari data mentah di
file (Daftar Faktur + Daftar Pembayaran) — TIDAK mengimpor generator.
Simulasi "seharusnya" menelusuri urutan faktur per pelanggan dalam urutan
Daftar Pembayaran. Membandingkan dengan meta.json.

Juga memeriksa dua pembacaan soal "faktur yang dicuri":
 (a) aturan operasional (yang dipakai langkah 6 Instruksi): tepat 1 faktur
     "Sudah" yang tidak punya pembayaran dari pelanggannya sendiri di buku
     (= FK-001, yang dicuri);
 (b) pembacaan harfiah "tidak pernah ditutup pembayaran mana pun": tepat 1
     faktur, yaitu FK-120 (faktur terakhir rantai — pembayarannya ADA di
     buku tetapi dicatat menutup faktur pelanggan lain). Ini BUKAN yang
     dicuri; dicatat di sini supaya bedanya eksplisit.
"""
import json
import os
import re
import sys
from datetime import date

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-09-office-quest.xlsx")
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


def d(x):
    """Normalisasi sel tanggal -> datetime.date (openpyxl bisa memberi datetime)."""
    if hasattr(x, "date"):
        return x.date()
    return x


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== Struktur ==")
cek("3 sheet nama benar",
    wb.sheetnames == ["Instruksi", "Data Transaksi", "Analisis Lapping"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul Instruksi", ws_i["A1"].value == "X-09 — Forensik Piutang: Pola Lapping dan Kiting",
    str(ws_i["A1"].value))
cek("subjudul Instruksi",
    ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("7 baris info Instruksi", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-09", "Ekstra Sulit", "Dito", "Studi Kasus — Audit Forensik",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)", "Skor ≥ 90",
     "Tidak ada rumus tunggal — ini penelusuran pola dari data transaksi mentah, seperti investigasi forensik sungguhan."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode/tingkat/hadiah/skor", meta.get("kode_tantangan") == "X-09"
    and meta.get("tingkat") == "Ekstra Sulit" and meta.get("hadiah_koin") == 15000
    and meta.get("skor_minimum") == 90,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("meta sheets/slug", meta.get("sheets") == ["Instruksi", "Data Transaksi", "Analisis Lapping"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-09-office-quest", str(meta.get("sheets")))

n_rumus = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_rumus += 1
cek("0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

# --- Contoh rumus di Instruksi: petik lurus + jumlah argumen fungsi benar ---
def cek_argumen_rumus(teks):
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
        batas = {"ROUND": 2, "IF": 3, "COUNTIF": 2, "SUMIF": 2, "MINIFS": 3, "MAXIFS": 3}
        if fn in batas and nargs != batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {batas[fn]})")
    return salah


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
cek("5 aturan deteksi tertulis di Instruksi",
    all(f in teks_instruksi for f in ["Pembayaran normal menutup faktur tertua",
                                       "Pembayaran lapping menutup faktur milik pelanggan LAIN",
                                       "keterlambatan saja BUKAN bukti lapping",
                                       "pembayaran pertama rantai",
                                       "Rentang tanggal pola"]),
    "ada aturan yang hilang")
cek("Instruksi menjelaskan faktur terakhir rantai bukan yang dicuri",
    "faktur terakhir rantai memang masih terbuka" in teks_instruksi,
    "penjelasan tidak ada")

# --- Baca Daftar Faktur + Daftar Pembayaran dari file ---
ws_d = wb["Data Transaksi"]
cek("header Daftar Faktur", [ws_d.cell(5, c).value for c in range(1, 7)] ==
    ["No Faktur", "Pelanggan", "Tanggal Faktur", "Jumlah Faktur (Rp)",
     "Status Bayar menurut Pelanggan", "Tanggal Bayar Pelanggan"],
    str([ws_d.cell(5, c).value for c in range(1, 7)]))
faktur = []
for r in range(6, 206):
    faktur.append({
        "no": ws_d.cell(r, 1).value, "pelanggan": ws_d.cell(r, 2).value,
        "tgl_faktur": d(ws_d.cell(r, 3).value), "jumlah": ws_d.cell(r, 4).value,
        "status": ws_d.cell(r, 5).value, "tgl_bayar": d(ws_d.cell(r, 6).value),
    })
cek("200 faktur", len(faktur) == 200, f"n={len(faktur)}")
cek("no faktur unik FK-001..FK-200",
    [f["no"] for f in faktur] == [f"FK-{i:03d}" for i in range(1, 201)],
    "penomoran tidak urut")
cek("20 pelanggan x 10 faktur",
    len({f["pelanggan"] for f in faktur}) == 20
    and all(sum(1 for f in faktur if f["pelanggan"] == p) == 10
            for p in {f["pelanggan"] for f in faktur}),
    "pembagian pelanggan salah")
cek("jumlah kelipatan 100rb, 1-10 jt",
    all(f["jumlah"] % 100_000 == 0 and 1_000_000 <= f["jumlah"] <= 10_000_000 for f in faktur),
    "ada jumlah di luar syarat")
cek("semua tanggal faktur + bayar di November 2026",
    all(f["tgl_faktur"].month == 11 and f["tgl_faktur"].year == 2026
        and f["tgl_bayar"].month == 11 and f["tgl_bayar"].year == 2026 for f in faktur),
    "ada tanggal di luar November 2026")
cek("semua faktur Sudah dibayar pelanggan (tgl bayar > tgl faktur)",
    all(f["status"] == "Sudah" and f["tgl_bayar"] > f["tgl_faktur"] for f in faktur),
    "ada status bukan Sudah / tgl bayar <= tgl faktur")
cek("tanggal bayar tidak menurun mengikuti tanggal faktur per pelanggan",
    all([f["tgl_bayar"] for f in sorted([x for x in faktur if x["pelanggan"] == p],
                                        key=lambda x: (x["tgl_faktur"], x["no"]))]
        == sorted(f["tgl_bayar"] for f in faktur if f["pelanggan"] == p)
        for p in {f["pelanggan"] for f in faktur}),
    "ada pelanggan yang membayar tidak urut tanggal faktur")

cek("header Daftar Pembayaran", [ws_d.cell(208, c).value for c in range(1, 7)] ==
    ["No Bayar", "Pelanggan Pembayar", "No Faktur yang Ditutup",
     "Tanggal Bayar", "Tanggal Catat di Buku", "Jumlah Dibayar (Rp)"],
    str([ws_d.cell(208, c).value for c in range(1, 7)]))
bayar = []
for r in range(209, 408):
    bayar.append({
        "no_bayar": ws_d.cell(r, 1).value, "pelanggan": ws_d.cell(r, 2).value,
        "ditutup": ws_d.cell(r, 3).value, "tgl_bayar": d(ws_d.cell(r, 4).value),
        "tgl_catat": d(ws_d.cell(r, 5).value), "jumlah": ws_d.cell(r, 6).value,
    })
cek("199 pembayaran", len(bayar) == 199, f"n={len(bayar)}")
cek("no bayar unik BYR-001..BYR-199",
    [p["no_bayar"] for p in bayar] == [f"BYR-{i:03d}" for i in range(1, 200)],
    "penomoran tidak urut")
cek("Daftar Pembayaran terurut tanggal bayar",
    [p["tgl_bayar"] for p in bayar] == sorted(p["tgl_bayar"] for p in bayar),
    "urutan tidak kronologis")
cek("semua tanggal bayar + catat di November 2026",
    all(p["tgl_bayar"].month == 11 and p["tgl_catat"].month == 11 for p in bayar),
    "ada tanggal di luar November 2026")
cek("tgl catat >= tgl bayar", all(p["tgl_catat"] >= p["tgl_bayar"] for p in bayar),
    "ada catat sebelum bayar")
by_no = {f["no"]: f for f in faktur}
cek("semua faktur yang ditutup ada di Daftar Faktur",
    all(p["ditutup"] in by_no for p in bayar), "ada no faktur tidak dikenal")

# --- Simulasi independen dari file ---
by_pelanggan = {}
for f in faktur:
    by_pelanggan.setdefault(f["pelanggan"], []).append(f)
for lst in by_pelanggan.values():
    lst.sort(key=lambda f: (f["tgl_faktur"], f["no"]))

tertutup = set()
hitung = []
for p in bayar:
    terbuka = [f for f in by_pelanggan[p["pelanggan"]] if f["no"] not in tertutup]
    seharusnya = min(terbuka, key=lambda f: (f["tgl_faktur"], f["no"]))
    jeda = (p["tgl_catat"] - p["tgl_bayar"]).days
    cocok = "Ya" if seharusnya["no"] == p["ditutup"] else "Tidak"
    lapping = "Ya" if by_no[p["ditutup"]]["pelanggan"] != p["pelanggan"] else "Tidak"
    hitung.append({
        "no_bayar": p["no_bayar"], "pelanggan": p["pelanggan"],
        "jeda_hari": jeda, "faktur_seharusnya": seharusnya["no"],
        "faktur_ditutup": p["ditutup"], "cocok": cocok, "lapping": lapping,
        "nilai": p["jumlah"] if lapping == "Ya" else 0,
    })
    tertutup.add(p["ditutup"])

mh = {e["no_bayar"]: e for e in meta.get("pembayaran_harapan", [])}
cek("meta pembayaran_harapan 199 entri", len(mh) == 199, f"n={len(mh)}")
bad = []
for h in hitung:
    e = mh.get(h["no_bayar"], {})
    for k in ("pelanggan", "jeda_hari", "faktur_seharusnya", "faktur_ditutup",
              "cocok", "lapping", "nilai"):
        if e.get(k) != h[k]:
            bad.append((h["no_bayar"], k, e.get(k), h[k]))
cek("meta pembayaran_harapan = hitungan independen (199 x 7 kolom)", not bad,
    str(bad[:6]) + (f" ... total {len(bad)}" if len(bad) > 6 else ""))
n_lap = sum(1 for h in hitung if h["lapping"] == "Ya")
cek("tepat 11 lapping, 188 normal", n_lap == 11 and len(hitung) - n_lap == 188,
    f"lapping={n_lap}")
cek("jeda lapping 7-14 hari, jeda normal 0-2 hari",
    all(7 <= h["jeda_hari"] <= 14 for h in hitung if h["lapping"] == "Ya")
    and all(0 <= h["jeda_hari"] <= 2 for h in hitung if h["lapping"] == "Tidak"),
    "ada jeda di luar rentang")
cek("jumlah dibayar = jumlah faktur seharusnya (semua pembayaran)",
    all(p["jumlah"] == by_no[h["faktur_seharusnya"]]["jumlah"]
        for p, h in zip(bayar, hitung)),
    "ada jumlah tidak sama dengan faktur seharusnya")

# Rantai: berurutan tanggal; tiap lapping menutup faktur pelanggan sebelumnya
lap = [h for h in hitung if h["lapping"] == "Ya"]
lap_bayar = [p for p, h in zip(bayar, hitung) if h["lapping"] == "Ya"]
cek("rantai berurutan tanggal bayar",
    [p["tgl_bayar"] for p in lap_bayar] == sorted(p["tgl_bayar"] for p in lap_bayar),
    "rantai tidak berurutan")
rantai_pelanggan = [p["pelanggan"] for p in lap_bayar]
rantai_ditutup = [p["ditutup"] for p in lap_bayar]
cek("tiap lapping menutup faktur pelanggan sebelumnya dalam rantai",
    all(by_no[d]["pelanggan"] == rantai_pelanggan[i - 1]
        for i, d in enumerate(rantai_ditutup) if i > 0)
    and len(rantai_pelanggan) == 11,
    str(list(zip(rantai_pelanggan, rantai_ditutup))[:4]))
cek("jumlah 12 faktur rantai berbeda-beda",
    len({by_no[d]["jumlah"] for d in rantai_ditutup}
        | {by_no[lap[-1]["faktur_seharusnya"]]["jumlah"]}) == 12,
    "ada jumlah rantai yang sama")
cek("faktur pertama rantai (dicuri) = FK-001, Toko Berkah Jaya",
    lap[0]["faktur_ditutup"] == "FK-001"
    and by_no["FK-001"]["pelanggan"] == "Toko Berkah Jaya",
    f"{lap[0]['faktur_ditutup']}")

# Aturan (a): tepat 1 faktur Sudah yang pembayarannya tidak ada di buku
kunci = {(p["pelanggan"], p["tgl_bayar"]) for p in bayar}
dicuri = [f for f in faktur if (f["pelanggan"], f["tgl_bayar"]) not in kunci]
cek("tepat 1 faktur Sudah tanpa pembayaran dari pelanggannya di buku (= FK-001)",
    len(dicuri) == 1 and dicuri[0]["no"] == "FK-001", [f["no"] for f in dicuri])
# Aturan (b) harfiah: tepat 1 faktur tidak pernah ditutup pembayaran mana pun
tak_ditutup = [f for f in faktur if f["no"] not in {p["ditutup"] for p in bayar}]
cek("tepat 1 faktur tidak pernah ditutup pembayaran mana pun (= FK-120, terakhir rantai)",
    len(tak_ditutup) == 1 and tak_ditutup[0]["no"] == "FK-120",
    [f["no"] for f in tak_ditutup])

# Rekap
rek = meta.get("rekap_harapan", {})
cek("rekap jumlah_lapping = 11", rek.get("jumlah_lapping") == 11, str(rek.get("jumlah_lapping")))
cek("rekap total_digelapkan = jumlah FK-001",
    rek.get("total_digelapkan") == by_no["FK-001"]["jumlah"], str(rek.get("total_digelapkan")))
cek("rekap tanggal_awal = tgl bayar lapping pertama",
    rek.get("tanggal_awal") == lap_bayar[0]["tgl_bayar"].isoformat(), str(rek.get("tanggal_awal")))
cek("rekap tanggal_akhir = tgl bayar lapping terakhir",
    rek.get("tanggal_akhir") == lap_bayar[-1]["tgl_bayar"].isoformat(), str(rek.get("tanggal_akhir")))
cek("rekap pelanggan/faktur dicuri = Toko Berkah Jaya / FK-001",
    rek.get("pelanggan_dicuri") == "Toko Berkah Jaya" and rek.get("faktur_dicuri") == "FK-001",
    str({k: rek.get(k) for k in ("pelanggan_dicuri", "faktur_dicuri")}))
cek("total digelapkan BUKAN jumlah kolom G",
    rek.get("total_digelapkan") != sum(h["nilai"] for h in hitung),
    "total sama dengan jumlah kolom G")

# --- Sel jawaban kuning kosong ---
ws_a = wb["Analisis Lapping"]
cek("header Analisis Lapping", [ws_a.cell(4, c).value for c in range(1, 8)] ==
    ["No Bayar", "Jeda Hari (Bayar \u2192 Catat)", "Faktur yang Seharusnya Ditutup",
     "Faktur yang Ditutup menurut Buku", "Cocok?", "Lapping?", "Nilai (Rp)"],
    str([ws_a.cell(4, c).value for c in range(1, 8)]))
jawab_a = [(r, c) for r in range(5, 204) for c in (2, 3, 5, 6, 7)] + [(206 + i, 3) for i in range(6)]
cek("995 sel jawaban Analisis + 6 sel Rekap kuning kosong",
    len(jawab_a) == 1001 and all(ws_a.cell(r, c).value is None and is_yellow(ws_a.cell(r, c)) for r, c in jawab_a),
    f"n={len(jawab_a)}")
cek("No Bayar + Faktur Ditutup terisi di Analisis, urutan sama dengan Daftar Pembayaran",
    all(ws_a.cell(r, 1).value == bayar[r - 5]["no_bayar"]
        and ws_a.cell(r, 4).value == bayar[r - 5]["ditutup"] for r in range(5, 204)),
    "urutan/isi beda")
cek("label Rekap di A206:A211",
    [ws_a.cell(r, 1).value for r in range(206, 212)] ==
    ["Jumlah pembayaran lapping", "Total nilai diduga digelapkan (Rp)",
     "Tanggal awal pola lapping", "Tanggal akhir pola lapping",
     "Pelanggan yang uangnya diduga dicuri", "No faktur yang uangnya diduga dicuri"],
    str([ws_a.cell(r, 1).value for r in range(206, 212)]))
stray = []
for ws, jawab in ((ws_d, []), (ws_a, jawab_a)):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if ws is ws_d and c.row == 206:
                continue  # baris pemisah antara dua tabel
            if ws is ws_a and c.row == 204:
                continue  # baris pemisah sebelum Rekap
            if c.value is None and (c.row, c.column) not in jawab:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("tidak ada sel kosong lain di 2 sheet data", not stray, str(stray[:8]))

print(f"\nTOTAL X-09: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
