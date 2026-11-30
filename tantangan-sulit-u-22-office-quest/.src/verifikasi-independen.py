#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-22 Office Quest.

Membaca .xlsx dari disk dan menghitung ulang jawaban harapan dengan
Fraction — TIDAK mengimpor generate.py, TIDAK menyalin dari generator.
Membandingkan dengan meta.json dan memeriksa semua syarat rancangan.
"""
import datetime
import json
import os
from fractions import Fraction
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-22-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

D = datetime.date
checks = []


def cek(nama, ok, detail=""):
    checks.append((nama, bool(ok), detail))
    print(("LULUS " if ok else "GAGAL ") + nama + (f" — {detail}" if detail else ""))


wb = load_workbook(XLSX, data_only=False)
meta = json.load(open(META, encoding="utf-8"))

# --- 1. Struktur file ---
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Rekonsiliasi"], str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-22 — Rekonsiliasi Tiga Kanal Pembayaran Kedai Kopi", str(ws["A1"].value))
cek("subjudul Instruksi", ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT", str(ws["A2"].value))
cek("subjudul tanpa kata Contoh", "Contoh" not in str(ws["A2"].value))
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek("info Kode", info.get("Kode tantangan") == "U-22", str(info.get("Kode tantangan")))
cek("info Tingkat", info.get("Tingkat") == "Sulit")
cek("info Pemberi", info.get("Pemberi") == "Miko")
cek("info Jenis", info.get("Jenis") == "Audit — studi kasus F&B", str(info.get("Jenis")))
cek("info Hadiah", info.get("Hadiah") == "10.000 koin  (tanpa XP — XP hanya dari tugas harian)", str(info.get("Hadiah")))
cek("info Syarat lulus", info.get("Syarat lulus") == "Skor ≥ 80", str(info.get("Syarat lulus")))
cek("info Perkiraan", info.get("Perkiraan") == "Tidak semua selisih adalah kesalahan — pemain harus bisa membedakannya.")

# --- 2. Contoh rumus di Instruksi: ada persis + petik lurus ---
teks_instruksi = "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
contoh_rumus = [
    '=SUMIFS($D$5:$D$204,$C$5:$C$204,"Tunai",$E$5:$E$204,"Berhasil",$B$5:$B$204,$A208)',
    "=C208-B208",
    '=SUMIFS($G$5:$G$204,$C$5:$C$204,"QRIS",$E$5:$E$204,"Berhasil",$B$5:$B$204,$A209-1)',
    "=F209-E209",
    '=SUMIFS($G$5:$G$204,$C$5:$C$204,"E-Wallet",$E$5:$E$204,"Berhasil",$B$5:$B$204,$A208)',
    "=I208-H208",
    "=D208+G208+J208",
    '=IF(K208=0,"Wajar","Selidiki")',
]
for i, r in enumerate(contoh_rumus, 1):
    cek(f"contoh rumus {i} ada persis", r in teks_instruksi, r)
# Petik keriting di dalam contoh rumus = cacat M-18. Cari di sekitar "=" yang
# diawali petik keriting: ambil semua potongan yang diawali "=" sampai spasi.
import re
for m in re.finditer(r"=[^\s]*", teks_instruksi):
    frag = m.group(0)
    cek(f"rumus tanpa petik keriting: {frag[:40]}", "“" not in frag and "”" not in frag)

# --- 3. Sheet Rekonsiliasi: tabel transaksi ---
ds = wb["Rekonsiliasi"]
cek("header transaksi persis",
    [ds.cell(row=4, column=c).value for c in range(1, 8)] ==
    ["No Transaksi", "Tanggal", "Kanal", "Jumlah (Rp)", "Status",
     "Biaya MDR (Rp)", "Settlement (Rp)"])
rows = []
for r in range(5, 205):
    rows.append({
        "no": ds.cell(row=r, column=1).value,
        "tanggal": ds.cell(row=r, column=2).value,
        "kanal": ds.cell(row=r, column=3).value,
        "jumlah": ds.cell(row=r, column=4).value,
        "status": ds.cell(row=r, column=5).value,
        "mdr": ds.cell(row=r, column=6).value,
        "settlement": ds.cell(row=r, column=7).value,
    })
cek("tepat 200 baris transaksi", len(rows) == 200, str(len(rows)))
cek("No TRX-001..TRX-200 urut", [t["no"] for t in rows] == [f"TRX-{i:03d}" for i in range(1, 201)])
DAYS = [D(2026, 11, d) for d in range(23, 30)]
cek("tanggal nilai date 23-29 Nov 2026",
    all(isinstance(t["tanggal"], datetime.datetime) and
        D(t["tanggal"].year, t["tanggal"].month, t["tanggal"].day) in DAYS
        for t in rows))
cek("tiap hari minimal 20 transaksi",
    all(sum(1 for t in rows if D(t["tanggal"].year, t["tanggal"].month, t["tanggal"].day) == d) >= 20
        for d in DAYS),
    str({str(d): sum(1 for t in rows if D(t["tanggal"].year, t["tanggal"].month, t["tanggal"].day) == d) for d in DAYS}))
cek("kanal hanya Tunai/QRIS/E-Wallet",
    {t["kanal"] for t in rows} <= {"Tunai", "QRIS", "E-Wallet"},
    str({t["kanal"] for t in rows}))
cek("status hanya Berhasil/Batal",
    {t["status"] for t in rows} <= {"Berhasil", "Batal"},
    str({t["status"] for t in rows}))
cek("jumlah kelipatan 1.000 dan >= 10.000",
    all(isinstance(t["jumlah"], int) and t["jumlah"] % 1000 == 0 and t["jumlah"] >= 10000
        for t in rows))
cek("MDR 0 untuk Tunai", all(t["mdr"] == 0 for t in rows if t["kanal"] == "Tunai"))
cek("MDR 0 untuk Batal", all(t["mdr"] == 0 for t in rows if t["status"] == "Batal"))
cek("MDR QRIS = 0,7% x Jumlah (bulat)",
    all(t["mdr"] == int(Fraction(7, 1000) * t["jumlah"])
        for t in rows if t["kanal"] == "QRIS" and t["status"] == "Berhasil"))
cek("MDR E-Wallet = 1,5% x Jumlah (bulat)",
    all(t["mdr"] == int(Fraction(15, 1000) * t["jumlah"])
        for t in rows if t["kanal"] == "E-Wallet" and t["status"] == "Berhasil"))
cek("Settlement Tunai = Jumlah",
    all(t["settlement"] == t["jumlah"] for t in rows if t["kanal"] == "Tunai" and t["status"] == "Berhasil"))
cek("Settlement QRIS/E-Wallet = Jumlah - MDR",
    all(t["settlement"] == t["jumlah"] - t["mdr"]
        for t in rows if t["kanal"] in ("QRIS", "E-Wallet") and t["status"] == "Berhasil"))
cek("Settlement Batal = 0",
    all(t["settlement"] == 0 for t in rows if t["status"] == "Batal"))
n_batal = sum(1 for t in rows if t["status"] == "Batal")
cek("minimal 10 transaksi Batal", n_batal >= 10, f"Batal = {n_batal}")
cek("Batal di semua 3 kanal",
    {t["kanal"] for t in rows if t["status"] == "Batal"} == {"Tunai", "QRIS", "E-Wallet"})
cek("Batal di minimal 3 hari",
    len({D(t["tanggal"].year, t["tanggal"].month, t["tanggal"].day)
         for t in rows if t["status"] == "Batal"}) >= 3)

# --- 4. Blok Rekonsiliasi Harian ---
cek("heading Rekap", ds.cell(row=206, column=1).value == "Rekonsiliasi Harian — 23–29 November 2026",
    str(ds.cell(row=206, column=1).value))
cek("header Rekap persis",
    [ds.cell(row=207, column=c).value for c in range(1, 13)] ==
    ["Tanggal", "Tunai Diharapkan (Rp)", "Tunai Aktual (Rp)", "Selisih Tunai (Rp)",
     "QRIS Diharapkan (Rp)", "QRIS Aktual (Rp)", "Selisih QRIS (Rp)",
     "E-Wallet Diharapkan (Rp)", "E-Wallet Aktual (Rp)", "Selisih E-Wallet (Rp)",
     "Selisih Bersih (Rp)", "Status"])
KUNING = {2, 4, 5, 7, 8, 10, 11, 12}
TERISI = {3: "tunai_aktual", 6: "qris_aktual", 9: "ewallet_aktual"}
yellow = []
for r in range(208, 215):
    for c in range(1, 13):
        cell = ds.cell(row=r, column=c)
        if cell.fill.fgColor.rgb == "00FFF3B0":
            yellow.append((r, c))
cek("56 sel jawaban kuning", len(yellow) == 56, f"kuning = {len(yellow)}")
cek("sel kuning tepat di kolom jawaban",
    {(r, c) for r, c in yellow} == {(r, c) for r in range(208, 215) for c in KUNING})
cek("sel kuning semuanya kosong",
    all(ds.cell(row=r, column=c).value is None for r, c in yellow))
cek("Tanggal Rekap urut 23-29 Nov",
    [D(ds.cell(row=r, column=1).value.year, ds.cell(row=r, column=1).value.month,
       ds.cell(row=r, column=1).value.day) for r in range(208, 215)] == DAYS)
cek("kolom Aktual terisi semua",
    all(ds.cell(row=r, column=c).value is not None
        for r in range(208, 215) for c in (3, 6, 9)))

# --- 5. Hitung ulang independen dari data transaksi ---
def tgl(t):
    return D(t["tanggal"].year, t["tanggal"].month, t["tanggal"].day)

def ssum(day, kanal, kolom):
    return sum(t[kolom] for t in rows
               if tgl(t) == day and t["kanal"] == kanal and t["status"] == "Berhasil")

hari_itung = []
for i, day in enumerate(DAYS):
    tunai_d = ssum(day, "Tunai", "jumlah")
    qris_d = 0 if i == 0 else ssum(DAYS[i - 1], "QRIS", "settlement")
    ew_d = ssum(day, "E-Wallet", "settlement")
    tunai_a = ds.cell(row=208 + i, column=3).value
    qris_a = ds.cell(row=208 + i, column=6).value
    ew_a = ds.cell(row=208 + i, column=9).value
    hari_itung.append({
        "tanggal": day.isoformat(),
        "tunai_diharapkan": tunai_d, "tunai_aktual": tunai_a,
        "selisih_tunai": tunai_a - tunai_d,
        "qris_diharapkan": qris_d, "qris_aktual": qris_a,
        "selisih_qris": qris_a - qris_d,
        "ewallet_diharapkan": ew_d, "ewallet_aktual": ew_a,
        "selisih_ewallet": ew_a - ew_d,
        "selisih_bersih": (tunai_a - tunai_d) + (qris_a - qris_d) + (ew_a - ew_d),
        "status": "Wajar" if (tunai_a - tunai_d) + (qris_a - qris_d) + (ew_a - ew_d) == 0 else "Selidiki",
    })
cek("hari_harapan meta == hitungan independen",
    meta["hari_harapan"] == hari_itung)
if meta["hari_harapan"] != hari_itung:
    for a, b in zip(meta["hari_harapan"], hari_itung):
        if a != b:
            print("  meta :", a)
            print("  hitung:", b)
cek("minimal 5 hari selisih bersih 0",
    sum(1 for h in hari_itung if h["selisih_bersih"] == 0) >= 5,
    f"wajar = {sum(1 for h in hari_itung if h['selisih_bersih'] == 0)}")
cek("tepat 2 hari selisih bersih != 0",
    sum(1 for h in hari_itung if h["selisih_bersih"] != 0) == 2)
cek("hari_selidiki meta benar",
    meta["hari_selidiki"] == [h["tanggal"] for h in hari_itung if h["status"] == "Selidiki"],
    str(meta["hari_selidiki"]))
cek("total_selisih_bersih meta benar",
    meta["total_selisih_bersih"] == sum(h["selisih_bersih"] for h in hari_itung),
    str(meta["total_selisih_bersih"]))
cek("semua selisih bersih kelipatan 1.000",
    all(h["selisih_bersih"] % 1000 == 0 for h in hari_itung))
cek("hari pertama QRIS Diharapkan = 0", hari_itung[0]["qris_diharapkan"] == 0)
cek("hari ke-7 QRIS Diharapkan != 0", hari_itung[6]["qris_diharapkan"] != 0,
    str(hari_itung[6]["qris_diharapkan"]))
# Jebakan Batal: hitung Tunai Diharapkan TANPA saring Status (Batal ikut).
ada_jebakan = False
for h in hari_itung:
    if h["selisih_bersih"] != 0:
        continue
    day = D.fromisoformat(h["tanggal"])
    batal_tunai = sum(t["jumlah"] for t in rows
                      if tgl(t) == day and t["kanal"] == "Tunai" and t["status"] == "Batal")
    bersih_naif = (h["tunai_aktual"] - (h["tunai_diharapkan"] + batal_tunai)) \
        + h["selisih_qris"] + h["selisih_ewallet"]
    if batal_tunai > 0 and bersih_naif != 0:
        ada_jebakan = True
        cek("jebakan Batal mengubah hari Wajar (naif != 0)", True,
            f"{h['tanggal']}: Batal Tunai {batal_tunai}, bersih naif {bersih_naif}")
        break
if not ada_jebakan:
    cek("jebakan Batal mengubah hari Wajar (naif != 0)", False, "tidak ada hari yang berubah")

# --- 6. Meta + template ---
cek("meta kode/tingkat/hadiah/skor",
    meta["kode_tantangan"] == "U-22" and meta["tingkat"] == "Sulit"
    and meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 80)
cek("meta sheets/slug", meta["sheets"] == ["Instruksi", "Rekonsiliasi"]
    and meta["slug"] == "tantangan-sulit-u-22-office-quest")
cek("meta jumlah_transaksi/batal",
    meta["jumlah_transaksi"] == 200 and meta["jumlah_batal"] == 14)
n_formula = 0
for wsn in wb.sheetnames:
    for row in wb[wsn].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_formula += 1
cek("0 rumus terisi di template", n_formula == 0, f"rumus = {n_formula}")
# Tidak ada sel kosong lain di dalam blok yang terisi:
# - transaksi: A-G baris 5-204 semua terisi
cek("transaksi A-G baris 5-204 semua terisi",
    all(ds.cell(row=r, column=c).value is not None
        for r in range(5, 205) for c in range(1, 8)))
# - rekap: A-L baris 208-214 semua terisi kecuali 56 sel kuning
cek("rekap A-L baris 208-214 terisi kecuali sel kuning",
    all(ds.cell(row=r, column=c).value is not None
        for r in range(208, 215) for c in range(1, 13) if c not in KUNING))

gagal = [n for n, ok, _ in checks if not ok]
print(f"\n{len(checks) - len(gagal)}/{len(checks)} cek lolos"
      + (f"; GAGAL: {gagal}" if gagal else ""))
raise SystemExit(1 if gagal else 0)
