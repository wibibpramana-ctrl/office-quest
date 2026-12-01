#!/usr/bin/env python3
"""Verifikasi independen X-21 (Batch 4, Ekstra Sulit) — skrip builder.

Membaca .xlsx dari disk dan menghitung ulang SEMUA jawaban harapan dari
tabel detail mentah (bukan dari generator), lalu membandingkannya dengan
meta.json. Memeriksa juga: sel jawaban kuning kosong, sel kosong lain,
contoh rumus di Instruksi (parser kedalaman kurung + petik lurus +
tanpa koma desimal), dan identitas penutup + identitas pajak.

Jalankan: python3 .src/verifikasi-independen.py
Keluar 0 bila semua cek lulus.
"""
import json
import os
import re
import sys
from fractions import Fraction

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-21-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")
YELLOW = "FFF3B0"
BULAN = ["September 2026", "Oktober 2026", "November 2026"]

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
        batas = {"ROUND": {2}, "IF": {3}, "COUNTIF": {2}, "SUMIF": {2, 3},
                 "SUMIFS": {3, 4, 5, 6, 7, 8, 9}, "MIN": {1, 2, 3, 4, 5},
                 "MAX": {1, 2, 3, 4, 5}}
        if fn in batas and nargs not in batas[fn]:
            salah.append(f"{fn} punya {nargs} argumen (harusnya {sorted(batas[fn])}): ...{teks[max(0, m.start() - 10):k + 5]}...")
    return salah


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== X-21 verifikasi independen ==")
cek("3 sheet nama benar", wb.sheetnames == ["Instruksi", "Data Transaksi", "Rekonsiliasi"],
    str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul", ws_i["A1"].value == "X-21 — Rekonsiliasi Tiga Sumber: POS, Bank, dan Laporan Pajak",
    str(ws_i["A1"].value))
cek("subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT",
    str(ws_i["A2"].value))
cek("info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-21", "Ekstra Sulit", "Pak Bima", "Studi Kasus — Rekonsiliasi Besar",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)",
     "Skor ≥ 90",
     "Tantangan rekonsiliasi terbesar di katalog; memaksakan selisih menjadi nol dengan angka karangan justru menggagalkan tantangan ini."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode/tingkat/hadiah/skor", meta.get("kode_tantangan") == "X-21"
    and meta.get("tingkat") == "Ekstra Sulit" and meta.get("hadiah_koin") == 15000
    and meta.get("skor_minimum") == 90,
    str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("meta sheets/slug", meta.get("sheets") == ["Instruksi", "Data Transaksi", "Rekonsiliasi"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-21-office-quest", str(meta.get("sheets")))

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
cek("contoh rumus tanpa koma desimal (0.7% / 0.007, bukan 0,7% / 0,007)",
    "0,7%" not in teks_instruksi and "0,007" not in teks_instruksi and "1,5" not in teks_instruksi,
    "ada koma desimal di contoh rumus")

# ---- Baca tabel detail mentah ----
ds = wb["Data Transaksi"]
pos = []   # (bulan, metode, jumlah, status)
for r in range(14, 314):
    pos.append((ds.cell(r, 2).value, ds.cell(r, 4).value, ds.cell(r, 5).value, ds.cell(r, 6).value))
cek("Tabel POS 300 baris (100/bulan)", len(pos) == 300
    and all(sum(1 for p in pos if p[0] == b) == 100 for b in BULAN),
    f"n={len(pos)} per bulan={[sum(1 for p in pos if p[0] == b) for b in BULAN]}")
cek("semua jumlah POS kelipatan 1.000", all(p[2] % 1000 == 0 for p in pos),
    "ada jumlah POS bukan kelipatan 1.000")
cek("POS: metode hanya Tunai/QRIS/E-Wallet, status hanya Normal/Retur",
    {p[1] for p in pos} <= {"Tunai", "QRIS", "E-Wallet"} and {p[3] for p in pos} <= {"Normal", "Retur"},
    f"metode={ {p[1] for p in pos} } status={ {p[3] for p in pos} }")
cek("POS: Retur selalu Tunai dan jumlah POSITIF",
    all(p[1] == "Tunai" and p[2] > 0 for p in pos if p[3] == "Retur"),
    "ada Retur bukan Tunai / tidak positif")
cek("POS: No. Transaksi unik dan berurutan per bulan",
    len({ds.cell(r, 3).value for r in range(14, 314)}) == 300
    and ds.cell(14, 3).value == "POS-2026-09-001" and ds.cell(313, 3).value == "POS-2026-11-100",
    "nomor tidak unik/berurutan")

bank = []  # (bulan, keterangan, metode, jumlah, mdr, tgl_penjualan)
for r in range(317, 604):
    bank.append((ds.cell(r, 2).value, ds.cell(r, 3).value, ds.cell(r, 4).value,
                 ds.cell(r, 5).value, ds.cell(r, 6).value, ds.cell(r, 7).value))
cek("Tabel Bank 287 baris", len(bank) == 287, f"n={len(bank)}")
cek("Bank: MDR hanya pada settlement non-tunai, Tunai MDR 0",
    all(b[4] == 0 for b in bank if b[2] == "Tunai")
    and all(b[4] > 0 for b in bank if b[2] in ("QRIS", "E-Wallet")),
    "ada MDR di Tunai / MDR 0 di non-tunai")
cek("Bank: MDR QRIS = 0.7% x (Jumlah + MDR) persis, E-Wallet = 1.5%",
    all(Fraction(str(b[4])) == Fraction(7, 1000) * (b[3] + b[4]) for b in bank if b[2] == "QRIS")
    and all(Fraction(str(b[4])) == Fraction(15, 1000) * (b[3] + b[4]) for b in bank if b[2] == "E-Wallet"),
    "ada MDR yang tidak sama dengan tarif x settlement kotor")
cek("Bank: settlement non-tunai selalu H+1 (Tanggal Penjualan = Tanggal - 1 hari)",
    all((b[5] is not None and (ds.cell(317 + i, 1).value - b[5]).days == 1)
        for i, b in enumerate(bank) if b[2] in ("QRIS", "E-Wallet")),
    "ada settlement bukan H+1")
cek("Bank: setoran Tunai selalu Tanggal Penjualan = Tanggal",
    all(b[5] == ds.cell(317 + i, 1).value for i, b in enumerate(bank) if b[2] == "Tunai"),
    "ada setoran Tunai tanggal penjualannya beda")

pajak = {ds.cell(r, 1).value: ds.cell(r, 2).value for r in range(607, 610)}
cek("Tabel Pajak 3 baris, bulan lengkap", set(pajak) == set(BULAN), str(set(pajak)))
item = [(ds.cell(r, 2).value, ds.cell(r, 3).value, ds.cell(r, 4).value) for r in range(613, 628)]
cek("Tabel Item 15 baris (9 Kesalahan Kasir + 6 Tak Terjelaskan)", len(item) == 15
    and sum(1 for i in item if i[1] == "Kesalahan Kasir") == 9
    and sum(1 for i in item if i[1] == "Tak Terjelaskan") == 6,
    f"n={len(item)} KK={sum(1 for i in item if i[1] == 'Kesalahan Kasir')} TT={sum(1 for i in item if i[1] == 'Tak Terjelaskan')}")
cek("Tabel Item: semua jumlah > 0", all(i[2] > 0 for i in item), "ada jumlah item <= 0")

# ---- Simulasi independen per bulan ----
hitung = {}
for b in BULAN:
    p = sum(x[2] for x in pos if x[0] == b)
    bk = sum(x[3] for x in bank if x[0] == b)
    pj = pajak[b]
    retur = sum(x[2] for x in pos if x[0] == b and x[3] == "Retur")
    qris_pos = sum(x[2] for x in pos if x[0] == b and x[1] == "QRIS")
    ew_pos = sum(x[2] for x in pos if x[0] == b and x[1] == "E-Wallet")
    qris_kotor = sum(x[3] + x[4] for x in bank if x[0] == b and x[2] == "QRIS")
    ew_kotor = sum(x[3] + x[4] for x in bank if x[0] == b and x[2] == "E-Wallet")
    belum = (qris_pos + ew_pos) - (qris_kotor + ew_kotor)
    mdr = sum(x[4] for x in bank if x[0] == b)
    kk = sum(x[2] for x in item if x[0] == b and x[1] == "Kesalahan Kasir")
    tt = sum(x[2] for x in item if x[0] == b and x[1] == "Tak Terjelaskan")
    hitung[b] = {"pos": p, "bank": bk, "pajak": pj, "selisih_pos_bank": p - bk,
                 "selisih_pos_pajak": p - pj, "belum_settle": belum, "retur": retur,
                 "mdr": mdr, "kesalahan_kasir": kk, "tak_terjelaskan": tt,
                 "bank_diharapkan": p - belum - retur - mdr - kk,
                 "sisa_tak_terjelaskan": (p - belum - retur - mdr - kk) - bk}

cek("total POS 3 bulan 1.500.000.000-2.500.000.000",
    1_500_000_000 <= sum(h["pos"] for h in hitung.values()) <= 2_500_000_000,
    str(sum(h["pos"] for h in hitung.values())))
cek("total POS per bulan berbeda-beda", len({h["pos"] for h in hitung.values()}) == 3,
    str([h["pos"] for h in hitung.values()]))
cek("kelima kategori > 0 di setiap bulan",
    all(h[k] > 0 for h in hitung.values() for k in
        ("belum_settle", "retur", "mdr", "kesalahan_kasir", "tak_terjelaskan")),
    str({b: {k: h[k] for k in ("belum_settle", "retur", "mdr", "kesalahan_kasir", "tak_terjelaskan")}
         for b, h in hitung.items()}))
cek("tak terjelaskan > 0 di ketiga bulan", all(h["tak_terjelaskan"] > 0 for h in hitung.values()),
    str({b: h["tak_terjelaskan"] for b, h in hitung.items()}))
cek("IDENTITAS PENUTUP: POS - Bank = BelumSettle + Retur + MDR + KK + TT (3 bulan)",
    all(h["selisih_pos_bank"] == h["belum_settle"] + h["retur"] + h["mdr"]
        + h["kesalahan_kasir"] + h["tak_terjelaskan"] for h in hitung.values()),
    str({b: (h["selisih_pos_bank"], h["belum_settle"] + h["retur"] + h["mdr"] + h["kesalahan_kasir"] + h["tak_terjelaskan"])
         for b, h in hitung.items()}))
cek("IDENTITAS PAJAK: POS - Pajak = Retur + Tak Terjelaskan (3 bulan)",
    all(h["selisih_pos_pajak"] == h["retur"] + h["tak_terjelaskan"] for h in hitung.values()),
    str({b: (h["selisih_pos_pajak"], h["retur"] + h["tak_terjelaskan"]) for b, h in hitung.items()}))
cek("IDENTITAS PENUTUP: Sisa = Tak Terjelaskan (3 bulan)",
    all(h["sisa_tak_terjelaskan"] == h["tak_terjelaskan"] for h in hitung.values()),
    str({b: (h["sisa_tak_terjelaskan"], h["tak_terjelaskan"]) for b, h in hitung.items()}))
cek("Belum Settle = non-tunai hari terakhir bulan - non-tunai hari terakhir bulan lalu",
    hitung["September 2026"]["belum_settle"] == 3_700_000
    and hitung["Oktober 2026"]["belum_settle"] == 2_300_000
    and hitung["November 2026"]["belum_settle"] == 3_000_000,
    str({b: h["belum_settle"] for b, h in hitung.items()}))

# ---- meta.json = simulasi independen ----
bm = {e["bulan"]: e for e in meta.get("bulanan_harapan", [])}
km = {e["bulan"]: e for e in meta.get("klasifikasi_harapan", [])}
rm = {e["bulan"]: e for e in meta.get("rekap_harapan", [])}
bad = []
for b in BULAN:
    h = hitung[b]
    e, k, r = bm.get(b, {}), km.get(b, {}), rm.get(b, {})
    if e.get("pos") != h["pos"] or e.get("bank") != h["bank"] or e.get("pajak") != h["pajak"] \
            or e.get("selisih_pos_bank") != h["selisih_pos_bank"] \
            or e.get("selisih_pos_pajak") != h["selisih_pos_pajak"]:
        bad.append((b, "bulanan", e, h))
    if k.get("belum_settle") != h["belum_settle"] or k.get("retur") != h["retur"] \
            or k.get("mdr") != h["mdr"] or k.get("kesalahan_kasir") != h["kesalahan_kasir"] \
            or k.get("tak_terjelaskan") != h["tak_terjelaskan"]:
        bad.append((b, "klasifikasi", k, h))
    if r.get("bank_diharapkan") != h["bank_diharapkan"] \
            or r.get("sisa_tak_terjelaskan") != h["sisa_tak_terjelaskan"]:
        bad.append((b, "rekap", r, h))
cek("meta bulanan/klasifikasi/rekap = simulasi independen (3 bulan)", not bad, str(bad[:3]))
cek("meta jumlah_pos/jumlah_bank/jumlah_item",
    meta.get("jumlah_pos") == 300 and meta.get("jumlah_bank") == 287 and meta.get("jumlah_item") == 15,
    str({k: meta.get(k) for k in ("jumlah_pos", "jumlah_bank", "jumlah_item")}))
cek("meta total_pos/total_bank/total_pajak = hitungan",
    meta.get("total_pos") == sum(h["pos"] for h in hitung.values())
    and meta.get("total_bank") == sum(h["bank"] for h in hitung.values())
    and meta.get("total_pajak") == sum(h["pajak"] for h in hitung.values()),
    str({k: meta.get(k) for k in ("total_pos", "total_bank", "total_pajak")}))
cek("meta mdr_qris/mdr_ewallet", meta.get("mdr_qris") == 0.007 and meta.get("mdr_ewallet") == 0.015,
    str({k: meta.get(k) for k in ("mdr_qris", "mdr_ewallet")}))

# ---- Sel jawaban kuning kosong di Rekonsiliasi ----
rs = wb["Rekonsiliasi"]
jawab = [(r, c) for r in (7, 8, 9) for c in (2, 3, 5, 6)]           # Blok 1: POS, Bank, Selisih x2
jawab += [(r, c) for r in (13, 14, 15) for c in (2, 3, 4, 5, 6)]     # Blok 2: 5 kategori
jawab += [(r, c) for r in (19, 20, 21) for c in (2, 3, 4, 5, 6, 7, 9)]  # Blok 3: 7 jawaban
cek("48 sel jawaban kuning kosong (12 + 15 + 21)",
    len(jawab) == 48 and all(rs.cell(r, c).value is None and is_yellow(rs.cell(r, c)) for r, c in jawab),
    f"n={len(jawab)}")
cek("Blok 1: Bulan TERISI (September/Oktober/November 2026)",
    [rs.cell(r, 1).value for r in (7, 8, 9)] == BULAN,
    str([rs.cell(r, 1).value for r in (7, 8, 9)]))
cek("Blok 1: Pajak TERISI = Tabel Pajak (D4)",
    [rs.cell(r, 4).value for r in (7, 8, 9)] == [pajak[b] for b in BULAN],
    str([rs.cell(r, 4).value for r in (7, 8, 9)]))
cek("Blok 2/3: Bulan TERISI",
    [rs.cell(r, 1).value for r in (13, 14, 15)] == BULAN
    and [rs.cell(r, 1).value for r in (19, 20, 21)] == BULAN,
    "label bulan Blok 2/3 tidak lengkap")
cek("Blok 3: Bank Aktual TERISI = Bank per bulan",
    [rs.cell(r, 8).value for r in (19, 20, 21)] == [hitung[b]["bank"] for b in BULAN],
    str([rs.cell(r, 8).value for r in (19, 20, 21)]))
stray = []
# Baris pemisah kosong yang disengaja (dicek dari file, bukan asumsi):
# Instruksi 3/11/15/25; Data 4/11/314/604/610; Rekonsiliasi 4/10/16.
pemisah = {"Instruksi": {3, 11, 15, 25}, "Data Transaksi": {4, 11, 314, 604, 610},
           "Rekonsiliasi": {4, 10, 16}}
for ws, jawab_ws in ((ws_i, []), (ds, []), (rs, jawab)):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if c.row in pemisah[ws.title]:
                continue
            if c.value is None and (c.row, c.column) not in jawab_ws:
                stray.append(f"{ws.title}!{c.coordinate}")
cek("tidak ada sel kosong lain (di luar baris pemisah + 48 jawaban)", not stray, str(stray[:8]))

print(f"\nTOTAL X-21: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
