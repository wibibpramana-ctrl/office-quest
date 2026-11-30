#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-11 Office Quest.

Membaca .xlsx dari disk, menghitung ulang SEMUA jawaban dari data di file
(tanpa memakai generator), lalu membandingkan dengan meta.json.
Jebakan cek yang dihindari (pelajaran batch sebelumnya):
- sel pasangan merge dihitung kosong oleh openpyxl -> kecualikan sel yang
  menjadi bagian merge (bukan sel kiri atas).
- tanggal openpyxl adalah datetime, bukan date -> bandingkan via .date().
- sel jawaban kuning memang sengaja kosong -> cek kuning+kosong terpisah,
  jangan tuduh sebagai sel kosong liar.
"""
import datetime
import json
import os
from collections import Counter
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-11-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

CHECKS = []


def cek(nama, ok, detail=""):
    CHECKS.append((nama, bool(ok), detail))
    print(("LOLOS  " if ok else "GAGAL  ") + nama + (f" — {detail}" if detail else ""))


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

# ---------- 1. Struktur ----------
cek("tepat 4 sheet", wb.sheetnames == ["Instruksi", "Mutasi Bank", "Buku Kas", "Rekonsiliasi Bank"],
    str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-11 — Rekonsiliasi Bank vs Kas Perusahaan Distributor")
cek("subjudul Status: DRAFT, tanpa kata Contoh",
    ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
    and "Contoh" not in ws["A2"].value)
info = [(ws.cell(row=r, column=1).value, ws.cell(row=r, column=3).value) for r in range(4, 11)]
cek("7 baris info persis", info == [
    ("Kode tantangan", "U-11"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Audit — studi kasus distributor"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Rekonsiliasi bank adalah pekerjaan bulanan nyata di hampir semua perusahaan."),
], str(info))

# Contoh rumus: petik lurus di dalam rumus (petik keriting hanya di prosa).
teks_instruksi = "\n".join(str(ws.cell(row=r, column=1).value or "")
                            for r in range(1, ws.max_row + 1))
import re
rumus_contoh = re.findall(r"=SUMIF\(.*?\)|=[A-Z]\d+(?:[-+][A-Z]\d+)+",
                          teks_instruksi)
cek("contoh rumus ada 8", len(rumus_contoh) == 8, f"dapat {len(rumus_contoh)}: {rumus_contoh}")
cek("semua contoh rumus tanpa petik keriting",
    all("“" not in m and "”" not in m for m in rumus_contoh))
for wajib in ['=SUMIF(E5:E21,"Setoran dalam perjalanan",D5:D21)',
              '=SUMIF(E5:E21,"Cek belum cair",D5:D21)',
              '=SUMIF(E5:E21,"Bunga",D5:D21)',
              '=SUMIF(E5:E21,"Biaya admin",D5:D21)',
              '=SUMIF(E5:E21,"Kesalahan catat",D5:D21)',
              "=E25+E26-E27", "=E30+E31-E32+E33", "=E28-E34"]:
    cek(f"contoh rumus ada: {wajib}", wajib in teks_instruksi)
cek("Instruksi menyebut jumlah tiap kategori",
    "5 setoran dalam perjalanan, 4 cek belum cair, 3 biaya admin, 2 bunga, dan 3 kesalahan catat"
    in teks_instruksi)

# ---------- 2. Sheet sumber ----------
def baca_sumber(nama):
    s = wb[nama]
    header = [s.cell(row=4, column=c).value for c in range(1, 5)]
    rows = []
    for r in range(5, s.max_row + 1):
        no = s.cell(row=r, column=1).value
        tgl = s.cell(row=r, column=2).value
        ket = s.cell(row=r, column=3).value
        jml = s.cell(row=r, column=4).value
        rows.append((no, tgl, ket, jml))
    return s, header, rows

mb, h_mb, BANK = baca_sumber("Mutasi Bank")
bk, h_bk, BUKU = baca_sumber("Buku Kas")
cek("header Mutasi Bank persis", h_mb == ["No", "Tanggal", "Keterangan", "Jumlah (Rp)"], str(h_mb))
cek("header Buku Kas persis", h_bk == ["No", "Tanggal", "Keterangan", "Jumlah (Rp)"], str(h_bk))
cek("Mutasi Bank tepat 123 baris", len(BANK) == 123, str(len(BANK)))
cek("Buku Kas tepat 127 baris", len(BUKU) == 127, str(len(BUKU)))
cek("total 250 baris sumber", len(BANK) + len(BUKU) == 250)
for nama, rows in (("Mutasi Bank", BANK), ("Buku Kas", BUKU)):
    cek(f"{nama}: No urut 1..{len(rows)}", [r[0] for r in rows] == list(range(1, len(rows) + 1)))
    cek(f"{nama}: semua Tanggal datetime Nov 2026",
        all(isinstance(r[1], datetime.datetime) and r[1].year == 2026 and r[1].month == 11
            for r in rows))
    cek(f"{nama}: semua Jumlah int kelipatan 1.000",
        all(isinstance(r[3], int) and r[3] % 1000 == 0 for r in rows))
    cek(f"{nama}: semua Jumlah UNIK", len({r[3] for r in rows}) == len(rows))
    cek(f"{nama}: tidak ada sel kosong di data",
        all(v is not None and v != "" for r in rows for v in r))

bank_set = {(r[1].date(), r[2], r[3]) for r in BANK}
buku_set = {(r[1].date(), r[2], r[3]) for r in BUKU}
sama = bank_set & buku_set
cek("tepat 115 triple sama persis di kedua sheet", len(sama) == 115, str(len(sama)))
# Kesalahan catat: (tanggal, keterangan) sama di kedua sheet, jumlah berbeda.
bank_pk = {(r[1].date(), r[2]): r[3] for r in BANK}
buku_pk = {(r[1].date(), r[2]): r[3] for r in BUKU}
beda = {k: (bank_pk[k], buku_pk[k]) for k in bank_pk.keys() & buku_pk.keys()
        if bank_pk[k] != buku_pk[k]}
cek("tepat 3 kesalahan catat (jumlah berbeda)", len(beda) == 3, str(beda))
cek("pasangan kesalahan catat sesuai rancangan",
    beda == {(datetime.date(2026, 11, 12), "Setoran Toko Berkah Jaya"): (1520000, 1250000),
             (datetime.date(2026, 11, 18), "Setoran Toko Sinar Abadi"): (860000, 680000),
             (datetime.date(2026, 11, 24), "Setoran Toko Maju Bersama"): (445000, 544000)},
    str(beda))
# Hanya di satu sisi.
hanya_bank = bank_set - buku_set
hanya_buku = buku_set - bank_set
# Hanya-bank = 3 kesalahan sisi bank + 3 biaya + 2 bunga = 8; hanya-buku = 3 sisi buku + 5 + 4 = 12.
cek("hanya di Mutasi Bank: 8 baris (3 kesalahan + 3 biaya + 2 bunga)",
    len(hanya_bank) == 8, str(len(hanya_bank)))
cek("hanya di Buku Kas: 12 baris (3 kesalahan + 5 setoran + 4 cek)",
    len(hanya_buku) == 12, str(len(hanya_buku)))
setoran = [r for r in BUKU if r[2].startswith("Setoran Toko") and r[1].day >= 28
           and (r[1].date(), r[2], r[3]) in hanya_buku]
cek("5 setoran dalam perjalanan hanya di Buku Kas, tanggal 28-30 Nov",
    len(setoran) == 5 and all(28 <= r[1].day <= 30 for r in setoran), str(len(setoran)))
cek_belum = [r for r in BUKU if r[2].startswith("Cek keluar")]
cek("4 cek belum cair hanya di Buku Kas",
    len(cek_belum) == 4 and all((r[1].date(), r[2], r[3]) in hanya_buku for r in cek_belum))
biaya = [r for r in BANK if r[2].startswith("Biaya admin bank")]
cek("3 biaya admin hanya di Mutasi Bank",
    len(biaya) == 3 and all((r[1].date(), r[2], r[3]) in hanya_bank for r in biaya))
bunga = [r for r in BANK if r[2].startswith("Bunga bank")]
cek("2 bunga hanya di Mutasi Bank",
    len(bunga) == 2 and all((r[1].date(), r[2], r[3]) in hanya_bank for r in bunga))

# ---------- 3. Sheet Rekonsiliasi ----------
rk = wb["Rekonsiliasi Bank"]
cek("header Rekonsiliasi persis",
    [rk.cell(row=4, column=c).value for c in range(1, 6)]
    == ["No", "Tanggal", "Keterangan", "Jumlah (Rp)", "Klasifikasi"])
sel = []
for r in range(5, 22):
    sel.append((rk.cell(row=r, column=1).value,
                rk.cell(row=r, column=2).value,
                rk.cell(row=r, column=3).value,
                rk.cell(row=r, column=4).value,
                rk.cell(row=r, column=5).value))
cek("Daftar Selisih tepat 17 baris", len(sel) == 17)
cek("Daftar Selisih: No urut 1..17", [s[0] for s in sel] == list(range(1, 18)))
cek("Daftar Selisih: Tanggal/Keterangan/Jumlah terisi",
    all(s[1] is not None and s[2] and s[3] is not None for s in sel))
cek("Daftar Selisih: kolom Klasifikasi kosong + kuning",
    all(s[4] is None and rk.cell(row=r, column=5).fill.fgColor.rgb == "00FFF3B0"
        for r, s in zip(range(5, 22), sel)))
cek("Daftar Selisih: tidak dikelompokkan per kategori (urutan acak)",
    sum(1 for a, b in zip(
        [h["klasifikasi"] for h in meta["selisih_harapan"]],
        [h["klasifikasi"] for h in meta["selisih_harapan"]][1:]) if a != b) >= 8
    and len({(s[1].date(), s[2]) for s in sel}) == 17,
    str([h["klasifikasi"] for h in meta["selisih_harapan"]]))
# Blok rekonsiliasi.
cek("Saldo Rekening Koran terisi 125.901.000",
    rk.cell(row=25, column=5).value == 125901000)
cek("Saldo Buku Kas terisi 125.000.000",
    rk.cell(row=30, column=5).value == 125000000)
jawab = [26, 27, 28, 31, 32, 33, 34, 35]
cek("8 sel jawaban blok Rekonsiliasi kosong + kuning",
    all(rk.cell(row=r, column=5).value is None
        and rk.cell(row=r, column=5).fill.fgColor.rgb == "00FFF3B0" for r in jawab))
cek("label blok Rekonsiliasi persis",
    [rk.cell(row=r, column=1).value for r in (25, 26, 27, 28, 30, 31, 32, 33, 34, 35)] == [
        "Saldo menurut Rekening Koran", "+ Setoran dalam perjalanan",
        "− Cek belum cair", "Saldo Disesuaikan (dari Bank)",
        "Saldo menurut Buku Kas", "+ Bunga", "− Biaya admin",
        "+ Koreksi Kesalahan Catat", "Saldo Disesuaikan (dari Buku)",
        "Selisih (harus 0)"])
# Tidak ada sel kosong lain (kecuali pasangan merge + baris pemisah 22
# + sel jawaban yang memang sengaja kosong).
jawab_sel = {(r, 5) for r in range(5, 22)} | {(r, 5) for r in (26, 27, 28, 31, 32, 33, 34, 35)}
merged = set()
for rng in rk.merged_cells.ranges:
    for rr in range(rng.min_row, rng.max_row + 1):
        for cc in range(rng.min_col, rng.max_col + 1):
            if (rr, cc) != (rng.min_row, rng.min_col):
                merged.add((rr, cc))
kosong_liar = []
for row in rk.iter_rows():
    for c in row:
        if c.value is None and (c.row, c.column) not in merged \
                and (c.row, c.column) not in jawab_sel and c.row != 22:
            kosong_liar.append((c.row, c.column))
cek("tidak ada sel kosong lain di Rekonsiliasi (di luar merge + baris 22)",
    kosong_liar == [], str(kosong_liar[:10]))
# Tidak ada rumus terisi di seluruh file.
n_form = sum(1 for s in wb.worksheets for row in s.iter_rows() for c in row
             if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi di template", n_form == 0, str(n_form))

# ---------- 4. Hitung ulang dari file, bandingkan meta ----------
# Klasifikasi tiap selisih dari sumbernya (bukan dari generator).
# Perhatian: keterangan kesalahan catat di Daftar Selisih TIDAK sama dengan
# keterangan sumbernya (menyebut kedua jumlah) -> kenali dari awalan.
def klasifikasi(tgl, ket, jumlah):
    if ket.startswith("Selisih catat"):
        return "Kesalahan catat"
    key = (tgl.date(), ket)
    if key in bank_pk and key in buku_pk and bank_pk[key] != buku_pk[key]:
        return "Kesalahan catat"
    if (tgl.date(), ket, jumlah) in hanya_buku:
        if ket.startswith("Setoran Toko"):
            return "Setoran dalam perjalanan"
        if ket.startswith("Cek keluar"):
            return "Cek belum cair"
    if (tgl.date(), ket, jumlah) in hanya_bank:
        if ket.startswith("Biaya admin bank"):
            return "Biaya admin"
        if ket.startswith("Bunga bank"):
            return "Bunga"
    return None

harapan = []
for _, tgl, ket, jumlah, _ in sel:
    kl = klasifikasi(tgl, ket, jumlah)
    harapan.append({"tanggal": tgl.date().isoformat(), "keterangan": ket,
                    "jumlah": jumlah, "klasifikasi": kl})
cek("semua 17 selisih terklasifikasi", all(h["klasifikasi"] for h in harapan))
cek("jumlah tiap kategori 5/4/3/2/3",
    Counter(h["klasifikasi"] for h in harapan) == Counter({
        "Setoran dalam perjalanan": 5, "Cek belum cair": 4,
        "Biaya admin": 3, "Bunga": 2, "Kesalahan catat": 3}),
    str(Counter(h["klasifikasi"] for h in harapan)))
cek("selisih_harapan meta == hitungan independen",
    meta["selisih_harapan"] == harapan)
# Jumlah kesalahan catat di meta harus bertanda Bank - Buku.
for h in harapan:
    if h["klasifikasi"] == "Kesalahan catat":
        key = (datetime.date.fromisoformat(h["tanggal"]),
               "Setoran " + h["keterangan"].split(" — ")[1])
        cek(f"kesalahan catat {h['tanggal']} jumlah = Bank-Buku",
            h["jumlah"] == bank_pk[key] - buku_pk[key], str(h))
        cek(f"kesalahan catat {h['tanggal']} keterangan menyebut kedua jumlah",
            f"Rp{bank_pk[key]:,}".replace(",", ".") in h["keterangan"]
            and f"Rp{buku_pk[key]:,}".replace(",", ".") in h["keterangan"])
S = sum(h["jumlah"] for h in harapan if h["klasifikasi"] == "Setoran dalam perjalanan")
Cc = sum(h["jumlah"] for h in harapan if h["klasifikasi"] == "Cek belum cair")
A = sum(h["jumlah"] for h in harapan if h["klasifikasi"] == "Biaya admin")
B = sum(h["jumlah"] for h in harapan if h["klasifikasi"] == "Bunga")
K = sum(h["jumlah"] for h in harapan if h["klasifikasi"] == "Kesalahan catat")
cek("total per kategori dari file", (S, Cc, A, B, K) == (8695000, 9000000, 360000, 605000, 351000),
    str((S, Cc, A, B, K)))
cek("meta total per kategori cocok",
    (meta["total_setoran_dalam_perjalanan"], meta["total_cek_belum_cair"],
     meta["total_biaya_admin"], meta["total_bunga"],
     meta["total_koreksi_kesalahan_catat"]) == (S, Cc, A, B, K))
saldo_bank = rk.cell(row=25, column=5).value
saldo_buku = rk.cell(row=30, column=5).value
adj_bank = saldo_bank + S - Cc
adj_buku = saldo_buku + B - A + K
cek("kedua Saldo Disesuaikan sama", adj_bank == adj_buku == 125596000,
    f"bank {adj_bank}, buku {adj_buku}")
cek("Selisih akhir 0", adj_bank - adj_buku == 0)
cek("meta saldo cocok",
    (meta["saldo_rekening_koran"], meta["saldo_buku_kas"],
     meta["saldo_disesuaikan"], meta["selisih_akhir"])
    == (saldo_bank, saldo_buku, adj_bank, 0))
cek("meta kode/tingkat/hadiah/skor/sheets/slug",
    (meta["kode_tantangan"], meta["tingkat"], meta["hadiah_koin"],
     meta["skor_minimum"], meta["sheets"], meta["slug"]) ==
    ("U-11", "Sulit", 10000, 80,
     ["Instruksi", "Mutasi Bank", "Buku Kas", "Rekonsiliasi Bank"],
     "tantangan-sulit-u-11-office-quest"))

lolos = sum(1 for _, ok, _ in CHECKS if ok)
print(f"\n{lolos}/{len(CHECKS)} cek lolos")
if lolos != len(CHECKS):
    print("GAGAL:")
    for nama, ok, detail in CHECKS:
        if not ok:
            print(" -", nama, detail)
    raise SystemExit(1)
