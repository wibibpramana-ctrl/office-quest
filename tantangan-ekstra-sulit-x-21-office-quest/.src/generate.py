#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-21 Office Quest (xlsx).

Rekonsiliasi Tiga Sumber: POS, Bank, dan Laporan Pajak (Sep-Nov 2026).
Pola batch M-02/M-03/M-04 (palet Forest Cream, subjudul "Status: DRAFT",
sel jawaban kuning kosong, 0 rumus terisi). Generator ini juga menulis
meta.json (satu sumber kebenaran).

ATURAN KONSTRUKSI (identitas yang harus berlaku PERSIS — dibuktikan oleh
.src/verifikasi-independen.py):
 1. Settlement non-tunai masuk bank H+1 (pola U-22): penjualan QRIS /
    E-Wallet hari d baru masuk bank hari d+1. Penjualan non-tunai tanggal
    terakhir suatu bulan (30 Sep / 31 Okt / 30 Nov) baru settle bulan
    berikut — itulah "Non-tunai Belum Settle" bulan itu. Penjualan 31 Agu
    tidak ada datanya, jadi settlement 1 Sep = 0 (seperti U-22 hari 1).
    PENTING: settlement di Tabel Bank dicatat BERSIH dari MDR (kolom
    Jumlah = kotor - MDR, kolom MDR terpisah). Jadi settlement KOTOR =
    Jumlah + MDR. "Belum Settle" dihitung dari settlement KOTOR, supaya
    MDR tidak dihitung dua kali (bila dihitung dari Jumlah bersih,
    selisihnya sudah mengandung MDR dan identitas penutup rusak).
 2. Bank = Setoran Tunai + Settlement QRIS + Settlement E-Wallet, dengan
    Settlement = nilai penjualan hari sebelumnya - MDR. MDR: QRIS 0.7%,
    E-Wallet 1.5%, dihitung PER HARI dari nilai kotor hari itu dan
    dibulatkan ke rupiah terdekat. Semua jumlah transaksi kelipatan
    Rp10.000, jadi MDR selalu bilangan bulat dan MDR bulanan = 0.7% x
    settlement QRIS bulanan + 1.5% x settlement E-Wallet bulanan persis
    (tidak ada selisih pembulatan).
 3. Retur: baris POS berstatus "Retur" ditulis dengan jumlah POSITIF
    (metode Tunai saja). Total POS dari SUMIF masih mengandung retur;
    retur harus DIKURANGKAN. Setoran tunai ke bank = Tunai Normal saja
    (retur terjadi SETELAH tutup kas — uangnya belum keluar dari kas).
 4. Omzet Pajak = POS - Retur - Tak Terjelaskan (pajak tidak memasukkan
    retur setelah tutup kas dan tidak memasukkan selisih tak terjelaskan).
 5. Selisih Tak Terjelaskan per bulan KECIL tapi TIDAK NOL dan diakui
    apa adanya (jangan dipaksakan nol). Selisih ini ditanam sebagai
    kekurangan setoran tunai di Tabel Bank dan didokumentasikan di
    Tabel 4 (Item Selisih Khusus), bersama Kesalahan Kasir.
 6. Identitas penutup (berlaku persis tiap bulan):
       POS - Bank = BelumSettle + Retur + MDR + KesalahanKasir
                    + TakTerjelaskan
       Bank yang Diharapkan = POS - BelumSettle - Retur - MDR
                              - KesalahanKasir
       Sisa Tak Terjelaskan = Bank yang Diharapkan - Bank Aktual
                            = Tak Terjelaskan (Blok Klasifikasi)
       POS - Pajak = Retur + Tak Terjelaskan
    "Kesalahan Kasir" di sini bertanda MINUS di Rekonsiliasi Akhir:
    setoran kasir KURANG dari yang seharusnya, jadi bank yang diharapkan
    lebih kecil dari POS setelah dikurangi kategori lain.
 7. Hari terakhir tiap bulan hanya berisi 2 transaksi paksa non-tunai
    (QRIS + E-Wallet) supaya Belum Settle tiap bulan pasti > 0:
    30 Sep QRIS 2.500.000 + E-Wallet 1.200.000 (= 3.700.000),
    31 Okt QRIS 4.000.000 + E-Wallet 2.000.000 (= 6.000.000),
    30 Nov QRIS 6.000.000 + E-Wallet 3.000.000 (= 9.000.000).
    Maka Belum Settle: Sep 3.700.000, Okt 2.300.000, Nov 3.000.000.
"""
import json
import os
import random
from datetime import date, timedelta
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-21-office-quest.xlsx")
META_OUT = os.path.join(BASE, "meta.json")

GREEN = "2E5A3D"; GREEN_DARK = "1F4030"; CREAM = "FFF8E7"; CREAM2 = "FDF0D5"
GOLD = "C9A227"; YELLOW = "FFF3B0"; GREY = "666666"; WHITE = "FFFFFF"; BLACK = "222222"
thin = Side(style="thin", color="D9C9A3")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
title_font = Font(name="Calibri", size=16, bold=True, color=WHITE)
sub_font = Font(name="Calibri", size=10, color=WHITE)
head_font = Font(name="Calibri", size=11, bold=True, color=WHITE)
label_font = Font(name="Calibri", size=11, bold=True, color=GREEN_DARK)
body_font = Font(name="Calibri", size=11, color=BLACK)
small_font = Font(name="Calibri", size=10, color=GREY)
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
MONEY = '#,##0'
DATE_FMT = 'DD/MM/YYYY'

MDR_QRIS = Fraction(7, 1000)      # 0.7%
MDR_EW = Fraction(15, 1000)        # 1.5%
BULAN = [
    ("September 2026", date(2026, 9, 1), date(2026, 9, 30)),
    ("Oktober 2026", date(2026, 10, 1), date(2026, 10, 31)),
    ("November 2026", date(2026, 11, 1), date(2026, 11, 30)),
]
KASIR = ["Rina", "Dito", "Sari", "Budi", "Maya"]

# Transaksi paksa non-tunai di hari terakhir tiap bulan (QRIS, E-Wallet).
PAKSA_AKHIR = {
    "September 2026": (2_500_000, 1_200_000),
    "Oktober 2026": (4_000_000, 2_000_000),
    "November 2026": (6_000_000, 3_000_000),
}
# Item selisih khusus — RENCANA per bulan (tanggal dipilih otomatis di bawah:
# hari dengan Tunai Normal >= Rp3.000.000, supaya setoran hari itu tetap > 0
# setelah dikurangi kekurangan). Kesalahan Kasir = setoran tunai kurang
# (kasir salah hitung). Tak Terjelaskan = selisih setoran tanpa penjelasan.
ITEM_RENCANA = [
    ("September 2026", "Kesalahan Kasir", 350_000, "Setoran tunai kurang Rp350.000 — kasir salah hitung, uang tidak ditemukan di laci."),
    ("September 2026", "Kesalahan Kasir", 280_000, "Setoran tunai kurang Rp280.000 — kasir salah hitung."),
    ("September 2026", "Kesalahan Kasir", 190_000, "Setoran tunai kurang Rp190.000 — selisih hitung kasir."),
    ("September 2026", "Tak Terjelaskan", 125_000, "Selisih setoran Rp125.000 — tidak ada penjelasan."),
    ("September 2026", "Tak Terjelaskan", 95_000, "Selisih setoran Rp95.000 — tidak ada penjelasan."),
    ("Oktober 2026", "Kesalahan Kasir", 420_000, "Setoran tunai kurang Rp420.000 — kasir salah hitung."),
    ("Oktober 2026", "Kesalahan Kasir", 310_000, "Setoran tunai kurang Rp310.000 — kasir salah hitung."),
    ("Oktober 2026", "Kesalahan Kasir", 240_000, "Setoran tunai kurang Rp240.000 — selisih hitung kasir."),
    ("Oktober 2026", "Tak Terjelaskan", 85_000, "Selisih setoran Rp85.000 — tidak ada penjelasan."),
    ("Oktober 2026", "Tak Terjelaskan", 130_000, "Selisih setoran Rp130.000 — tidak ada penjelasan."),
    ("November 2026", "Kesalahan Kasir", 390_000, "Setoran tunai kurang Rp390.000 — kasir salah hitung."),
    ("November 2026", "Kesalahan Kasir", 260_000, "Setoran tunai kurang Rp260.000 — kasir salah hitung."),
    ("November 2026", "Kesalahan Kasir", 210_000, "Setoran tunai kurang Rp210.000 — selisih hitung kasir."),
    ("November 2026", "Tak Terjelaskan", 120_000, "Selisih setoran Rp120.000 — tidak ada penjelasan."),
    ("November 2026", "Tak Terjelaskan", 90_000, "Selisih setoran Rp90.000 — tidak ada penjelasan."),
]

rng = random.Random(20261121)


def mdr(nilai, tarif):
    """MDR per hari: dibulatkan ke rupiah terdekat (selalu bulat karena
    nilai kelipatan Rp10.000)."""
    v = Fraction(nilai) * tarif
    assert v.denominator == 1, f"MDR tidak bulat: {nilai} x {tarif}"
    return int(v)


# ---------------- 1. Bangun Tabel POS (300 baris) ----------------
pos_rows = []  # dict: tanggal, bulan, no, metode, jumlah, status, kasir
for nama_bulan, awal, akhir in BULAN:
    n_hari = (akhir - awal).days + 1
    # 94 baris Normal acak (hari 1..terakhir-1) + 4 Retur + 2 paksa akhir = 100
    for _ in range(94):
        d = awal + timedelta(days=rng.randrange(0, n_hari - 1))
        metode = rng.choices(["Tunai", "QRIS", "E-Wallet"], weights=[45, 35, 20])[0]
        jumlah = rng.randrange(100, 1500) * 10_000
        pos_rows.append({"tanggal": d, "bulan": nama_bulan, "metode": metode,
                         "jumlah": jumlah, "status": "Normal",
                         "kasir": rng.choice(KASIR)})
    for _ in range(4):
        d = awal + timedelta(days=rng.randrange(0, n_hari - 1))
        jumlah = rng.randrange(5, 41) * 10_000
        pos_rows.append({"tanggal": d, "bulan": nama_bulan, "metode": "Tunai",
                         "jumlah": jumlah, "status": "Retur",
                         "kasir": rng.choice(KASIR)})
    q, e = PAKSA_AKHIR[nama_bulan]
    pos_rows.append({"tanggal": akhir, "bulan": nama_bulan, "metode": "QRIS",
                     "jumlah": q, "status": "Normal", "kasir": rng.choice(KASIR)})
    pos_rows.append({"tanggal": akhir, "bulan": nama_bulan, "metode": "E-Wallet",
                     "jumlah": e, "status": "Normal", "kasir": rng.choice(KASIR)})

pos_rows.sort(key=lambda r: (r["tanggal"], r["metode"], r["jumlah"]))
# Nomor transaksi berurutan per bulan setelah diurutkan.
counter = {}
for r in pos_rows:
    k = r["bulan"]
    counter[k] = counter.get(k, 0) + 1
    bln = {"September 2026": "09", "Oktober 2026": "10", "November 2026": "11"}[k]
    r["no"] = f"POS-2026-{bln}-{counter[k]:03d}"
assert len(pos_rows) == 300, f"POS harus 300 baris, dapat {len(pos_rows)}"
assert all(sum(1 for r in pos_rows if r["bulan"] == b[0]) == 100 for b in BULAN)

# ---------------- 2. Agregasi harian POS ----------------
def sumif(rows, pred):
    return sum(r["jumlah"] for r in rows if pred(r))

hari = {}
d = date(2026, 9, 1)
while d <= date(2026, 11, 30):
    rows_d = [r for r in pos_rows if r["tanggal"] == d]
    hari[d] = {
        "tunai_gross": sumif(rows_d, lambda r: r["metode"] == "Tunai" and r["status"] == "Normal"),
        "qris": sumif(rows_d, lambda r: r["metode"] == "QRIS"),
        "ew": sumif(rows_d, lambda r: r["metode"] == "E-Wallet"),
    }
    d += timedelta(days=1)

# Pilih tanggal untuk tiap item selisih: hari berbeda, Tunai Normal hari itu
# >= Rp3.000.000 (supaya setoran setelah dikurangi kekurangan tetap > 0).
ITEM_SELISIH = []
for nama_bulan, awal, akhir in BULAN:
    rencana = [r for r in ITEM_RENCANA if r[0] == nama_bulan]
    kandidat = [awal + timedelta(days=i) for i in range((akhir - awal).days)]
    kandidat = [d for d in kandidat if hari[d]["tunai_gross"] >= 3_000_000]
    assert len(kandidat) >= len(rencana), f"Hari kandidat kurang di {nama_bulan}"
    for i, (_b, kat, jml, ket) in enumerate(rencana):
        ITEM_SELISIH.append((kandidat[i], kat, jml, ket))
ITEM_SELISIH.sort(key=lambda x: x[0])

# Kekurangan setoran per tanggal (dari Tabel Item Selisih Khusus).
kurang = {}
for tgl, kat, jml, _ket in ITEM_SELISIH:
    kurang[tgl] = kurang.get(tgl, 0) + jml

# ---------------- 3. Bangun Tabel Bank ----------------
bank_rows = []  # dict: tanggal, bulan, keterangan, metode, jumlah, mdr, tgl_penjualan
d = date(2026, 9, 1)
while d <= date(2026, 11, 30):
    nama_bulan = next(b[0] for b in BULAN if b[1] <= d <= b[2])
    # Setoran tunai hari ini (Tunai Normal hari ini - kekurangan setoran).
    dep = hari[d]["tunai_gross"] - kurang.get(d, 0)
    if dep > 0:
        if dep >= 12_000_000:
            bank_rows.append({"tanggal": d, "bulan": nama_bulan,
                              "keterangan": "Setoran Tunai Pagi", "metode": "Tunai",
                              "jumlah": dep - 8_000_000, "mdr": 0, "tgl_penjualan": d})
            bank_rows.append({"tanggal": d, "bulan": nama_bulan,
                              "keterangan": "Setoran Tunai Siang", "metode": "Tunai",
                              "jumlah": 4_000_000, "mdr": 0, "tgl_penjualan": d})
            bank_rows.append({"tanggal": d, "bulan": nama_bulan,
                              "keterangan": "Setoran Tunai Sore", "metode": "Tunai",
                              "jumlah": 4_000_000, "mdr": 0, "tgl_penjualan": d})
        elif dep >= 3_000_000:
            bank_rows.append({"tanggal": d, "bulan": nama_bulan,
                              "keterangan": "Setoran Tunai Pagi", "metode": "Tunai",
                              "jumlah": dep - 4_000_000, "mdr": 0, "tgl_penjualan": d})
            bank_rows.append({"tanggal": d, "bulan": nama_bulan,
                              "keterangan": "Setoran Tunai Sore", "metode": "Tunai",
                              "jumlah": 4_000_000, "mdr": 0, "tgl_penjualan": d})
        else:
            bank_rows.append({"tanggal": d, "bulan": nama_bulan,
                              "keterangan": "Setoran Tunai", "metode": "Tunai",
                              "jumlah": dep, "mdr": 0, "tgl_penjualan": d})
    elif dep < 0:
        raise AssertionError(f"Setoran tunai negatif {d}: {dep}")
    # Settlement H+1 dari penjualan kemarin.
    kem = d - timedelta(days=1)
    if kem in hari:
        q = hari[kem]["qris"]
        if q > 0:
            m = mdr(q, MDR_QRIS)
            bank_rows.append({"tanggal": d, "bulan": nama_bulan,
                              "keterangan": "Settlement QRIS", "metode": "QRIS",
                              "jumlah": q - m, "mdr": m, "tgl_penjualan": kem})
        e = hari[kem]["ew"]
        if e > 0:
            m = mdr(e, MDR_EW)
            bank_rows.append({"tanggal": d, "bulan": nama_bulan,
                              "keterangan": "Settlement E-Wallet", "metode": "E-Wallet",
                              "jumlah": e - m, "mdr": m, "tgl_penjualan": kem})
    d += timedelta(days=1)
bank_rows.sort(key=lambda r: (r["tanggal"],
                              {"Setoran Tunai Pagi": 0, "Setoran Tunai Siang": 1,
                               "Setoran Tunai Sore": 2, "Setoran Tunai": 0,
                               "Settlement QRIS": 3,
                               "Settlement E-Wallet": 4}[r["keterangan"]]))
assert 250 <= len(bank_rows) <= 350, f"Bank {len(bank_rows)} baris di luar 250-350"

# ---------------- 4. Hitung jawaban harapan ----------------
def bulan_of(tgl):
    return next(b[0] for b in BULAN if b[1] <= tgl <= b[2])

bulanan, klasifikasi, rekap = [], [], []
for nama_bulan, awal, akhir in BULAN:
    pos = sumif(pos_rows, lambda r, b=nama_bulan: r["bulan"] == b)
    bank = sumif(bank_rows, lambda r, b=nama_bulan: r["bulan"] == b)
    retur = sumif(pos_rows, lambda r, b=nama_bulan: r["bulan"] == b and r["status"] == "Retur")
    qris_pos = sumif(pos_rows, lambda r, b=nama_bulan: r["bulan"] == b and r["metode"] == "QRIS")
    ew_pos = sumif(pos_rows, lambda r, b=nama_bulan: r["bulan"] == b and r["metode"] == "E-Wallet")
    # Settlement KOTOR = Jumlah (bersih) + MDR — lihat aturan 1 di atas.
    qris_bank = sumif(bank_rows, lambda r, b=nama_bulan: r["bulan"] == b and r["metode"] == "QRIS")
    ew_bank = sumif(bank_rows, lambda r, b=nama_bulan: r["bulan"] == b and r["metode"] == "E-Wallet")
    qris_bank += sum(r["mdr"] for r in bank_rows if r["bulan"] == nama_bulan and r["metode"] == "QRIS")
    ew_bank += sum(r["mdr"] for r in bank_rows if r["bulan"] == nama_bulan and r["metode"] == "E-Wallet")
    belum = (qris_pos + ew_pos) - (qris_bank + ew_bank)
    mdr_bulan = sum(r["mdr"] for r in bank_rows if r["bulan"] == nama_bulan)
    kk = sum(j for t, k, j, _ in ITEM_SELISIH if bulan_of(t) == nama_bulan and k == "Kesalahan Kasir")
    tt = sum(j for t, k, j, _ in ITEM_SELISIH if bulan_of(t) == nama_bulan and k == "Tak Terjelaskan")
    pajak = pos - retur - tt
    selisih_pb = pos - bank
    selisih_pp = pos - pajak
    # Identitas penutup (aturan 6) — harus berlaku persis.
    assert selisih_pb == belum + retur + mdr_bulan + kk + tt, (
        f"{nama_bulan}: POS-Bank {selisih_pb} != {belum}+{retur}+{mdr_bulan}+{kk}+{tt}")
    assert selisih_pp == retur + tt, f"{nama_bulan}: POS-Pajak {selisih_pp} != Retur+TT"
    assert belum > 0 and retur > 0 and mdr_bulan > 0 and kk > 0 and tt > 0, (
        f"{nama_bulan}: ada kategori nol: belum={belum} retur={retur} mdr={mdr_bulan} kk={kk} tt={tt}")
    bank_diharapkan = pos - belum - retur - mdr_bulan - kk
    assert bank_diharapkan - bank == tt, f"{nama_bulan}: sisa {bank_diharapkan - bank} != TT {tt}"
    bulanan.append({"bulan": nama_bulan, "pos": pos, "bank": bank, "pajak": pajak,
                    "selisih_pos_bank": selisih_pb, "selisih_pos_pajak": selisih_pp})
    klasifikasi.append({"bulan": nama_bulan, "belum_settle": belum, "retur": retur,
                        "mdr": mdr_bulan, "kesalahan_kasir": kk, "tak_terjelaskan": tt})
    rekap.append({"bulan": nama_bulan, "bank_diharapkan": bank_diharapkan,
                  "sisa_tak_terjelaskan": tt})

total_pos = sum(b["pos"] for b in bulanan)
total_bank = sum(b["bank"] for b in bulanan)
total_pajak = sum(b["pajak"] for b in bulanan)
assert 1_500_000_000 <= total_pos <= 2_500_000_000, f"Total POS {total_pos} di luar 1,5-2,5 miliar"
assert all(r["jumlah"] % 1_000 == 0 for r in pos_rows), "Ada jumlah POS bukan kelipatan 1.000"
# Jumlah Bank (settlement bersih = kotor - MDR) tidak harus kelipatan 1.000:
# MDR QRIS kelipatan Rp70 dan MDR E-Wallet kelipatan Rp150, jadi settlement
# bersih bisa berakhiran 500-an. Yang dijamin: semuanya bilangan bulat.
assert all(isinstance(r["jumlah"], int) and isinstance(r["mdr"], int) for r in bank_rows)

meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-21",
    "sheets": ["Instruksi", "Data Transaksi", "Rekonsiliasi"],
    "skor_minimum": 90,
    "slug": "tantangan-ekstra-sulit-x-21-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-21",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-21 Office Quest",
    "type": "spreadsheet",
    "mdr_qris": 0.007,
    "mdr_ewallet": 0.015,
    "jumlah_pos": len(pos_rows),
    "jumlah_bank": len(bank_rows),
    "jumlah_item": len(ITEM_SELISIH),
    "total_pos": total_pos,
    "total_bank": total_bank,
    "total_pajak": total_pajak,
    "bulanan_harapan": bulanan,
    "klasifikasi_harapan": klasifikasi,
    "rekap_harapan": rekap,
}

# ---------------- 5. Layout sheet Data Transaksi ----------------
# Kolom A:G. Baris dihitung dari jumlah baris Bank (dinamis).
N_BANK = len(bank_rows)
D_POS_FIRST, D_POS_LAST = 14, 313
D_BANK_FIRST = 317
D_BANK_LAST = D_BANK_FIRST + N_BANK - 1
D_PAJAK_HDR = D_BANK_LAST + 2
D_PAJAK_FIRST = D_PAJAK_HDR + 2
D_PAJAK_LAST = D_PAJAK_FIRST + 2
D_ITEM_HDR = D_PAJAK_LAST + 2
D_ITEM_FIRST = D_ITEM_HDR + 2
D_ITEM_LAST = D_ITEM_FIRST + len(ITEM_SELISIH) - 1

POS_B = f"'Data Transaksi'!$B${D_POS_FIRST}:$B${D_POS_LAST}"
POS_D = f"'Data Transaksi'!$D${D_POS_FIRST}:$D${D_POS_LAST}"
POS_E = f"'Data Transaksi'!$E${D_POS_FIRST}:$E${D_POS_LAST}"
POS_F = f"'Data Transaksi'!$F${D_POS_FIRST}:$F${D_POS_LAST}"
BNK_B = f"'Data Transaksi'!$B${D_BANK_FIRST}:$B${D_BANK_LAST}"
BNK_D = f"'Data Transaksi'!$D${D_BANK_FIRST}:$D${D_BANK_LAST}"
BNK_E = f"'Data Transaksi'!$E${D_BANK_FIRST}:$E${D_BANK_LAST}"
BNK_F = f"'Data Transaksi'!$F${D_BANK_FIRST}:$F${D_BANK_LAST}"
ITM_B = f"'Data Transaksi'!$B${D_ITEM_FIRST}:$B${D_ITEM_LAST}"
ITM_C = f"'Data Transaksi'!$C${D_ITEM_FIRST}:$C${D_ITEM_LAST}"
ITM_D = f"'Data Transaksi'!$D${D_ITEM_FIRST}:$D${D_ITEM_LAST}"


def section_title(ws, row, text, ncols, height=24):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = height


def subtitle(ws, row, text, ncols, height=18):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = height


def note_row(ws, row, text, ncols, height=16):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY)
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = height


def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = head_font; c.fill = PatternFill("solid", fgColor=GREEN)
        c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 30


def data_cell(ws, row, col, value, fill, fmt=None, bold=False):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name="Calibri", size=11, color=BLACK, bold=bold)
    c.fill = fill; c.border = border; c.alignment = Alignment(vertical="center")
    if fmt:
        c.number_format = fmt
    return c


def yellow_cell(ws, row, col):
    c = ws.cell(row=row, column=col, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    return c


wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-21 Office Quest"
wb.properties.creator = "Office Quest"

# ================= Sheet 1: Instruksi =================
ws = wb.active
ws.title = "Instruksi"
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.orientation = "portrait"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
ws.print_title_rows = "1:2"
for col, w in zip("ABCDEF", [22, 22, 22, 22, 22, 22]):
    ws.column_dimensions[col].width = w

ws.merge_cells("A1:F1")
c = ws["A1"]; c.value = "X-21 — Rekonsiliasi Tiga Sumber: POS, Bank, dan Laporan Pajak"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN)
c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK)
c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-21"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Studi Kasus — Rekonsiliasi Besar"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 90"),
    ("Perkiraan", "Tantangan rekonsiliasi terbesar di katalog; memaksakan selisih menjadi nol dengan angka karangan justru menggagalkan tantangan ini."),
]
r = 4
for label, val in info:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    a = ws.cell(row=r, column=1, value=label); a.font = label_font
    a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    b = ws.cell(row=r, column=3, value=val); b.font = body_font
    b.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 18 if len(val) < 90 else 30
    r += 1

r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Cerita"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Jaringan toko melaporkan penjualan yang berbeda di tiga tempat: sistem kasir (POS), setoran yang benar-benar masuk bank, dan omzet yang dilaporkan untuk pajak. Pemeriksaan akan datang, dan ketiganya harus bisa dijelaskan selisihnya sampai ke rupiah terakhir yang wajar.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    f"1.  Buka sheet “Data Transaksi”. Di sana ada Tabel 1 POS (300 transaksi, September–November 2026), Tabel 2 Bank ({N_BANK} baris setoran dan settlement), Tabel 3 Omzet Pajak (3 bulan), dan Tabel 4 Item Selisih Khusus (15 temuan pemeriksaan). Aturan dan tarif MDR ada di atas Tabel 1.",
    f"2.  Isi Blok 1 di sheet “Rekonsiliasi”: POS per bulan dengan SUMIF atas kolom Bulan Tabel POS — contoh September 2026 (baris 7): =SUMIF({POS_B},$A7,{POS_E}). Bank per bulan sama, atas Tabel Bank — contoh: =SUMIF({BNK_B},$A7,{BNK_E}). Pajak sudah terisi. Lalu isi Selisih POS − Bank — contoh: =B7-C7 — dan Selisih POS − Pajak — contoh: =B7-D7. JANGAN jumlahkan manual.",
    f"3.  Isi Blok 2 — Non-tunai Belum Settle: penjualan non-tunai POS bulan itu dikurangi settlement non-tunai KOTOR Bank bulan itu (settlement masuk H+1, jadi penjualan akhir bulan belum masuk). PERHATIAN: kolom Jumlah di Tabel Bank sudah bersih dari MDR, jadi settlement kotor = Jumlah + MDR — contoh September 2026 (baris 13): =SUMIFS({POS_E},{POS_B},$A13,{POS_D},\"QRIS\")+SUMIFS({POS_E},{POS_B},$A13,{POS_D},\"E-Wallet\")-(SUMIFS({BNK_E},{BNK_B},$A13,{BNK_D},\"QRIS\")+SUMIFS({BNK_F},{BNK_B},$A13,{BNK_D},\"QRIS\"))-(SUMIFS({BNK_E},{BNK_B},$A13,{BNK_D},\"E-Wallet\")+SUMIFS({BNK_F},{BNK_B},$A13,{BNK_D},\"E-Wallet\")). Bila hanya memakai kolom Jumlah, MDR ikut terhitung di sini dan rekonsiliasi tidak menutup.",
    f"4.  Isi Retur Setelah Tutup Kas = SUMIF Status “Retur” bulan itu — contoh: =SUMIFS({POS_E},{POS_B},$A13,{POS_F},\"Retur\"). Lalu isi Biaya MDR = jumlah kolom MDR (F) Tabel Bank per metode — kolom itu sudah berisi 0.7% × settlement kotor QRIS dan 1.5% × settlement kotor E-Wallet, jadi JANGAN dikali tarif lagi; JANGAN pakai kolom Jumlah yang sudah bersih dari MDR — contoh: =SUMIFS({BNK_F},{BNK_B},$A13,{BNK_D},\"QRIS\")+SUMIFS({BNK_F},{BNK_B},$A13,{BNK_D},\"E-Wallet\").",
    f"5.  Isi Kesalahan Kasir dari Tabel 4 (Item Selisih Khusus) — contoh: =SUMIFS({ITM_D},{ITM_B},$A13,{ITM_C},\"Kesalahan Kasir\"). Lalu isi Selisih Tak Terjelaskan = Selisih POS − Bank − keempat kategori di atas — contoh: =E7-B13-C13-D13-E13. Angka ini TIDAK BOLEH dipaksakan nol; bila tidak nol, tulis apa adanya.",
    "6.  Isi Blok 3 — Rekonsiliasi Akhir: POS, Non-tunai Belum Settle, Retur, Biaya MDR, dan Kesalahan Kasir dirujuk dari Blok 1 dan Blok 2 — contoh POS September 2026 (baris 19): =B7; Belum Settle: =B13. Bank Aktual sudah terisi. Lalu isi Bank yang Diharapkan = POS − Belum Settle − Retur − MDR − Kesalahan Kasir — contoh: =B19-C19-D19-E19-F19. Perhatikan: Kesalahan Kasir di sini bertanda MINUS, karena setoran kasir kurang dari yang seharusnya.",
    "7.  Isi Sisa Selisih Tak Terjelaskan = Bank yang Diharapkan − Bank Aktual — contoh: =G19-H19 — dan buktikan angkanya SAMA PERSIS dengan Selisih Tak Terjelaskan di Blok 2. Bila sama, rekonsiliasi menutup; bila tidak sama, ada rumus yang salah di atas.",
    "8.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 90 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 30 if len(s) < 260 else (44 if len(s) < 420 else 72)
    r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning — ringkasan per bulan, klasifikasi selisih 5 kategori, dan rekonsiliasi akhir dengan sisa tak terjelaskan yang harus sama dengan Blok Klasifikasi. Selisih Tak Terjelaskan yang dipaksakan nol dengan angka karangan justru menggagalkan tantangan ini.")
c.font = small_font; c.alignment = wrap

# ================= Sheet 2: Data Transaksi =================
ds = wb.create_sheet("Data Transaksi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:3"
for col, w in zip("ABCDEFG", [14, 16, 24, 13, 18, 14, 16]):
    ds.column_dimensions[col].width = w

section_title(ds, 1, "Data Transaksi — POS, Bank, dan Laporan Pajak (September–November 2026)", 7, 30)
subtitle(ds, 2, "X-21  •  Rekonsiliasi Tiga Sumber: POS, Bank, dan Laporan Pajak  •  Pemberi: Pak Bima", 7)
note_row(ds, 3, "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk mengisi sel kuning di sheet “Rekonsiliasi”.", 7)

# --- Aturan & tarif ---
ds.merge_cells("A5:G5")
c = ds["A5"]; c.value = "Aturan & Tarif yang Dipakai"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[5].height = 20
aturan = [
    ("Tarif MDR — QRIS", "0.7% dari nilai settlement. Settlement di Tabel 2 dicatat BERSIH dari MDR — nilai settlement kotor = Jumlah + MDR (lihat langkah 3)."),
    ("Tarif MDR — E-Wallet", "1.5% dari nilai settlement (sama seperti QRIS — settlement kotor = Jumlah + MDR)."),
    ("Settlement non-tunai", "Masuk bank H+1 — penjualan QRIS/E-Wallet hari ini baru masuk bank besok. Penjualan 30 September baru masuk 1 Oktober, dan seterusnya."),
    ("Retur di Tabel POS", "Ditulis dengan jumlah POSITIF dan Status “Retur” — ini nilai retur yang harus DIKURANGKAN dari penjualan. Total POS dari SUMIF masih mengandung retur."),
    ("Omzet Pajak", "Omzet = POS − Retur − Tak Terjelaskan. Pajak tidak memasukkan retur setelah tutup kas dan tidak memasukkan selisih tak terjelaskan."),
]
for i, (lab, val) in enumerate(aturan):
    rr = 6 + i
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    ds.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=7)
    a = ds.cell(row=rr, column=1, value=lab); a.font = label_font
    a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    b = ds.cell(row=rr, column=3, value=val); b.font = body_font
    b.alignment = Alignment(vertical="center", wrap_text=True)
    ds.row_dimensions[rr].height = 18

# --- Tabel 1: POS ---
section_title(ds, 12, "Tabel 1 — Transaksi POS (Kasir)", 7)
header_row(ds, 13, ["Tanggal", "Bulan", "No. Transaksi", "Metode", "Jumlah (Rp)", "Status", "Kasir"])
for idx, r in enumerate(pos_rows):
    rr = 14 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(ds, rr, 1, r["tanggal"], fill, fmt=DATE_FMT)
    data_cell(ds, rr, 2, r["bulan"], fill)
    data_cell(ds, rr, 3, r["no"], fill)
    data_cell(ds, rr, 4, r["metode"], fill)
    data_cell(ds, rr, 5, r["jumlah"], fill, fmt=MONEY)
    data_cell(ds, rr, 6, r["status"], fill)
    data_cell(ds, rr, 7, r["kasir"], fill)
    ds.row_dimensions[rr].height = 16
ds.freeze_panes = "A14"
ds.auto_filter.ref = f"A13:G{D_POS_LAST}"

# --- Tabel 2: Bank ---
section_title(ds, 315, "Tabel 2 — Mutasi Bank (Setoran & Settlement)", 7)
header_row(ds, 316, ["Tanggal", "Bulan", "Keterangan", "Metode", "Jumlah (Rp)", "MDR (Rp)", "Tanggal Penjualan"])
for idx, r in enumerate(bank_rows):
    rr = 317 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(ds, rr, 1, r["tanggal"], fill, fmt=DATE_FMT)
    data_cell(ds, rr, 2, r["bulan"], fill)
    data_cell(ds, rr, 3, r["keterangan"], fill)
    data_cell(ds, rr, 4, r["metode"], fill)
    data_cell(ds, rr, 5, r["jumlah"], fill, fmt=MONEY)
    data_cell(ds, rr, 6, r["mdr"], fill, fmt=MONEY)
    data_cell(ds, rr, 7, r["tgl_penjualan"], fill, fmt=DATE_FMT)
    ds.row_dimensions[rr].height = 16
ds.auto_filter.ref = f"A316:G{D_BANK_LAST}"

# --- Tabel 3: Pajak ---
section_title(ds, D_PAJAK_HDR, "Tabel 3 — Omzet yang Dilaporkan untuk Pajak", 7)
header_row(ds, D_PAJAK_HDR + 1, ["Bulan", "Omzet Dilaporkan (Rp)", "Keterangan"])
ds.merge_cells(start_row=D_PAJAK_HDR + 1, start_column=3, end_row=D_PAJAK_HDR + 1, end_column=7)
for i, b in enumerate(bulanan):
    rr = D_PAJAK_FIRST + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(ds, rr, 1, b["bulan"], fill)
    data_cell(ds, rr, 2, b["pajak"], fill, fmt=MONEY)
    ds.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=7)
    c = ds.cell(row=rr, column=3, value="Omzet = POS − Retur − Tak Terjelaskan (lihat Aturan di atas).")
    c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    ds.row_dimensions[rr].height = 16

# --- Tabel 4: Item Selisih Khusus ---
section_title(ds, D_ITEM_HDR, "Tabel 4 — Item Selisih Khusus (Temuan Pemeriksaan)", 7)
header_row(ds, D_ITEM_HDR + 1, ["Tanggal", "Bulan", "Kategori", "Jumlah (Rp)", "Keterangan"])
ds.merge_cells(start_row=D_ITEM_HDR + 1, start_column=5, end_row=D_ITEM_HDR + 1, end_column=7)
for i, (tgl, kat, jml, ket) in enumerate(ITEM_SELISIH):
    rr = D_ITEM_FIRST + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(ds, rr, 1, tgl, fill, fmt=DATE_FMT)
    data_cell(ds, rr, 2, bulan_of(tgl), fill)
    data_cell(ds, rr, 3, kat, fill)
    data_cell(ds, rr, 4, jml, fill, fmt=MONEY)
    ds.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=7)
    c = ds.cell(row=rr, column=5, value=ket)
    c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ds.row_dimensions[rr].height = 28

# ================= Sheet 3: Rekonsiliasi =================
rs = wb.create_sheet("Rekonsiliasi")
rs.sheet_properties.pageSetUpPr.fitToPage = True
rs.page_setup.orientation = "landscape"; rs.page_setup.paperSize = rs.PAPERSIZE_A4
rs.page_setup.fitToWidth = 1; rs.page_setup.fitToHeight = 1
rs.print_title_rows = "1:3"
for col, w in zip("ABCDEFGHI", [18, 19, 19, 19, 19, 19, 19, 19, 19]):
    rs.column_dimensions[col].width = w

section_title(rs, 1, "Rekonsiliasi — POS, Bank, dan Laporan Pajak", 9, 30)
subtitle(rs, 2, "X-21  •  Rekonsiliasi Tiga Sumber: POS, Bank, dan Laporan Pajak  •  Pemberi: Pak Bima", 9)
note_row(rs, 3, "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Selisih Tak Terjelaskan TIDAK BOLEH dipaksakan nol — tulis apa adanya.", 9)

# --- Blok 1: Ringkasan ---
rs.merge_cells("A5:I5")
c = rs["A5"]; c.value = "Blok 1 — Ringkasan per Bulan"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
rs.row_dimensions[5].height = 20
header_row(rs, 6, ["Bulan", "POS (Rp)", "Bank (Rp)", "Pajak (Rp)", "Selisih POS − Bank (Rp)",
                    "Selisih POS − Pajak (Rp)", "Keterangan", "", ""])
rs.merge_cells("G6:I6")
ket1 = ["POS − Bank harus sama dengan jumlah 5 kategori di Blok 2.",
        "POS − Pajak harus sama dengan Retur + Tak Terjelaskan.",
        "Pajak sudah terisi — jangan diubah."]
for i, b in enumerate(bulanan):
    rr = 7 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(rs, rr, 1, b["bulan"], fill)
    yellow_cell(rs, rr, 2).number_format = MONEY
    yellow_cell(rs, rr, 3).number_format = MONEY
    data_cell(rs, rr, 4, b["pajak"], fill, fmt=MONEY)
    yellow_cell(rs, rr, 5).number_format = MONEY
    yellow_cell(rs, rr, 6).number_format = MONEY
    rs.merge_cells(start_row=rr, start_column=7, end_row=rr, end_column=9)
    c = rs.cell(row=rr, column=7, value=ket1[i])
    c.font = small_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    rs.row_dimensions[rr].height = 18

# --- Blok 2: Klasifikasi ---
rs.merge_cells("A11:I11")
c = rs["A11"]; c.value = "Blok 2 — Klasifikasi Selisih"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
rs.row_dimensions[11].height = 20
header_row(rs, 12, ["Bulan", "Non-tunai Belum Settle (Rp)", "Retur Setelah Tutup Kas (Rp)",
                     "Biaya MDR (Rp)", "Kesalahan Kasir (Rp)", "Selisih Tak Terjelaskan (Rp)",
                     "Keterangan", "", ""])
rs.merge_cells("G12:I12")
ket2 = ["Penjualan non-tunai akhir bulan yang baru settle bulan berikut (H+1).",
        "Retur ditulis positif di POS — dikurangkan di sini.",
        "Tak Terjelaskan harus > 0 — tulis apa adanya, jangan dipaksakan nol."]
for i, k in enumerate(klasifikasi):
    rr = 13 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(rs, rr, 1, k["bulan"], fill)
    for col in range(2, 7):
        yellow_cell(rs, rr, col).number_format = MONEY
    rs.merge_cells(start_row=rr, start_column=7, end_row=rr, end_column=9)
    c = rs.cell(row=rr, column=7, value=ket2[i])
    c.font = small_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    rs.row_dimensions[rr].height = 18

# --- Blok 3: Rekonsiliasi Akhir ---
rs.merge_cells("A17:I17")
c = rs["A17"]; c.value = "Blok 3 — Rekonsiliasi Akhir"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
rs.row_dimensions[17].height = 20
header_row(rs, 18, ["Bulan", "POS (Rp)", "− Non-tunai Belum Settle (Rp)", "− Retur (Rp)",
                     "− Biaya MDR (Rp)", "− Kesalahan Kasir (Rp)", "Bank yang Diharapkan (Rp)",
                     "Bank Aktual (Rp)", "Sisa Selisih Tak Terjelaskan (Rp)"])
for i, (b, r) in enumerate(zip(bulanan, rekap)):
    rr = 19 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    data_cell(rs, rr, 1, b["bulan"], fill)
    for col in (2, 3, 4, 5, 6, 7, 9):
        yellow_cell(rs, rr, col).number_format = MONEY
    data_cell(rs, rr, 8, b["bank"], fill, fmt=MONEY)
    rs.row_dimensions[rr].height = 18
rs.freeze_panes = "A7"

with open(META_OUT, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
wb.save(OUT)
print(f"Saved: {OUT}")
print(f"POS rows: {len(pos_rows)} | Bank rows: {len(bank_rows)} | Item rows: {len(ITEM_SELISIH)}")
print(f"Total POS: {total_pos:,} | Total Bank: {total_bank:,} | Total Pajak: {total_pajak:,}")
for b, k, r in zip(bulanan, klasifikasi, rekap):
    print(f"{b['bulan']}: POS {b['pos']:,} Bank {b['bank']:,} Pajak {b['pajak']:,} | "
          f"BelumSettle {k['belum_settle']:,} Retur {k['retur']:,} MDR {k['mdr']:,} "
          f"KK {k['kesalahan_kasir']:,} TT {k['tak_terjelaskan']:,} | "
          f"BankDiharapkan {r['bank_diharapkan']:,} Sisa {r['sisa_tak_terjelaskan']:,}")
print(f"Data: POS {D_POS_FIRST}-{D_POS_LAST}, Bank {D_BANK_FIRST}-{D_BANK_LAST}, "
      f"Pajak {D_PAJAK_FIRST}-{D_PAJAK_LAST}, Item {D_ITEM_FIRST}-{D_ITEM_LAST}")
