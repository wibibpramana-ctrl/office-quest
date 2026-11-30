#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-22 Office Quest (xlsx).

Dua sheet: "Instruksi" dan "Rekonsiliasi" (200 transaksi 23-29 Nov 2026
+ blok "Rekonsiliasi Harian" 7 baris di bawah tabel). Generator juga menulis
meta.json dari data yang sama (satu sumber kebenaran).

Desain data:
- 200 transaksi, 23-29 November 2026, tiap hari 28-29 transaksi.
- Kanal: Tunai / QRIS / E-Wallet. Jumlah kelipatan 5.000, 10.000-250.000.
- Biaya MDR: Tunai 0; QRIS 0,7% x Jumlah; E-Wallet 1,5% x Jumlah
  (selalu bilangan bulat karena Jumlah kelipatan 5.000).
- Settlement: Tunai = Jumlah; QRIS/E-Wallet = Jumlah - MDR.
- Transaksi "Batal": MDR 0, Settlement 0 (tidak menghasilkan uang).
- 14 transaksi Batal (semua kanal, semua hari) — jebakan: pemain yang
  lupa menyaring Status "Berhasil" akan menghitungnya ikut.
- Rekonsiliasi Harian: Tunai Diharapkan = SUMIFS Tunai Berhasil hari itu;
  QRIS Diharapkan = Settlement QRIS Berhasil HARI SEBELUMNYA (H+1),
  hari pertama = 0; E-Wallet Diharapkan = Settlement E-Wallet Berhasil
  hari itu; Selisih = Aktual - Diharapkan; Selisih Bersih = jumlah
  ketiga selisih; Status "Selidiki" bila Selisih Bersih != 0.
- Selisih yang ditanam (tidak bisa dijelaskan MDR/waktu): 25 Nov Tunai
  Aktual kurang 150.000; 27 Nov QRIS Aktual kurang 75.000. Lima hari
  lainnya selisih bersih tepat 0.
"""
import datetime
import json
import math
import os
import random
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-22-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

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

D = datetime.date
DAYS = [D(2026, 11, d) for d in range(23, 30)]  # 23-29 Nov 2026
COUNTS = [28, 29, 28, 29, 28, 29, 29]           # total 200
assert sum(COUNTS) == 200

KANAL = ["Tunai", "QRIS", "E-Wallet"]
KANAL_WEIGHTS = [35, 40, 25]
AMOUNTS = [10000, 15000, 20000, 25000, 30000, 40000, 50000, 60000,
           75000, 80000, 100000, 125000, 150000, 200000, 250000]
AMOUNT_WEIGHTS = [20, 18, 16, 14, 12, 10, 8, 6, 5, 4, 3, 2, 1, 1, 1]

# --- Rencana Batal: (tanggal, kanal, jumlah) — 14 transaksi, semua kanal, semua hari ---
BATAL_PLAN = [
    (D(2026, 11, 23), "Tunai", 1), (D(2026, 11, 23), "QRIS", 1),
    (D(2026, 11, 24), "Tunai", 2), (D(2026, 11, 24), "E-Wallet", 1),
    (D(2026, 11, 25), "QRIS", 1), (D(2026, 11, 25), "E-Wallet", 1),
    (D(2026, 11, 26), "Tunai", 1), (D(2026, 11, 26), "QRIS", 1),
    (D(2026, 11, 27), "Tunai", 1),
    (D(2026, 11, 28), "E-Wallet", 1), (D(2026, 11, 28), "QRIS", 1),
    (D(2026, 11, 29), "Tunai", 1), (D(2026, 11, 29), "E-Wallet", 1),
]
assert sum(n for _, _, n in BATAL_PLAN) == 14

# --- Selisih yang ditanam (uang yang benar-benar hilang) ---
DELTA_TUNAI = {D(2026, 11, 25): -150000}   # 25 Nov: Tunai Aktual kurang 150.000
DELTA_QRIS = {D(2026, 11, 27): -75000}     # 27 Nov: QRIS Aktual kurang 75.000

rng = random.Random(22)

# --- Bangkitkan 200 transaksi ---
TX = []  # dict: tanggal, kanal, jumlah
for day, n in zip(DAYS, COUNTS):
    for _ in range(n):
        kanal = rng.choices(KANAL, weights=KANAL_WEIGHTS, k=1)[0]
        jumlah = rng.choices(AMOUNTS, weights=AMOUNT_WEIGHTS, k=1)[0]
        TX.append({"tanggal": day, "kanal": kanal, "jumlah": jumlah})
assert len(TX) == 200
assert all(sum(1 for t in TX if t["tanggal"] == d) >= 20 for d in DAYS)

# --- Tandai Batal: ambil Jumlah terbesar per (tanggal, kanal) ---
for day, kanal, n in BATAL_PLAN:
    kandidat = [t for t in TX if t["tanggal"] == day and t["kanal"] == kanal
                and t.get("status") != "Batal"]
    assert len(kandidat) >= n, (day, kanal, len(kandidat), n)
    kandidat.sort(key=lambda t: -t["jumlah"])
    for t in kandidat[:n]:
        t["status"] = "Batal"
for t in TX:
    t.setdefault("status", "Berhasil")

# --- Hitung MDR + Settlement ---
for t in TX:
    jumlah = t["jumlah"]
    assert jumlah % 1000 == 0 and jumlah >= 10000, jumlah
    if t["status"] == "Batal":
        t["mdr"] = 0
        t["settlement"] = 0
    elif t["kanal"] == "Tunai":
        t["mdr"] = 0
        t["settlement"] = jumlah
    elif t["kanal"] == "QRIS":
        mdr = Fraction(7, 1000) * jumlah
        assert mdr.denominator == 1, (jumlah, mdr)
        t["mdr"] = int(mdr)
        t["settlement"] = jumlah - int(mdr)
    else:  # E-Wallet
        mdr = Fraction(15, 1000) * jumlah
        assert mdr.denominator == 1, (jumlah, mdr)
        t["mdr"] = int(mdr)
        t["settlement"] = jumlah - int(mdr)

# --- Rekonsiliasi Harian (jawaban harapan) ---
def sumif(tanggal, kanal, kolom):
    return sum(t[kolom] for t in TX
               if t["tanggal"] == tanggal and t["kanal"] == kanal
               and t["status"] == "Berhasil")

HARI = []  # per hari: dict jawaban harapan
for i, day in enumerate(DAYS):
    tunai_d = sumif(day, "Tunai", "jumlah")
    qris_d = 0 if i == 0 else sumif(DAYS[i - 1], "QRIS", "settlement")
    ew_d = sumif(day, "E-Wallet", "settlement")
    tunai_a = tunai_d + DELTA_TUNAI.get(day, 0)
    qris_a = qris_d + DELTA_QRIS.get(day, 0)
    ew_a = ew_d
    sel_t = tunai_a - tunai_d
    sel_q = qris_a - qris_d
    sel_e = ew_a - ew_d
    bersih = sel_t + sel_q + sel_e
    HARI.append({
        "tanggal": day.isoformat(),
        "tunai_diharapkan": tunai_d,
        "tunai_aktual": tunai_a,
        "selisih_tunai": sel_t,
        "qris_diharapkan": qris_d,
        "qris_aktual": qris_a,
        "selisih_qris": sel_q,
        "ewallet_diharapkan": ew_d,
        "ewallet_aktual": ew_a,
        "selisih_ewallet": sel_e,
        "selisih_bersih": bersih,
        "status": "Wajar" if bersih == 0 else "Selidiki",
    })

# --- Asersi rancangan ---
assert sum(1 for t in TX if t["status"] == "Batal") == 14
assert len({t["kanal"] for t in TX if t["status"] == "Batal"}) == 3
assert len({t["tanggal"] for t in TX if t["status"] == "Batal"}) == 7
n_wajar = sum(1 for h in HARI if h["selisih_bersih"] == 0)
n_selidiki = sum(1 for h in HARI if h["selisih_bersih"] != 0)
assert n_wajar >= 5, n_wajar
assert n_selidiki == 2, n_selidiki
assert all(h["selisih_bersih"] % 1000 == 0 for h in HARI)
assert HARI[0]["qris_diharapkan"] == 0, "hari pertama QRIS Diharapkan harus 0"
assert HARI[6]["qris_diharapkan"] != 0, "hari ke-7 QRIS Diharapkan harus != 0 (H+1 bekerja)"
# Jebakan Batal benar-benar ada: bila Tunai Batal ikut dihitung (tanpa saring
# Status), minimal 1 hari Wajar berubah jadi selisih != 0.
ada_jebakan = False
for h in HARI:
    if h["selisih_bersih"] != 0:
        continue
    day = D.fromisoformat(h["tanggal"])
    batal_tunai = sum(t["jumlah"] for t in TX
                      if t["tanggal"] == day and t["kanal"] == "Tunai"
                      and t["status"] == "Batal")
    if batal_tunai > 0 and h["tunai_aktual"] - (h["tunai_diharapkan"] + batal_tunai) != 0:
        ada_jebakan = True
assert ada_jebakan, "tidak ada hari Wajar yang jebakan Batal-nya mengubah selisih"
HARI_SELIDIKI = [h["tanggal"] for h in HARI if h["status"] == "Selidiki"]
TOTAL_BERSIH = sum(h["selisih_bersih"] for h in HARI)
assert TOTAL_BERSIH == -225000, TOTAL_BERSIH

# Urutan tampil: per tanggal, lalu acak di dalam hari (seed tetap) agar natural.
TX_SORTED = []
for day in DAYS:
    rows = [t for t in TX if t["tanggal"] == day]
    random.Random(100 + day.day).shuffle(rows)
    TX_SORTED.extend(rows)
assert len(TX_SORTED) == 200

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-22 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, per_baris=110):
    """Perkiraan tinggi baris (pt) untuk teks wrap di 6 kolom lebar 22."""
    return max(28, 14 * math.ceil(len(teks) / per_baris))


# ---------- Sheet 1: Instruksi ----------
ws = wb.active
ws.title = "Instruksi"
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.orientation = "portrait"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
ws.print_title_rows = "1:2"
for col, w in zip("ABCDEF", [22, 22, 22, 22, 22, 22]):
    ws.column_dimensions[col].width = w

ws.merge_cells("A1:F1")
c = ws["A1"]; c.value = "U-22 — Rekonsiliasi Tiga Kanal Pembayaran Kedai Kopi"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-22"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Miko"),
    ("Jenis", "Audit — studi kasus F&B"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Tidak semua selisih adalah kesalahan — pemain harus bisa membedakannya."),
]
r = 4
for label, val in info:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    a = ws.cell(row=r, column=1, value=label); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    b = ws.cell(row=r, column=3, value=val); b.font = body_font; b.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 18
    r += 1

r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Cerita"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Jaringan kedai kopi menerima pembayaran tunai, QRIS, dan e-wallet. Laporan kasir, laporan settlement QRIS, dan mutasi bank ketiganya berbeda angkanya — ada biaya MDR yang memotong settlement, ada settlement QRIS yang baru masuk H+1, dan ada transaksi yang batal. Miko minta ketiganya dicocokkan: selisih mana yang wajar dan bisa dijelaskan, dan selisih mana yang benar-benar hilang dan harus diselidiki.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Rekonsiliasi”. Di sana ada 200 transaksi tanggal 23–29 November 2026 (No Transaksi, Tanggal, Kanal — “Tunai”, “QRIS”, atau “E-Wallet”, Jumlah, Status — “Berhasil” atau “Batal”, Biaya MDR, dan Settlement), plus blok “Rekonsiliasi Harian” di bawah tabel yang sebagian masih kosong. PERHATIAN: hanya transaksi “Berhasil” yang dihitung — transaksi “Batal” tidak menghasilkan uang sama sekali (Biaya MDR 0, Settlement 0), jadi jangan ikutkan ke hitungan apa pun.",
    '2.  Isi “Tunai Diharapkan” tiap hari dengan SUMIFS (Kanal “Tunai” + Status “Berhasil” + tanggal itu) — contoh untuk 23 November (baris 208): =SUMIFS($D$5:$D$204,$C$5:$C$204,"Tunai",$E$5:$E$204,"Berhasil",$B$5:$B$204,$A208). Lalu isi “Selisih Tunai” dengan =C208-B208 (Tunai Aktual − Tunai Diharapkan). “Tunai Aktual” sudah terisi — itu hitungan kasir.',
    '3.  Isi “QRIS Diharapkan”: settlement QRIS baru masuk H+1, jadi yang diharapkan hari ini adalah Settlement QRIS “Berhasil” dari tanggal SEBELUMNYA — contoh untuk 24 November (baris 209): =SUMIFS($G$5:$G$204,$C$5:$C$204,"QRIS",$E$5:$E$204,"Berhasil",$B$5:$B$204,$A209-1). Hari pertama (23 November) = 0, karena tidak ada data hari sebelumnya — rumus yang sama juga menghasilkan 0. QRIS tanggal 29 November baru masuk tanggal 30 November, jadi tidak masuk rekap 7 hari ini. Lalu isi “Selisih QRIS” dengan =F209-E209.',
    '4.  Isi “E-Wallet Diharapkan” dengan SUMIFS Settlement E-Wallet “Berhasil” tanggal itu (e-wallet masuk hari yang sama) — contoh untuk 23 November: =SUMIFS($G$5:$G$204,$C$5:$C$204,"E-Wallet",$E$5:$E$204,"Berhasil",$B$5:$B$204,$A208). Lalu isi “Selisih E-Wallet” dengan =I208-H208.',
    '5.  Isi “Selisih Bersih” dengan jumlah ketiga selisih — contoh: =D208+G208+J208 — lalu isi “Status” dengan IF — contoh: =IF(K208=0,"Wajar","Selidiki").',
    "6.  Periksa: hari yang “Wajar” berarti perbedaan antara laporan kasir dan uang yang masuk sudah sepenuhnya dijelaskan oleh MDR dan waktu settlement H+1 — laporan-laporan itu tetap berbeda angkanya (jumlah kotor vs settlement, hari ini vs besok), tapi perbedaannya ada penjelasannya. Hanya hari “Selidiki” yang selisih bersihnya tidak bisa dijelaskan dan harus dicari uangnya.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus (tantangan audit menuntut lebih teliti), hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = tinggi_teks(s); r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok “Rekonsiliasi Harian” — tiap “Tunai Diharapkan” sama dengan hitungan SUMIFS (Tunai + Berhasil + tanggal itu), tiap “QRIS Diharapkan” sama dengan Settlement QRIS Berhasil tanggal sebelumnya (hari pertama 0), tiap “E-Wallet Diharapkan” sama dengan Settlement E-Wallet Berhasil tanggal itu, tiap selisih sama dengan Aktual − Diharapkan, tiap “Selisih Bersih” sama dengan jumlah ketiga selisih, dan tiap “Status” “Selidiki” hanya bila Selisih Bersih ≠ 0. Satu sel salah mengurangi skor; syarat lulus skor ≥ 80.")
c.font = small_font; c.alignment = wrap


def banner_data(ws, title, subtitle, legend, ncols):
    """Banner 2 baris + legenda, seperti M-02/U-11. Mengembalikan baris header."""
    last = get_column_letter(ncols)
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]; c.value = title; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]; c.value = subtitle
    c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 18
    ws.merge_cells(f"A3:{last}3")
    c = ws["A3"]; c.value = legend
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 16


def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 22


# ---------- Sheet 2: Rekonsiliasi ----------
ds = wb.create_sheet("Rekonsiliasi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
for i, w in enumerate([16, 17, 17, 17, 17, 17, 17, 18, 17, 17, 17, 13], 1):
    ds.column_dimensions[get_column_letter(i)].width = w
banner_data(ds, "Rekonsiliasi — Tiga Kanal Pembayaran Kedai Kopi",
            "U-22  •  Rekonsiliasi Tiga Kanal Pembayaran Kedai Kopi  •  Pemberi: Miko",
            "200 transaksi 23–29 November 2026. Isi sel kuning di blok “Rekonsiliasi Harian” di bawah tabel. Hanya transaksi “Berhasil” yang dihitung — “Batal” tidak menghasilkan uang.",
            12)
header_row(ds, 4, ["No Transaksi", "Tanggal", "Kanal", "Jumlah (Rp)",
                   "Status", "Biaya MDR (Rp)", "Settlement (Rp)"])

FIRST = 5
LAST = FIRST + len(TX_SORTED) - 1  # 204
for idx, t in enumerate(TX_SORTED, 1):
    rr = FIRST + idx - 1
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=f"TRX-{idx:03d}"); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=2, value=t["tanggal"]); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "DD/MM/YYYY"; c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=3, value=t["kanal"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=4, value=t["jumlah"]); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    c = ds.cell(row=rr, column=5, value=t["status"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=6, value=t["mdr"]); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    c = ds.cell(row=rr, column=7, value=t["settlement"]); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "#,##0"; c.alignment = Alignment(vertical="center", horizontal="right")
    ds.row_dimensions[rr].height = 16

# ---------- Blok Rekonsiliasi Harian ----------
# Baris 205 kosong pemisah, heading 206, header 207, jawaban 208-214 (7 hari).
REKAP_FIRST = 208
ds.merge_cells(start_row=206, start_column=1, end_row=206, end_column=12)
c = ds.cell(row=206, column=1, value="Rekonsiliasi Harian — 23–29 November 2026")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[206].height = 20

rekap_headers = ["Tanggal", "Tunai Diharapkan (Rp)", "Tunai Aktual (Rp)",
                 "Selisih Tunai (Rp)", "QRIS Diharapkan (Rp)", "QRIS Aktual (Rp)",
                 "Selisih QRIS (Rp)", "E-Wallet Diharapkan (Rp)", "E-Wallet Aktual (Rp)",
                 "Selisih E-Wallet (Rp)", "Selisih Bersih (Rp)", "Status"]
header_row(ds, 207, rekap_headers)
ds.row_dimensions[207].height = 30

# Kolom jawaban (kuning kosong): B, D, E, G, H, J, K, L (8 kolom).
# Kolom terisi: A Tanggal, C Tunai Aktual, F QRIS Aktual, I E-Wallet Aktual.
KUNING = {2, 4, 5, 7, 8, 10, 11, 12}
TERISI = {3: "tunai_aktual", 6: "qris_aktual", 9: "ewallet_aktual"}
for j, h in enumerate(HARI):
    rr = REKAP_FIRST + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=D.fromisoformat(h["tanggal"]))
    c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "DD/MM/YYYY"; c.alignment = Alignment(vertical="center", horizontal="center")
    for col in range(2, 13):
        if col in KUNING:
            c = ds.cell(row=rr, column=col, value=None)
            c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
            c.number_format = "#,##0"
            c.alignment = Alignment(vertical="center", horizontal="right" if col != 12 else "center")
        else:
            c = ds.cell(row=rr, column=col, value=h[TERISI[col]])
            c.font = body_font; c.fill = fill; c.border = border
            c.number_format = "#,##0"
            c.alignment = Alignment(vertical="center", horizontal="right")
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:G{LAST}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "hari_harapan": HARI,
    "hari_selidiki": HARI_SELIDIKI,
    "jumlah_batal": 14,
    "jumlah_transaksi": 200,
    "kode_tantangan": "U-22",
    "sheets": ["Instruksi", "Rekonsiliasi"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-22-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-22",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-22 Office Quest",
    "total_selisih_bersih": TOTAL_BERSIH,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
    f.write("\n")

print(f"Rows: {len(TX_SORTED)} transaksi, baris {FIRST}..{LAST}; Rekap baris {REKAP_FIRST}..{REKAP_FIRST + 6}")
print("Batal:", sum(1 for t in TX if t["status"] == "Batal"))
for h in HARI:
    print(h["tanggal"], "| tunai", h["tunai_diharapkan"], "->", h["tunai_aktual"],
          "| qris", h["qris_diharapkan"], "->", h["qris_aktual"],
          "| ew", h["ewallet_diharapkan"], "->", h["ewallet_aktual"],
          "| bersih", h["selisih_bersih"], h["status"])
print("Hari Selidiki:", HARI_SELIDIKI, "| total selisih bersih:", TOTAL_BERSIH)
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
