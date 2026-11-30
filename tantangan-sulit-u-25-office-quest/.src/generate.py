#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-25 Office Quest (xlsx).

U-25 - Laporan Akhir Tahun Koperasi Simpan Pinjam (Bu Olla, skor >= 80).
Pola batch M-02-M-04 (palet Forest Cream, subjudul "Status: DRAFT",
sheet Instruksi + sheet data, sel jawaban kuning kosong, 0 rumus terisi)
+ pola U-12 (tabel acuan di kanan atas + blok Rekap) dan S-19 (SUMIFS
per kelompok + blok rekap di bawah tabel).

Rencana data (ditegaskan dengan asersi - gagal keras bila dilanggar):
- SHU yang Dibagikan 300.000.000; pool Jasa Modal 40% = 120.000.000;
  pool Jasa Pinjaman 60% = 180.000.000.
- Total Simpanan 1.200.000.000 dan Total Pinjaman 1.800.000.000, sehingga
  Jasa Modal anggota = simpanan / 10 dan Jasa Pinjaman anggota = pinjaman / 10
  (tiap total anggota kelipatan 10.000.000 -> semua jasa bilangan bulat,
  tanpa pembulatan yang hilang; total pembagian = SHU dibagikan, selisih 0).
- 30 anggota (nama unik, urutan abjad di blok SHU per Anggota).
- 148 transaksi = 30 x 3 Simpanan + 29 x 2 Pinjaman (1 anggota pinjaman 0).
- Penerima Total SHU terbesar tunggal: Agus Setiawan (24.000.000).
- Minimal 1 anggota pinjaman 0 (Slamet Riyadi); 25 anggota P>S, 4 anggota S>P.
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
OUT = os.path.join(BASE, "tantangan-sulit-u-25-office-quest.xlsx")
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

SHU_DIBAGIKAN = 300_000_000
PCT_MODAL = Fraction(40, 100)
PCT_PINJAMAN = Fraction(60, 100)

# ---------- Data anggota (nama, simpanan jt, pinjaman jt) ----------
# Urutan abjad; simpanan & pinjaman kelipatan 10 jt (lihat asersi di bawah).
ANGGOTA = [
    ("Agus Setiawan", 100, 140),
    ("Andi Wijaya", 80, 120),
    ("Bambang Sutrisno", 80, 120),
    ("Budi Hartono", 60, 20),
    ("Budi Santoso", 60, 100),
    ("Chandra Gunawan", 60, 100),
    ("Citra Lestari", 60, 80),
    ("Dedi Kurniawan", 50, 20),
    ("Dedi Supriadi", 50, 80),
    ("Dewi Anggraini", 50, 80),
    ("Dian Cahyono", 50, 60),
    ("Eko Prasetyo", 40, 10),
    ("Fajar Nugroho", 40, 60),
    ("Fitri Handayani", 40, 60),
    ("Gita Permata", 40, 60),
    ("Hana Wijayanti", 40, 50),
    ("Hendra Saputra", 30, 50),
    ("Indra Lesmana", 30, 50),
    ("Joko Susilo", 30, 50),
    ("Kartika Sari", 30, 50),
    ("Lina Marlina", 30, 40),
    ("Lukman Hakim", 30, 40),
    ("Maya Kusuma", 20, 40),
    ("Nadia Putri", 20, 40),
    ("Putri Ayu Lestari", 20, 80),
    ("Ratna Dewi", 20, 20),
    ("Rizky Ananda", 10, 100),
    ("Sari Handayani", 10, 20),
    ("Sinta Maharani", 10, 60),
    ("Slamet Riyadi", 10, 0),
]
assert len(ANGGOTA) == 30
assert len({n for n, _, _ in ANGGOTA}) == 30
assert [n for n, _, _ in ANGGOTA] == sorted(n for n, _, _ in ANGGOTA)
assert all(s > 0 and s % 10 == 0 for _, s, _ in ANGGOTA)
assert all(p % 10 == 0 for _, _, p in ANGGOTA)
TOT_SIMPANAN = sum(s for _, s, _ in ANGGOTA) * 1_000_000
TOT_PINJAMAN = sum(p for _, _, p in ANGGOTA) * 1_000_000
assert TOT_SIMPANAN == 1_200_000_000, TOT_SIMPANAN
assert TOT_PINJAMAN == 1_800_000_000, TOT_PINJAMAN
assert sum(1 for _, _, p in ANGGOTA if p == 0) == 1
assert sum(1 for _, s, p in ANGGOTA if p > s) >= 1
assert sum(1 for _, s, p in ANGGOTA if s > p) >= 1

POOL_MODAL = Fraction(SHU_DIBAGIKAN) * PCT_MODAL
POOL_PINJAMAN = Fraction(SHU_DIBAGIKAN) * PCT_PINJAMAN
assert POOL_MODAL == 120_000_000 and POOL_PINJAMAN == 180_000_000

anggota_harapan = []
for nama, s_jt, p_jt in ANGGOTA:
    s = s_jt * 1_000_000
    p = p_jt * 1_000_000
    jm = Fraction(s, TOT_SIMPANAN) * POOL_MODAL
    jp = Fraction(p, TOT_PINJAMAN) * POOL_PINJAMAN
    assert jm.denominator == 1 and jp.denominator == 1, (nama, jm, jp)
    anggota_harapan.append({
        "anggota": nama,
        "total_simpanan": s,
        "total_pinjaman": p,
        "jasa_modal": int(jm),
        "jasa_pinjaman": int(jp),
        "total_shu": int(jm + jp),
    })
assert sum(a["jasa_modal"] for a in anggota_harapan) == 120_000_000
assert sum(a["jasa_pinjaman"] for a in anggota_harapan) == 180_000_000
assert sum(a["total_shu"] for a in anggota_harapan) == 300_000_000
totals_shu = [a["total_shu"] for a in anggota_harapan]
assert totals_shu.count(max(totals_shu)) == 1
penerima_terbesar = max(anggota_harapan, key=lambda a: a["total_shu"])["anggota"]
assert penerima_terbesar == "Agus Setiawan"


def bagi(total_jt, k):
    """Bagi total (juta Rp) jadi k bagian, masing-masing kelipatan 1 jt dan >= 1 jt."""
    assert total_jt >= k and total_jt % 1 == 0
    base, rem = divmod(total_jt, k)
    assert base >= 1
    return [base + 1] * rem + [base] * (k - rem)


# ---------- Transaksi: 3 Simpanan + 2 Pinjaman per anggota ----------
rng = random.Random(25)
transaksi = []  # (anggota, jenis, jumlah_rp)
for nama, s_jt, p_jt in ANGGOTA:
    for bagian in bagi(s_jt, 3):
        transaksi.append((nama, "Simpanan", bagian * 1_000_000))
    if p_jt > 0:
        for bagian in bagi(p_jt, 2):
            transaksi.append((nama, "Pinjaman", bagian * 1_000_000))
assert len(transaksi) == 148, len(transaksi)
assert all(j % 1_000_000 == 0 and j >= 1_000_000 for _, _, j in transaksi)
assert sum(j for _, t, j in transaksi if t == "Simpanan") == TOT_SIMPANAN
assert sum(j for _, t, j in transaksi if t == "Pinjaman") == TOT_PINJAMAN

tgl_awal = date(2026, 1, 1)
baris = []
for nama, jenis, jumlah in transaksi:
    tgl = tgl_awal + timedelta(days=rng.randint(0, 364))
    baris.append((tgl, nama, jenis, jumlah))
baris.sort(key=lambda b: (b[0], b[1], b[2]))

FIRST = 5
LAST = FIRST + len(baris) - 1  # 152
BLOK_FIRST = 156
BLOK_LAST = BLOK_FIRST + 29  # 185
REKAP_FIRST = 188  # 188..193

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-25 Office Quest"
wb.properties.creator = "Office Quest"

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
c = ws["A1"]; c.value = "U-25 — Laporan Akhir Tahun Koperasi Simpan Pinjam"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-25"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Rekap & Laporan — studi kasus koperasi"),
    ("Hadiah", "10.000 koin + EKS-11 Sepatu Oxford Eksklusif Cokelat Tua  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Penutup tingkat Sulit; total pembagian harus pas, tidak boleh selisih pembulatan yang hilang."),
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
cerita = ("Koperasi karyawan “Koperasi Sejahtera Bersama” akan membagikan SHU (Sisa Hasil Usaha) akhir tahun 2026. "
          "Pembagiannya harus adil: berdasarkan simpanan dan jasa pinjaman tiap anggota, sesuai aturan koperasi yang tertulis "
          "di tabel “Aturan SHU” — 40% untuk jasa modal, 60% untuk jasa pinjaman. Bu Olla minta laporan pembagiannya dihitung "
          "dari 148 transaksi tahun 2026 untuk 30 anggota, dan total pembagiannya harus terbukti sama dengan SHU yang dibagikan.")
n_baris_cerita = 2
ws.merge_cells(start_row=r, start_column=1, end_row=r + n_baris_cerita - 1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita); c.font = body_font; c.alignment = wrap
for i in range(n_baris_cerita):
    ws.row_dimensions[r + i].height = 40  # 451 karakter ~5 baris; 2 x 40pt aman
r += n_baris_cerita + 1

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “SHU Koperasi”. Di sana ada 148 baris transaksi tahun 2026 (Tanggal, Anggota, Jenis Transaksi — “Simpanan” atau “Pinjaman”, dan Jumlah) plus tabel “Aturan SHU” di kanan atas dan blok “SHU per Anggota” di bawah tabel yang masih kosong.",
    '2.  Di blok “SHU per Anggota”, isi “Total Simpanan” tiap anggota dengan rumus SUMIFS (Jenis “Simpanan”) — contoh untuk baris pertama blok (nama anggota di A156): =SUMIFS($E$5:$E$152,$C$5:$C$152,$A156,$D$5:$D$152,"Simpanan"). Lalu isi “Total Pinjaman” dengan SUMIFS (Jenis “Pinjaman”) — contoh: =SUMIFS($E$5:$E$152,$C$5:$C$152,$A156,$D$5:$D$152,"Pinjaman").',
    "3.  Isi “Jasa Modal” = (Total Simpanan anggota ÷ Total Simpanan semua anggota) × (40% × SHU yang Dibagikan) — contoh: =C156/SUM($C$156:$C$185)*($J$4*$J$5). Lalu isi “Jasa Pinjaman” = (Total Pinjaman anggota ÷ Total Pinjaman semua anggota) × (60% × SHU yang Dibagikan) — contoh: =D156/SUM($D$156:$D$185)*($J$4*$J$6).",
    "4.  Isi “Total SHU” = Jasa Modal + Jasa Pinjaman — contoh: =E156+F156.",
    "5.  Di blok “Rekap” di bawah, isi keenam baris dengan SUM dari kolomnya — contoh Total Simpanan: =SUM(C156:C185); lalu “Selisih” = Total SHU per Anggota − SHU yang Dibagikan — contoh: =G192-$J$4. Selisih HARUS 0; bila tidak 0, periksa lagi hitungan Jasa Modal dan Jasa Pinjaman (angka di tugas ini dirancang supaya semuanya bulat tanpa pembulatan).",
    "6.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 10.000 koin + EKS-11 Sepatu Oxford Eksklusif Cokelat Tua diberikan sekali.",
]
for s in steps:
    n_lines = -(-len(s) // 105)  # ceil, ~105 karakter per baris pada lebar 6 x 22
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, n_lines * 15 + 6); r += 1
r += 1
catatan = ("Catatan penilaian: yang diperiksa adalah Total Simpanan dan Total Pinjaman tiap anggota (SUMIFS), Jasa Modal dan Jasa Pinjaman "
           "tiap anggota (proporsi terhadap total × pool 40%/60%), Total SHU tiap anggota, keenam baris Rekap, dan Selisih yang harus 0. "
           "Satu baris salah mengurangi skor; syarat lulus skor ≥ 80.")
n_lines = -(-len(catatan) // 105)
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan); c.font = small_font; c.alignment = wrap
for i in range(2):
    ws.row_dimensions[r + i].height = 28  # 309 karakter ~3 baris; 2 x 28pt aman

# ---------- Sheet 2: SHU Koperasi ----------
ds = wb.create_sheet("SHU Koperasi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
widths = {"A": 8, "B": 14, "C": 24, "D": 16, "E": 18, "F": 18, "G": 18, "H": 3, "I": 28, "J": 18}
for col, w in widths.items():
    ds.column_dimensions[col].width = w

ds.merge_cells("A1:G1")
c = ds["A1"]; c.value = "Transaksi — Koperasi Simpan Pinjam 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:G2")
c = ds["A2"]; c.value = "U-25  •  Laporan Akhir Tahun Koperasi Simpan Pinjam  •  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:G3")
c = ds["A3"]; c.value = "Sel kuning = sel jawaban. Isi hanya kolom C–G di blok “SHU per Anggota” dan kolom G di blok “Rekap”. Jangan ubah tabel Transaksi dan tabel Aturan SHU."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No", "Tanggal", "Anggota", "Jenis Transaksi", "Jumlah (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

for i, (tgl, nama, jenis, jumlah) in enumerate(baris):
    row = FIRST + i
    fill = PatternFill("solid", fgColor=CREAM) if (row % 2 == 1) else PatternFill("solid", fgColor=WHITE)
    vals = (i + 1, tgl, nama, jenis, jumlah)
    for col, v in enumerate(vals, 1):
        c = ds.cell(row=row, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col in (1, 2, 4) else "left")
        if col == 2:
            c.number_format = "DD/MM/YYYY"
        if col == 5:
            c.number_format = "#,##0"
    ds.row_dimensions[row].height = 16

# ---------- Tabel acuan Aturan SHU (I:J, kanan atas) ----------
ds.merge_cells("I1:J1")
c = ds["I1"]; c.value = "Aturan SHU 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.merge_cells("I2:J2")
c = ds["I2"]; c.value = "Acuan — persentase pembagian SHU"; c.font = sub_font
c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
for col, h in [(9, "Keterangan"), (10, "Nilai")]:
    c = ds.cell(row=3, column=col, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
aturan = [
    ("SHU yang Dibagikan (Rp)", SHU_DIBAGIKAN, "#,##0"),
    ("Jasa Modal", 0.4, "0%"),
    ("Jasa Pinjaman", 0.6, "0%"),
]
for j, (label, val, fmt) in enumerate(aturan):
    rr = 4 + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=9, value=label); c.font = body_font; c.fill = fill; c.border = border
    c = ds.cell(row=rr, column=10, value=val); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = fmt; c.alignment = Alignment(horizontal="right", vertical="center")

# ---------- Blok SHU per Anggota (baris 154-185) ----------
ds.merge_cells(start_row=154, start_column=1, end_row=154, end_column=7)
c = ds.cell(row=154, column=1, value="SHU per Anggota")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[154].height = 20

blok_headers = ["Anggota", "Total Simpanan (Rp)", "Total Pinjaman (Rp)", "Jasa Modal (Rp)", "Jasa Pinjaman (Rp)", "Total SHU (Rp)"]
ds.merge_cells(start_row=155, start_column=1, end_row=155, end_column=2)
for col, h in [(1, "Anggota"), (3, "Total Simpanan (Rp)"), (4, "Total Pinjaman (Rp)"),
               (5, "Jasa Modal (Rp)"), (6, "Jasa Pinjaman (Rp)"), (7, "Total SHU (Rp)")]:
    c = ds.cell(row=155, column=col, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
cc = ds.cell(row=155, column=2); cc.fill = PatternFill("solid", fgColor=GREEN); cc.border = border
ds.row_dimensions[155].height = 22

for j, a in enumerate(anggota_harapan):
    rr = BLOK_FIRST + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    c = ds.cell(row=rr, column=1, value=a["anggota"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    cc = ds.cell(row=rr, column=2); cc.fill = fill; cc.border = border
    for col in range(3, 8):
        c = ds.cell(row=rr, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# ---------- Blok Rekap (baris 187-193) ----------
ds.merge_cells(start_row=187, start_column=1, end_row=187, end_column=7)
c = ds.cell(row=187, column=1, value="Rekap — Pembagian SHU")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[187].height = 20

rekap_labels = [
    "Total Simpanan (Rp)",
    "Total Pinjaman (Rp)",
    "Total Jasa Modal (Rp)",
    "Total Jasa Pinjaman (Rp)",
    "Total SHU per Anggota (Rp)",
    "Selisih (Total SHU − SHU Dibagikan) (Rp)",
]
for j, label in enumerate(rekap_labels):
    rr = REKAP_FIRST + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
    c = ds.cell(row=rr, column=1, value=label); c.font = label_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 7):
        cc = ds.cell(row=rr, column=col); cc.fill = fill; cc.border = border
    c = ds.cell(row=rr, column=7, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:E{LAST}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "anggota_harapan": anggota_harapan,
    "format": "xlsx",
    "hadiah_item_eksklusif": "EKS-11 Sepatu Oxford Eksklusif Cokelat Tua",
    "hadiah_koin": 10000,
    "jumlah_transaksi": len(baris),
    "kode_tantangan": "U-25",
    "penerima_shu_terbesar": penerima_terbesar,
    "selisih": 0,
    "sheets": ["Instruksi", "SHU Koperasi"],
    "shu_dibagikan": SHU_DIBAGIKAN,
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-25-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-25",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-25 Office Quest",
    "total_jasa_modal": int(POOL_MODAL),
    "total_jasa_pinjaman": int(POOL_PINJAMAN),
    "total_pinjaman": TOT_PINJAMAN,
    "total_shu": SHU_DIBAGIKAN,
    "total_simpanan": TOT_SIMPANAN,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

print(f"Transaksi: {len(baris)} baris, baris {FIRST}..{LAST}; blok SHU baris {BLOK_FIRST}..{BLOK_LAST}; rekap baris {REKAP_FIRST}..{REKAP_FIRST + 5}")
print(f"Total simpanan: {TOT_SIMPANAN}; total pinjaman: {TOT_PINJAMAN}; SHU dibagikan: {SHU_DIBAGIKAN}")
print(f"Penerima SHU terbesar: {penerima_terbesar} ({max(totals_shu)})")
wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
