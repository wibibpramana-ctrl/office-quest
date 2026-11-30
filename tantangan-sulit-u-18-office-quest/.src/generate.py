#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-18 Office Quest (xlsx).

Tantangan bergrafik (salah satu dari 5: S-11, U-07, U-10, U-18, X-25).
Pola batch M-02/M-03/M-04 + S-11 (grafik: template 0 grafik, meta
memerlukan_grafik) + U-07 (dashboard) + U-06 (RANK).
Generator juga menulis meta.json dari data yang sama (satu sumber kebenaran).

Desain angka (dipilih lewat solver, ~/workspace/oq-test/desain-u18.py):
- 4 wilayah, 12 sales (3 per wilayah), target/bulan kelipatan 100.000.
- Pencapaian per sales 1% (85-130%), ke-12 BERBEDA (RANK dari Pencapaian
  harus 1-12 tanpa seri); pencapaian wilayah bulat: Jakarta 90%
  (satu-satunya di bawah target), Bandung 100% (tepat di batas IF >= 100%),
  Surabaya 120%, Medan 110%.
- Total penjualan ke-12 sales berbeda; gap pencapaian terbaik-terburuk 45 poin.
- Tren bulanan per wilayah memakai bobot (jumlah 6,00) supaya tiap wilayah
  punya minimal 1 bulan naik dan 1 bulan turun.
"""
import json
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-18-office-quest.xlsx")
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
money_fmt = "#,##0"
pct_fmt = "0%"

WILAYAH = ["Jakarta", "Bandung", "Surabaya", "Medan"]
BULAN = ["Juni 2026", "Juli 2026", "Agustus 2026", "September 2026",
         "Oktober 2026", "November 2026"]
PRODUK = ["Kopi", "Teh", "Gula", "Biskuit"]
# (sales, wilayah, target_per_bulan, pencapaian_persen)
# Revisi 2: ke-12 pencapaian HARUS berbeda (RANK dihitung dari Pencapaian —
# bila ada yang sama, peringkat seri). Pencapaian boleh 1% (bukan kelipatan 5),
# dengan syarat t*p kelipatan 5 supaya total kelipatan 10.000.
SALES = [
    ("Budi Santoso", "Jakarta", 1500000, 86),
    ("Maya Kusuma", "Jakarta", 1200000, 90),
    ("Andi Wijaya", "Jakarta", 1000000, 96),
    ("Dewi Anggraini", "Bandung", 1400000, 85),
    ("Rizal Ramadhan", "Bandung", 1100000, 115),
    ("Sari Handayani", "Bandung", 900000, 105),
    ("Eko Prasetyo", "Surabaya", 1300000, 120),
    ("Ratna Dewi", "Surabaya", 1000000, 116),
    ("Fajar Nugroho", "Surabaya", 800000, 125),
    ("Dedi Kurniawan", "Medan", 1200000, 95),
    ("Lina Marlina", "Medan", 900000, 130),
    ("Agus Setiawan", "Medan", 700000, 110),
]
# Bobot tren bulanan per wilayah (jumlah 6,00) — tiap pola naik-turun.
BOBOT = {
    "Jakarta": [0.90, 1.06, 0.97, 1.09, 0.94, 1.04],
    "Bandung": [1.05, 0.93, 1.08, 0.96, 1.03, 0.95],
    "Surabaya": [0.95, 1.02, 0.92, 1.07, 1.00, 1.04],
    "Medan": [1.08, 0.97, 1.05, 0.93, 1.06, 0.91],
}
SALES_WILAYAH = {s: w for s, w, _, _ in SALES}

# ---------- Hitung total per sales + bulanan per sales ----------
def bulanan(total, bobot):
    """Bagi total 6 bulan jadi 6 total bulanan (kelipatan 10.000) mengikuti bobot.
    5 bulan pertama dibulatkan ke 10.000 terdekat, bulan ke-6 menyerap sisa."""
    out = []
    sisa = total
    for i in range(5):
        v = int(round(total * bobot[i] / 6 / 10000.0)) * 10000
        assert v > 0 and v % 10000 == 0
        out.append(v)
        sisa -= v
    assert sisa > 0 and sisa % 10000 == 0, f"bulan ke-6 tidak bulat/positif: {sisa}"
    out.append(sisa)
    assert sum(out) == total
    return out

def bagi_produk(total_bulanan):
    """Bagi satu total bulanan jadi 4 produk (kelipatan 10.000, masing-masing >= 10.000)."""
    m = total_bulanan // 10000
    assert m >= 4
    p1 = int(round(m * 0.30))
    p2 = int(round(m * 0.25))
    p3 = int(round(m * 0.25))
    p4 = m - p1 - p2 - p3
    assert p1 >= 1 and p2 >= 1 and p3 >= 1 and p4 >= 1, (m, p1, p2, p3, p4)
    return [p * 10000 for p in (p1, p2, p3, p4)]

total_sales = {}   # sales -> total 6 bulan
bulanan_sales = {}  # sales -> [6 total bulanan]
for nama, wil, target, pct in SALES:
    total = 6 * target * pct // 100
    assert total % 10000 == 0, (nama, total)
    total_sales[nama] = total
    bulanan_sales[nama] = bulanan(total, BOBOT[wil])

# ---------- Asersi rancangan ----------
assert len(set(total_sales.values())) == 12, "total penjualan sales harus berbeda"
pcts = [p for _, _, _, p in SALES]
assert len(set(pcts)) == 12, "pencapaian sales harus berbeda (RANK tanpa seri)"
assert max(pcts) - min(pcts) >= 20, "gap pencapaian sales < 20 poin"
wilayah_harapan = []
for wil in WILAYAH:
    anggotanya = [s for s, w, _, _ in SALES if w == wil]
    tot_jual = sum(total_sales[s] for s in anggotanya)
    tot_target = sum(t for s, w, t, _ in SALES if w == wil) * 6
    cap = Fraction(tot_jual, tot_target)
    assert (cap * 100).denominator == 1, (wil, cap)  # pencapaian persen bulat
    wilayah_harapan.append({
        "wilayah": wil,
        "total_penjualan": tot_jual,
        "total_target": tot_target,
        "pencapaian": float(cap),
        "status": "Di atas target" if cap >= 1 else "Di bawah target",
    })
caps = [w["pencapaian"] for w in wilayah_harapan]
assert len(set(caps)) == 4, "pencapaian wilayah harus berbeda"
assert sum(1 for c in caps if c < 1) == 1, "tepat 1 wilayah di bawah target"
# Tren per wilayah: minimal 1 naik dan 1 turun.
tren_harapan = []
for i, bln in enumerate(BULAN):
    entri = {"bulan": bln}
    tot = 0
    for wil in WILAYAH:
        v = sum(bulanan_sales[s][i] for s in SALES_WILAYAH if SALES_WILAYAH[s] == wil)
        entri[wil] = v
        tot += v
    entri["total"] = tot
    tren_harapan.append(entri)
for wil in WILAYAH:
    vals = [t[wil] for t in tren_harapan]
    naik = any(b > a for a, b in zip(vals, vals[1:]))
    turun = any(b < a for a, b in zip(vals, vals[1:]))
    assert naik and turun, (wil, vals)
# Peringkat sales dari pencapaian (menurun, 1 = tertinggi); tanpa seri.
urut = sorted(SALES, key=lambda x: -x[3])
peringkat = {}
for i, (nama, _, _, _) in enumerate(urut, 1):
    peringkat[nama] = i
assert len(set(peringkat.values())) == 12

# ---------- Baris data mentah ----------
rows = []
no = 1
for i, bln in enumerate(BULAN):
    for wil in WILAYAH:
        for nama, w, _, _ in SALES:
            if w != wil:
                continue
            for prod, nilai in zip(PRODUK, bagi_produk(bulanan_sales[nama][i])):
                rows.append((no, bln, wil, nama, prod, nilai))
                no += 1
assert len(rows) == 288, len(rows)
assert len(set((r[1], r[2], r[3], r[4]) for r in rows)) == 288

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-18 Office Quest"
wb.properties.creator = "Office Quest"

def tinggi_teks(teks, lebar_karakter=120, tinggi_baris=15, minimum=28):
    """Perkiraan tinggi baris untuk teks wrap (pelajaran U-13: teks di sel
    gabung tidak menyesuaikan tinggi sendiri di Excel)."""
    baris = max(1, -(-len(teks) // lebar_karakter))
    return max(minimum, baris * tinggi_baris)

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
c = ws["A1"]; c.value = "U-18 — Dashboard Penjualan Regional"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-18"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Rina"),
    ("Jenis", "Dashboard — studi kasus distribusi regional"),
    ("Hadiah", "10.000 koin + EKS-10 Lencana Analis Data  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80, termasuk grafik yang benar datanya"),
    ("Perkiraan", "Dashboard kedua di katalog, jauh lebih besar dari U-07."),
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
cerita = "Manajer regional membawahi 4 wilayah dan 12 sales. Ia hanya mau melihat satu halaman sebelum rapat Senin: wilayah mana yang tumbuh, sales mana yang di bawah target."
h_cerita = tinggi_teks(cerita, minimum=30)
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita)
c.font = body_font; c.alignment = wrap
ws.row_dimensions[r].height = h_cerita // 2
ws.row_dimensions[r+1].height = h_cerita - h_cerita // 2
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Dashboard”. Di sana ada 3 blok (Pencapaian per Wilayah, Tren 6 Bulan, Peringkat Sales) dan tabel Target di kanan atas. Data mentahnya ada di sheet “Data Penjualan” (288 baris: 12 sales × 6 bulan × 4 produk).",
    "2.  Isi blok A “Pencapaian Target per Wilayah” (sel kuning): Total Penjualan tiap wilayah dengan SUMIF dari Data Penjualan — contoh untuk Jakarta (baris 6): =SUMIF('Data Penjualan'!C5:C292,\"Jakarta\",'Data Penjualan'!F5:F292); Total Target dari tabel Target (jumlah target 3 sales wilayah itu × 6 bulan) — contoh untuk Jakarta: =SUMIF($H$6:$H$17,\"Jakarta\",$J$6:$J$17)*6; Pencapaian = Total Penjualan ÷ Total Target — contoh: =B6/C6; Status dengan IF — contoh: =IF(D6>=1,\"Di atas target\",\"Di bawah target\"). Perhatian: 100% tepat berarti “Di atas target”.",
    "3.  Isi blok B “Tren 6 Bulan per Wilayah” (sel kuning): tiap sel dengan SUMIFS per bulan per wilayah — contoh untuk Juni 2026, Jakarta (baris 13): =SUMIFS('Data Penjualan'!$F$5:$F$292,'Data Penjualan'!$B$5:$B$292,$A13,'Data Penjualan'!$C$5:$C$292,\"Jakarta\"); kolom Total tiap bulan dengan SUM — contoh: =SUM(B13:E13).",
    "4.  Isi blok C “Peringkat Sales” (sel kuning): Total Penjualan tiap sales dengan SUMIF — contoh untuk Budi Santoso (baris 22): =SUMIF('Data Penjualan'!D5:D292,A22,'Data Penjualan'!F5:F292); Pencapaian = Total Penjualan ÷ (Target per Bulan × 6) — contoh: =C22/(VLOOKUP(A22,$I$6:$J$17,2,FALSE)*6); Peringkat dengan RANK dari kolom Pencapaian (menurun, 1 = tertinggi) — contoh: =RANK(D22,$D$22:$D$33,0).",
    "5.  Buat grafik BATANG dari blok A (kolom Wilayah + Pencapaian) dan letakkan di area berlabel “Grafik” di bawah blok C. Beri judul grafik “Pencapaian Target per Wilayah — 2026”.",
    "6.  Periksa: pencapaian tiap wilayah dan tiap sales harus persen bulat — bila ada pecahan, ada rumus yang salah. Peringkat harus 1–12 tanpa seri.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 10.000 koin + EKS-10 Lencana Analis Data diberikan sekali. Grafik harus memakai data blok A (bukan angka karangan).",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = tinggi_teks(s)
    r += 1
r += 1
catatan = "Catatan penilaian: yang diperiksa adalah blok A (Total Penjualan, Total Target, Pencapaian, Status tiap wilayah), blok B (tren 6 bulan × 4 wilayah + Total), blok C (Total Penjualan, Pencapaian, Peringkat ke-12 sales), dan grafik batang yang datanya sama dengan blok A. Satu angka salah atau grafik yang datanya tidak cocok mengurangi skor."
h_cat = tinggi_teks(catatan, minimum=45)
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan)
c.font = small_font; c.alignment = wrap
ws.row_dimensions[r].height = h_cat // 2
ws.row_dimensions[r+1].height = h_cat - h_cat // 2

# ---------- Sheet 2: Data Penjualan ----------
ds = wb.create_sheet("Data Penjualan")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
widths = [6, 16, 16, 20, 14, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:F1")
c = ds["A1"]; c.value = "Data Penjualan — Juni–November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:F2")
c = ds["A2"]; c.value = "U-18  •  Dashboard Penjualan Regional  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:F3")
c = ds["A3"]; c.value = "Data mentah 288 baris (12 sales × 6 bulan × 4 produk). Jangan ubah isinya — hitung dari sini di sheet “Dashboard”."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No", "Bulan", "Wilayah", "Sales", "Produk", "Penjualan (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(rows)
for idx, (no, bln, wil, nama, prod, nilai) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    vals = (no, bln, wil, nama, prod, nilai)
    for col, v in enumerate(vals, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col in (1, 2, 3, 5) else "left")
        if col == 6:
            c.number_format = money_fmt
            c.alignment = Alignment(vertical="center", horizontal="right")
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:F{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Dashboard ----------
db = wb.create_sheet("Dashboard")
db.sheet_properties.pageSetUpPr.fitToPage = True
db.page_setup.orientation = "landscape"; db.page_setup.paperSize = db.PAPERSIZE_A4
db.page_setup.fitToWidth = 1; db.page_setup.fitToHeight = 1
db.print_title_rows = "1:3"
for col, w in zip("ABCDEFGHIJ", [22, 20, 20, 14, 18, 20, 3, 16, 20, 20]):
    db.column_dimensions[col].width = w

db.merge_cells("A1:J1")
c = db["A1"]; c.value = "Dashboard Penjualan Regional — Juni–November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
db.row_dimensions[1].height = 30
db.merge_cells("A2:J2")
c = db["A2"]; c.value = "U-18  •  Dashboard Penjualan Regional  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
db.row_dimensions[2].height = 18
db.merge_cells("A3:J3")
c = db["A3"]; c.value = "Isi sel kuning dengan rumus dari sheet “Data Penjualan” dan tabel Target, lalu buat grafik batang di area berlabel di bawah."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
db.row_dimensions[3].height = 16

def blok_judul(ws_, baris, teks, kolom_akhir):
    ws_.merge_cells(start_row=baris, start_column=1, end_row=baris, end_column=kolom_akhir)
    c = ws_.cell(row=baris, column=1, value=teks)
    c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); c.alignment = Alignment(vertical="center")
    ws_.row_dimensions[baris].height = 20

def header_baris(ws_, baris, headers_):
    for i, h in enumerate(headers_, 1):
        c = ws_.cell(row=baris, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws_.row_dimensions[baris].height = 22

def sel_kuning(ws_, baris, kolom, fmt="General"):
    c = ws_.cell(row=baris, column=kolom, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = fmt
    c.alignment = Alignment(vertical="center", horizontal="right")
    return c

def sel_label(ws_, baris, kolom, nilai, bold=False):
    c = ws_.cell(row=baris, column=kolom, value=nilai)
    c.font = label_font if bold else body_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
    c.alignment = Alignment(vertical="center")
    return c

# ----- Blok A: Pencapaian Target per Wilayah (baris 4-9) -----
blok_judul(db, 4, "Blok A — Pencapaian Target per Wilayah", 5)
header_baris(db, 5, ["Wilayah", "Total Penjualan (Rp)", "Total Target (Rp)", "Pencapaian", "Status"])
for i, wil in enumerate(WILAYAH):
    rr = 6 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = db.cell(row=rr, column=1, value=wil); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in (2, 3):
        sel_kuning(db, rr, col, money_fmt)
    sel_kuning(db, rr, 4, pct_fmt)
    c = sel_kuning(db, rr, 5, "General")
    c.alignment = Alignment(vertical="center", horizontal="center")
    db.row_dimensions[rr].height = 18

# ----- Tabel Target (H4:J17) -----
db.merge_cells("H4:J4")
c = db["H4"]; c.value = "Tabel Target"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
c.alignment = Alignment(vertical="center")
db.row_dimensions[4].height = 20
for i, h in enumerate(["Wilayah", "Sales", "Target per Bulan (Rp)"], 8):
    c = db.cell(row=5, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
db.row_dimensions[5].height = 22
for i, (nama, wil, target, _) in enumerate(SALES):
    rr = 6 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = db.cell(row=rr, column=8, value=wil); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = db.cell(row=rr, column=9, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = db.cell(row=rr, column=10, value=target); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    db.row_dimensions[rr].height = 18

# ----- Blok B: Tren 6 Bulan per Wilayah (baris 11-18) -----
blok_judul(db, 11, "Blok B — Tren 6 Bulan per Wilayah", 6)
header_baris(db, 12, ["Bulan"] + WILAYAH + ["Total"])
for i, bln in enumerate(BULAN):
    rr = 13 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = db.cell(row=rr, column=1, value=bln); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 7):
        sel_kuning(db, rr, col, money_fmt)
    db.row_dimensions[rr].height = 18

# ----- Blok C: Peringkat Sales (baris 20-33) -----
blok_judul(db, 20, "Blok C — Peringkat Sales", 5)
header_baris(db, 21, ["Sales", "Wilayah", "Total Penjualan (Rp)", "Pencapaian", "Peringkat"])
for i, (nama, wil, _, _) in enumerate(SALES):
    rr = 22 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = db.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = db.cell(row=rr, column=2, value=wil); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    sel_kuning(db, rr, 3, money_fmt)
    sel_kuning(db, rr, 4, pct_fmt)
    c = sel_kuning(db, rr, 5, "0")
    c.alignment = Alignment(vertical="center", horizontal="center")
    db.row_dimensions[rr].height = 18

# ----- Area grafik (baris 35-46) -----
blok_judul(db, 35, "Grafik — Pencapaian Target per Wilayah (Juni–November 2026)", 6)
db.merge_cells("A36:F36")
c = db["A36"]; c.value = "Buat grafik BATANG dari blok A (kolom Wilayah + Pencapaian) dan letakkan di area ini. Judul grafik: “Pencapaian Target per Wilayah — 2026”."
c.font = body_font; c.alignment = wrap
db.row_dimensions[36].height = 28
for rr in range(37, 47):
    for col in range(1, 7):
        c = db.cell(row=rr, column=col); c.border = border
    db.row_dimensions[rr].height = 16

db.freeze_panes = "A4"
db.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json ----------
sales_harapan = []
for nama, wil, target, pct in SALES:
    tot = total_sales[nama]
    tot_target = 6 * target
    sales_harapan.append({
        "sales": nama,
        "wilayah": wil,
        "target_per_bulan": target,
        "total_penjualan": tot,
        "total_target": tot_target,
        "pencapaian": pct / 100,
        "peringkat": peringkat[nama],
    })

meta = {
    "format": "xlsx",
    "hadiah_item_eksklusif": "EKS-10 Lencana Analis Data",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-18",
    "memerlukan_grafik": True,
    "sales_harapan": sales_harapan,
    "sheets": ["Instruksi", "Data Penjualan", "Dashboard"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-18-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-18",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-18 Office Quest",
    "tren_harapan": tren_harapan,
    "type": "spreadsheet",
    "wilayah_harapan": wilayah_harapan,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(rows)} data, baris {first}..{last}")
print("Wilayah:", [(w['wilayah'], w['total_penjualan'], w['total_target'], w['pencapaian']) for w in wilayah_harapan])
print("Peringkat 1:", urut[0][0], f"({urut[0][3]}%)", "| terendah:", urut[-1][0], f"({urut[-1][3]}%)")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
