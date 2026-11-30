#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-20 Office Quest (xlsx)."""
import datetime
import json
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-20-office-quest.xlsx")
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

wb = Workbook()
wb.properties.title = "Tantangan Sedang S-20 Office Quest"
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
c = ws["A1"]; c.value = "S-20 — Audit Kecil: Selisih Kas Kasir Toko"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-20"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Dito"),
    ("Jenis", "Audit"),
    ("Hadiah", "2.500 koin + EKS-06 Lencana Auditor Muda  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Audit kasir adalah pekerjaan nyata yang sensitif; angka harus tepat."),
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
c = ws.cell(row=r, column=1, value="Selama seminggu, uang di laci kasir tiga kali tidak sama dengan catatan sistem. Dito minta dihitung selisihnya per kasir per sesi — belum tentu ada yang mengambil, bisa juga salah kembalian.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cKas Kasir\u201d. Di sana ada 63 baris kas — 3 kasir, 7 hari (2\u20138 November 2026), 3 sesi per hari (Pagi/Siang/Malam).",
    "2.  Di kolom \u201cSelisih\u201d (sel kuning), isi tiap baris dengan Kas Fisik dikurangi Kas Sistem — contoh untuk baris 5: =E5-D5. Selisih bisa negatif (fisik kurang dari sistem) — itu tetap selisih, bukan nol.",
    "3.  Di kolom \u201cStatus\u201d (sel kuning), isi tiap baris dengan rumus IF dari kolom Selisih — contoh untuk baris 5: =IF(ABS(F5)>20000,\"Selidiki\",\"Cocok\"). Yang ditandai \u201cSelidiki\u201d adalah selisih yang nilai MUTLAK-nya di atas 20.000 — kurang ATAU lebih; selisih tepat 20.000 atau -20.000 masih \u201cCocok\u201d.",
    "4.  Di blok \u201cRekap\u201d di bawah tabel, isi \u201cTotal Selisih\u201d tiap kasir dengan SUMIF — contoh untuk Ratna Dewi: =SUMIF($B$5:$B$67,$A71,$F$5:$F$67). Lalu di blok \u201cHari yang Harus Diselidiki\u201d, tulis ketiga baris yang berstatus \u201cSelidiki\u201d dengan format \u201c3 Nov 2026 \u2014 Ratna Dewi \u2014 Siang\u201d (tanggal + kasir + sesi). Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus, hadiah 2.500 koin + EKS-06 Lencana Auditor Muda diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Selisih dan Status — tiap baris harus sama dengan Kas Fisik dikurangi Kas Sistem, dan Status \u201cSelidiki\u201d hanya bila nilai mutlak selisih di atas 20.000; Total Selisih per kasir harus sama dengan jumlah selisih kasir itu; ketiga baris \u201cSelidiki\u201d harus ditulis lengkap dengan tanggal, kasir, dan sesi. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Kas Kasir ----------
ds = wb.create_sheet("Kas Kasir")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [14, 16, 10, 16, 16, 16, 14]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:G1")
c = ds["A1"]; c.value = "Kas Kasir — Fisik vs Sistem"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:G2")
c = ds["A2"]; c.value = "S-20  •  Audit Kecil: Selisih Kas Kasir Toko  •  Pemberi: Dito"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:G3")
c = ds["A3"]; c.value = "Isi kolom \u201cSelisih\u201d (kuning) dengan Kas Fisik dikurangi Kas Sistem, lalu kolom \u201cStatus\u201d (kuning) dengan IF: nilai mutlak selisih di atas 20.000 \u2192 \u201cSelidiki\u201d, selain itu \u201cCocok\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Tanggal", "Kasir", "Sesi", "Kas Sistem (Rp)", "Kas Fisik (Rp)", "Selisih (Rp)", "Status"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# 63 baris: 3 kasir x 7 hari (2-8 Nov 2026) x 3 sesi (Pagi/Siang/Malam),
# dikelompokkan per kasir, lalu per hari, lalu per sesi.
# Selisih dirancang tangan (indeks 0..62, per kasir 0..20):
# - TEPAT 3 baris "Selidiki" (|selisih| > 20.000), tersebar di 3 kasir,
#   3 hari, dan 3 sesi berbeda: Ratna 3 Nov Siang +45.000, Agus 5 Nov Pagi
#   -38.000, Lina 7 Nov Malam +27.000.
# - Jebakan batas: Ratna 5 Nov Siang tepat +20.000 dan Agus 6 Nov Pagi tepat
#   -20.000 — keduanya "Cocok" (|selisih| > 20.000, bukan >=).
# - Total selisih per kasir: Ratna 55.000, Agus -47.000, Lina 39.000 (semua beda).
KASIR = ["Ratna Dewi", "Agus Setiawan", "Lina Marlina"]
TANGGAL = [datetime.date(2026, 11, d) for d in range(2, 9)]
SESI = ["Pagi", "Siang", "Malam"]
SELISIH = {
    # Ratna Dewi (baris 0-20)
    1: 5000, 3: -3000, 4: 45000, 6: 10000, 8: -8000, 10: 20000,
    13: -15000, 16: 2000, 19: -1000,
    # Agus Setiawan (baris 21-41)
    22: -12000, 25: 7000, 28: 18000, 30: -38000, 33: -20000,
    36: 4000, 39: -6000,
    # Lina Marlina (baris 42-62)
    43: 9000, 46: -11000, 49: 14000, 52: -4000, 55: 6000,
    59: 27000, 61: -2000,
}
rng = random.Random(20261102)
rows = []
for ki, kasir in enumerate(KASIR):
    for hari in TANGGAL:
        for sesi in SESI:
            idx = ki * 21 + TANGGAL.index(hari) * 3 + SESI.index(sesi)
            sistem = rng.randint(600, 4900) * 1000
            selisih = SELISIH.get(idx, 0)
            fisik = sistem + selisih
            assert 500000 <= sistem <= 5000000, f"sistem di luar rentang: {sistem}"
            assert 500000 <= fisik <= 5000000, f"fisik di luar rentang: {fisik}"
            rows.append((hari, kasir, sesi, sistem, fisik))

first, last = 5, 4 + len(rows)
for idx, (hari, kasir, sesi, sistem, fisik) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    vals = [hari, kasir, sesi, sistem, fisik]
    for col, v in enumerate(vals, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col != 2 else "left")
        if col == 1:
            c.number_format = "dd/mm/yyyy"
        if col in (4, 5):
            c.number_format = "#,##0"
    # Kolom Selisih + Status: kosong, kuning — diisi pemain.
    for col in (6, 7):
        c = ds.cell(row=rr, column=col, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        if col == 6:
            c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# Blok Rekap: baris 68 pemisah, heading 69, header 70, jawaban 71-73.
ds.merge_cells("A69:G69")
c = ds["A69"]; c.value = "Rekap — Total Selisih per Kasir"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[69].height = 22
ds.merge_cells("A70:C70")
c = ds["A70"]; c.value = "Kasir"; c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.merge_cells("D70:G70")
c = ds["D70"]; c.value = "Total Selisih (Rp)"; c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[70].height = 22
for i, kasir in enumerate(KASIR):
    rr = 71 + i
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    c = ds.cell(row=rr, column=1, value=kasir); c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2)
    c.alignment = Alignment(vertical="center")
    ds.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=7)
    c = ds.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 18

# Blok Hari yang Harus Diselidiki: baris 74 pemisah, heading 75, jawaban 76-78.
ds.merge_cells("A75:G75")
c = ds["A75"]; c.value = "Hari yang Harus Diselidiki — tulis tanggal + kasir + sesi, satu baris per kejadian (format: \u201c3 Nov 2026 \u2014 Ratna Dewi \u2014 Siang\u201d)"
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[75].height = 22
for i in range(3):
    rr = 76 + i
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=7)
    c = ds.cell(row=rr, column=1, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.row_dimensions[rr].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:G{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

selisih_harapan = []
for (hari, kasir, sesi, sistem, fisik) in rows:
    selisih = fisik - sistem
    status = "Selidiki" if abs(selisih) > 20000 else "Cocok"
    selisih_harapan.append({
        "tanggal": hari.isoformat(), "kasir": kasir, "sesi": sesi,
        "kas_sistem": sistem, "kas_fisik": fisik,
        "selisih": selisih, "status": status,
    })
total_per_kasir = []
for kasir in KASIR:
    total = sum(e["selisih"] for e in selisih_harapan if e["kasir"] == kasir)
    total_per_kasir.append({"kasir": kasir, "total_selisih": total})
hari_selidiki = [
    {"tanggal": e["tanggal"], "kasir": e["kasir"], "sesi": e["sesi"], "selisih": e["selisih"]}
    for e in selisih_harapan if e["status"] == "Selidiki"
]
n_selidiki = len(hari_selidiki)
n_neg = sum(1 for e in selisih_harapan if e["selisih"] < 0)
n_pos = sum(1 for e in selisih_harapan if e["selisih"] > 0)
n_nol = sum(1 for e in selisih_harapan if e["selisih"] == 0)
print(f"Rows: {len(rows)} baris, baris {first}..{last}; Selidiki: {n_selidiki}, selisih bukan nol: {n_neg + n_pos} (negatif {n_neg}, positif {n_pos}), nol: {n_nol}")
print(f"Total selisih per kasir: {total_per_kasir}")
print(f"Hari diselidiki: {hari_selidiki}")

assert n_selidiki == 3, f"harus tepat 3 Selidiki, dapat {n_selidiki}"
assert len({t["total_selisih"] for t in total_per_kasir}) == 3, "total selisih per kasir harus semua beda"
assert len({(h["kasir"]) for h in hari_selidiki}) == 3, "3 Selidiki harus di kasir berbeda"
assert len({(h["tanggal"]) for h in hari_selidiki}) == 3, "3 Selidiki harus di hari berbeda"

meta = {
    "format": "xlsx",
    "hadiah_item_eksklusif": "EKS-06 Lencana Auditor Muda",
    "hadiah_koin": 2500,
    "hari_selidiki": hari_selidiki,
    "jumlah_selidiki": n_selidiki,
    "kode_tantangan": "S-20",
    "selisih_harapan": selisih_harapan,
    "sheets": ["Instruksi", "Kas Kasir"],
    "skor_minimum": 80,
    "slug": "tantangan-sedang-s-20-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-20",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-20 Office Quest",
    "total_selisih_per_kasir": total_per_kasir,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
