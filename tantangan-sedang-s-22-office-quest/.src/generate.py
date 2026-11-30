#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-22 Office Quest (xlsx).

Tiga sheet: "Instruksi", "Mutasi Stok" (98 baris mutasi 1-11 Nov 2026:
Tanggal, SKU, Jenis, Jumlah) dan "Daftar SKU" (10 SKU, kolom Stok Awal,
Penjualan Promo, Barang Masuk, Sisa Stok, Status kosong + kuning).
Generator juga menulis meta.json dari data yang sama (satu sumber kebenaran).

Aturan: Sisa = Stok Awal - Penjualan Promo + Barang Masuk.
Status = "Pesan Sekarang" bila sisa STRICTLY < Batas Aman, selain itu "Aman".
Tepat satu SKU (SKU-02) sisa tepat sama dengan Batas Aman -> "Aman".
"""
import json
import os
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-22-office-quest.xlsx")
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

# (SKU, Nama Barang, Batas Aman, Stok Awal, [Penjualan Promo], [Barang Masuk])
# Sisa = awal - jual + masuk. Semua jumlah 1-100; tidak ada sisa negatif.
# SKU-02: sisa 25 TEPAT sama dengan batas 25 -> "Aman" (jebakan batas).
sku_data = [
    ("SKU-01", "Kopi Tubruk 250 g", 20, 60, [8, 7, 15, 14, 12, 14], [6, 5, 7]),
    ("SKU-02", "Gula Pasir 1 kg", 25, 80, [13, 12, 14, 13, 13], [3, 3, 2, 2]),
    ("SKU-03", "Teh Melati 100 g", 15, 50, [3, 3, 5, 4, 5], [4, 4, 4]),
    ("SKU-04", "Biskuit Cokelat 200 g", 30, 90, [20, 19, 18, 19, 19], [4, 4, 4, 5]),
    ("SKU-05", "Permen Mint 1 pak", 40, 100, [12, 12, 12, 12, 12], [4, 4, 4, 3]),
    ("SKU-06", "Air Mineral 600 ml", 50, 95, [17, 17, 17, 17, 17], [5, 5, 5, 5]),
    ("SKU-07", "Kopi Susu Sachet", 10, 30, [3, 2, 5, 4, 4], [2, 2, 2]),
    ("SKU-08", "Mie Instan 1 dus", 20, 70, [16, 15, 16, 15, 16], [4, 3, 3, 3]),
    ("SKU-09", "Sabun Cuci Piring 800 ml", 15, 85, [8, 8, 8, 8, 8], [4, 4, 4, 3]),
    ("SKU-10", "Tisu Wajah 250 lembar", 35, 75, [7, 7, 14, 13, 14, 13], [5, 5, 5]),
]

# Jawaban harapan, dihitung dari spesifikasi di atas (bukan dari file).
harapan = []
for sku, nama, batas, awal, jual, masuk in sku_data:
    tj, tm = sum(jual), sum(masuk)
    sisa = awal - tj + tm
    status = "Pesan Sekarang" if sisa < batas else "Aman"
    harapan.append({
        "sku": sku, "nama_barang": nama, "batas_aman": batas,
        "stok_awal": awal, "penjualan_promo": tj, "barang_masuk": tm,
        "sisa_stok": sisa, "status": status,
    })
# Penjaga desain: tepat 1 SKU di batas, ada yang pesan dan ada yang aman,
# tidak ada sisa negatif.
assert sum(1 for h in harapan if h["sisa_stok"] == h["batas_aman"]) == 1
assert sum(1 for h in harapan if h["status"] == "Pesan Sekarang") == 5
assert sum(1 for h in harapan if h["status"] == "Aman") == 5
assert all(h["sisa_stok"] >= 0 for h in harapan)
assert all(1 <= a <= 100 for _, _, _, a, j, m in sku_data for a in [a] + j + m)

# ---------- Baris mutasi ----------
# Stok Awal: 1 Nov. Barang Masuk: 3, 5, 7, 9 Nov (bergiliran).
# Penjualan Promo: 10 Nov (paruh pertama) dan 11 Nov (paruh kedua).
JENIS_URUT = {"Stok Awal": 0, "Barang Masuk": 1, "Penjualan Promo": 2}
mutasi = []  # (tanggal, sku, jenis, jumlah)
for sku, nama, batas, awal, jual, masuk in sku_data:
    mutasi.append((date(2026, 11, 1), sku, "Stok Awal", awal))
    for i, jml in enumerate(masuk):
        mutasi.append((date(2026, 11, [3, 5, 7, 9][i % 4]), sku, "Barang Masuk", jml))
    tengah = (len(jual) + 1) // 2
    for i, jml in enumerate(jual):
        tgl = date(2026, 11, 10) if i < tengah else date(2026, 11, 11)
        mutasi.append((tgl, sku, "Penjualan Promo", jml))
mutasi.sort(key=lambda m: (m[0], m[1], JENIS_URUT[m[2]]))
assert len(mutasi) == 98
LAST_MUTASI = 4 + len(mutasi)  # baris terakhir mutasi = 102

wb = Workbook()
wb.properties.title = "Tantangan Sedang S-22 Office Quest"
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
c = ws["A1"]; c.value = "S-22 — Stok Gudang Saat Promo 11.11"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-22"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Miko"),
    ("Jenis", "Stok & Inventaris"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Tiga sumber angka harus digabung per SKU, bukan per baris."),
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
c = ws.cell(row=r, column=1, value="Promo 11.11 tinggal hitungan hari, dan satu hari promo bisa menghabiskan stok seminggu. Miko minta daftar barang yang harus segera dipesan ulang sebelum promo berikutnya — tapi angka stoknya tersebar di tiga jenis mutasi, jadi harus digabung dulu per SKU.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet \u201cMutasi Stok\u201d. Di sana ada 98 baris mutasi stok 1\u201311 November 2026 (Tanggal, SKU, Jenis, Jumlah). Jenisnya hanya tiga: \u201cStok Awal\u201d, \u201cPenjualan Promo\u201d, dan \u201cBarang Masuk\u201d. Stok awal tiap SKU hanya dicatat satu baris. Lalu buka sheet \u201cDaftar SKU\u201d: 10 SKU dengan Batas Aman masing-masing; kolom Stok Awal, Penjualan Promo, dan Barang Masuk masih kosong (sel kuning). Isi ketiganya dengan SUMIFS dari sheet \u201cMutasi Stok\u201d — contoh untuk SKU pertama: =SUMIFS('Mutasi Stok'!$D$5:$D$102,'Mutasi Stok'!$B$5:$B$102,$A5,'Mutasi Stok'!$C$5:$C$102,\"Stok Awal\"). Ganti \"Stok Awal\" dengan \"Penjualan Promo\" atau \"Barang Masuk\" untuk kolom lainnya.", 56),
    ("2.  Isi Sisa Stok = Stok Awal \u2212 Penjualan Promo + Barang Masuk — contoh untuk baris pertama: =D5-E5+F5.", 28),
    ("3.  Isi Status dengan IF — contoh untuk baris pertama: =IF(G5<C5,\"Pesan Sekarang\",\"Aman\"). Perhatian: SKU yang sisa stoknya TEPAT sama dengan Batas Aman TIDAK ditandai \u201cPesan Sekarang\u201d — hanya yang di bawah batas aman yang ditandai. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.", 56),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kelima kolom jawaban di sheet \u201cDaftar SKU\u201d untuk ke-10 SKU — Stok Awal, Penjualan Promo, dan Barang Masuk harus sama dengan jumlah mutasi jenis itu untuk SKU tersebut dan ditulis sebagai rumus SUMIFS (bukan angka ketikan); Sisa Stok harus sama dengan Stok Awal \u2212 Penjualan Promo + Barang Masuk; Status harus \u201cPesan Sekarang\u201d bila sisa di bawah Batas Aman dan \u201cAman\u201d bila sama atau di atasnya. Satu sel salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Mutasi Stok ----------
ms = wb.create_sheet("Mutasi Stok")
ms.sheet_properties.pageSetUpPr.fitToPage = True
ms.page_setup.orientation = "portrait"; ms.page_setup.paperSize = ms.PAPERSIZE_A4
ms.page_setup.fitToWidth = 1; ms.page_setup.fitToHeight = 1
ms.print_title_rows = "1:4"
widths = [14, 12, 18, 14]
for i, w in enumerate(widths, 1):
    ms.column_dimensions[get_column_letter(i)].width = w

ms.merge_cells("A1:D1")
c = ms["A1"]; c.value = "Mutasi Stok — 1–11 November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ms.row_dimensions[1].height = 30
ms.merge_cells("A2:D2")
c = ms["A2"]; c.value = "S-22  •  Stok Gudang Saat Promo 11.11  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ms.row_dimensions[2].height = 18
ms.merge_cells("A3:D3")
c = ms["A3"]; c.value = "Jangan mengubah data mutasi. Jawaban diisi pada sel kuning di sheet \u201cDaftar SKU\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ms.row_dimensions[3].height = 16

headers = ["Tanggal", "SKU", "Jenis", "Jumlah"]
for i, h in enumerate(headers, 1):
    c = ms.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ms.row_dimensions[4].height = 22

for idx, (tgl, sku, jenis, jml) in enumerate(mutasi, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ms.cell(row=rr, column=1, value=tgl); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "DD/MM/YYYY"
    c = ms.cell(row=rr, column=2, value=sku); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ms.cell(row=rr, column=3, value=jenis); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ms.cell(row=rr, column=4, value=jml); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = money_fmt
    ms.row_dimensions[rr].height = 16

ms.freeze_panes = "A5"
ms.auto_filter.ref = f"A4:D{LAST_MUTASI}"
ms.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Daftar SKU ----------
dk = wb.create_sheet("Daftar SKU")
dk.sheet_properties.pageSetUpPr.fitToPage = True
dk.page_setup.orientation = "landscape"; dk.page_setup.paperSize = dk.PAPERSIZE_A4
dk.page_setup.fitToWidth = 1; dk.page_setup.fitToHeight = 1
dk.print_title_rows = "1:4"
widths = [12, 30, 13, 14, 16, 14, 12, 16]
for i, w in enumerate(widths, 1):
    dk.column_dimensions[get_column_letter(i)].width = w

dk.merge_cells("A1:H1")
c = dk["A1"]; c.value = "Daftar SKU — Stok Gudang"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
dk.row_dimensions[1].height = 30
dk.merge_cells("A2:H2")
c = dk["A2"]; c.value = "S-22  •  Stok Gudang Saat Promo 11.11  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
dk.row_dimensions[2].height = 18
dk.merge_cells("A3:H3")
c = dk["A3"]; c.value = "Isi sel kuning: tiga kolom pertama dengan SUMIFS dari sheet \u201cMutasi Stok\u201d, Sisa Stok dengan pengurangan/penjumlahan, Status dengan IF."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
dk.row_dimensions[3].height = 16

headers = ["SKU", "Nama Barang", "Batas Aman", "Stok Awal", "Penjualan Promo",
           "Barang Masuk", "Sisa Stok", "Status"]
for i, h in enumerate(headers, 1):
    c = dk.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
dk.row_dimensions[4].height = 22

for idx, (sku, nama, batas, awal, jual, masuk) in enumerate(sku_data, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = dk.cell(row=rr, column=1, value=sku); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = dk.cell(row=rr, column=2, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = dk.cell(row=rr, column=3, value=batas); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = money_fmt
    # Kolom jawaban: kosong + kuning.
    for col in (4, 5, 6, 7, 8):
        c = dk.cell(row=rr, column=col)
        c.value = None
        c.fill = PatternFill("solid", fgColor=YELLOW)
        c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center")
        if col in (4, 5, 6, 7):
            c.number_format = money_fmt
    dk.row_dimensions[rr].height = 16

dk.freeze_panes = "A5"
dk.auto_filter.ref = f"A4:H{4 + len(sku_data)}"
dk.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-22",
    "sheets": ["Instruksi", "Mutasi Stok", "Daftar SKU"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-22-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-22",
    "stok_harapan": harapan,
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-22 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(mutasi)} baris mutasi, baris 5..{LAST_MUTASI}; SKU {len(sku_data)}")
for h in harapan:
    print(f"  {h['sku']}: awal {h['stok_awal']}, jual {h['penjualan_promo']}, "
          f"masuk {h['barang_masuk']}, sisa {h['sisa_stok']} (batas {h['batas_aman']}) -> {h['status']}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
