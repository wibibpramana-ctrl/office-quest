#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-16 Office Quest (xlsx).

Tiga sheet: "Instruksi", "Pesanan" (80 pesanan, kolom Potongan Platform,
Ongkir, dan Uang Bersih kosong + kuning), dan "Tabel Ongkir" (5 wilayah).
Generator juga menulis meta.json dari data yang sama (satu sumber kebenaran).
"""
import json
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-16-office-quest.xlsx")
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

# Tabel Ongkir: 5 wilayah (sama seperti S-06). Ongkir kelipatan 1.000,
# rentang 10.000-40.000, semua berbeda.
ongkir = [
    ("Jakarta", 12000),
    ("Bandung", 15000),
    ("Surabaya", 22000),
    ("Medan", 35000),
    ("Makassar", 28000),
]
ongkir_map = dict(ongkir)
assert len(set(v for _, v in ongkir)) == 5
assert all(10000 <= v <= 40000 and v % 1000 == 0 for _, v in ongkir)

# Pesanan: 80 baris, tiap wilayah tepat 16x, urutan diacak (Random(16));
# Total Penjualan kelipatan 1.000, rentang 50.000-500.000 (Random(1616)).
wilayah = [w for w, _ in ongkir] * 16
random.Random(16).shuffle(wilayah)
total = [random.Random(1616).randint(50, 500) * 1000 for _ in range(80)]
assert len(wilayah) == 80 and len(total) == 80
assert all(50000 <= t <= 500000 and t % 1000 == 0 for t in total)

pesanan = []
for idx, (w, t) in enumerate(zip(wilayah, total), 1):
    potongan = t * 5 // 100
    ong = ongkir_map[w]
    bersih = t - potongan - ong
    assert bersih > 0, (idx, w, t, potongan, ong, bersih)
    pesanan.append({
        "no_pesanan": f"ORD-{idx:03d}",
        "wilayah": w,
        "total_penjualan": t,
        "potongan_platform": potongan,
        "ongkir": ong,
        "uang_bersih": bersih,
    })

total_kotor = sum(p["total_penjualan"] for p in pesanan)
total_bersih = sum(p["uang_bersih"] for p in pesanan)
selisih = total_kotor - total_bersih
assert selisih == sum(p["potongan_platform"] + p["ongkir"] for p in pesanan)

wb = Workbook()
wb.properties.title = "Tantangan Sedang S-16 Office Quest"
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
c = ws["A1"]; c.value = "S-16 — Rekap Penjualan Marketplace UMKM"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-16"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Rina"),
    ("Jenis", "Keuangan & Anggaran"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Kasus paling sering dialami penjual online sungguhan."),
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
c = ws.cell(row=r, column=1, value="Seorang penjual UMKM berjualan di marketplace, tapi uang yang masuk ke rekeningnya selalu lebih kecil dari total penjualan — ada potongan biaya platform dan ongkir yang harus dihitung. Rina minta rekap 80 pesanan sebulan ini dihitung sampai bersih, supaya penjual itu tahu berapa uang yang benar-benar diterimanya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cPesanan\u201d. Di sana ada 80 pesanan (No Pesanan, Wilayah, Total Penjualan); kolom Potongan Platform, Ongkir, dan Uang Bersih masih kosong (sel kuning). Isi kolom Potongan Platform dengan 5% \u00d7 Total Penjualan — contoh untuk baris pertama: =C5*5%.",
    "2.  Isi kolom Ongkir dengan VLOOKUP dari sheet \u201cTabel Ongkir\u201d berdasarkan Wilayah — contoh untuk baris pertama: =VLOOKUP(B5,'Tabel Ongkir'!$A$5:$B$9,2,FALSE). Pakai FALSE supaya cocok persis. Wilayah di Pesanan sengaja diacak, jadi jangan menebak ongkir dari urutan — pakai VLOOKUP.",
    "3.  Isi kolom Uang Bersih dengan Total Penjualan \u2212 Potongan Platform \u2212 Ongkir — contoh untuk baris pertama: =C5-D5-E5.",
    "4.  Isi blok Rekap di bawah tabel: \u201cTotal Kotor\u201d dengan =SUM dari kolom Total Penjualan, \u201cTotal Bersih\u201d dengan =SUM dari kolom Uang Bersih, dan \u201cSelisih Kotor \u2212 Bersih\u201d dengan Total Kotor \u2212 Total Bersih.",
    "5.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah Potongan Platform (5% dari Total Penjualan), Ongkir (sesuai Tabel Ongkir berdasarkan Wilayah), dan Uang Bersih (Total \u2212 Potongan \u2212 Ongkir) di ke-80 pesanan, ditambah Total Kotor, Total Bersih, dan Selisih di blok Rekap. Satu angka salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Pesanan ----------
ps = wb.create_sheet("Pesanan")
ps.sheet_properties.pageSetUpPr.fitToPage = True
ps.page_setup.orientation = "landscape"; ps.page_setup.paperSize = ps.PAPERSIZE_A4
ps.page_setup.fitToWidth = 1; ps.page_setup.fitToHeight = 0
ps.print_title_rows = "1:4"
widths = [12, 16, 20, 22, 20, 20]
for i, w in enumerate(widths, 1):
    ps.column_dimensions[get_column_letter(i)].width = w

ps.merge_cells("A1:F1")
c = ps["A1"]; c.value = "Pesanan Marketplace — Rekap Sebulan"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ps.row_dimensions[1].height = 30
ps.merge_cells("A2:F2")
c = ps["A2"]; c.value = "S-16  •  Rekap Penjualan Marketplace UMKM  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ps.row_dimensions[2].height = 18
ps.merge_cells("A3:F3")
c = ps["A3"]; c.value = "Isi sel kuning: Potongan Platform 5% dari Total Penjualan, Ongkir dengan VLOOKUP dari sheet \u201cTabel Ongkir\u201d, Uang Bersih = Total \u2212 Potongan \u2212 Ongkir."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ps.row_dimensions[3].height = 16

headers = ["No Pesanan", "Wilayah", "Total Penjualan (Rp)", "Potongan Platform (Rp)", "Ongkir (Rp)", "Uang Bersih (Rp)"]
for i, h in enumerate(headers, 1):
    c = ps.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ps.row_dimensions[4].height = 22

first, last = 5, 4 + len(pesanan)
for idx, p in enumerate(pesanan, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ps.cell(row=rr, column=1, value=p["no_pesanan"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ps.cell(row=rr, column=2, value=p["wilayah"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ps.cell(row=rr, column=3, value=p["total_penjualan"]); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt
    c.alignment = Alignment(vertical="center", horizontal="right")
    # Kolom jawaban: kosong + kuning, format angka ribuan.
    for col in (4, 5, 6):
        c = ps.cell(row=rr, column=col)
        c.value = None
        c.fill = PatternFill("solid", fgColor=YELLOW)
        c.border = border
        c.number_format = money_fmt
        c.alignment = Alignment(vertical="center", horizontal="right")
    ps.row_dimensions[rr].height = 16

# Blok Rekap: baris pemisah, heading, 3 baris jawaban (label A:E, jawaban F).
rekap_sep = last + 1
rekap_head = last + 2
rekap_first = last + 3
rekap_labels = ["Total Kotor", "Total Bersih", "Selisih Kotor \u2212 Bersih"]
for i, label in enumerate(rekap_labels):
    rr = rekap_first + i
    ps.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=5)
    c = ps.cell(row=rr, column=1, value=label); c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 6):
        c2 = ps.cell(row=rr, column=col); c2.fill = PatternFill("solid", fgColor=CREAM2); c2.border = border
    c = ps.cell(row=rr, column=6)
    c.value = None
    c.fill = PatternFill("solid", fgColor=YELLOW)
    c.border = border
    c.number_format = money_fmt
    c.alignment = Alignment(vertical="center", horizontal="right")
    ps.row_dimensions[rr].height = 18
ps.merge_cells(start_row=rekap_head, start_column=1, end_row=rekap_head, end_column=6)
c = ps.cell(row=rekap_head, column=1, value="Rekap \u2014 Kotor vs Bersih"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
c.alignment = Alignment(vertical="center")

ps.freeze_panes = "A5"
ps.auto_filter.ref = f"A4:F{last}"
ps.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Tabel Ongkir ----------
to = wb.create_sheet("Tabel Ongkir")
to.sheet_properties.pageSetUpPr.fitToPage = True
to.page_setup.orientation = "portrait"; to.page_setup.paperSize = to.PAPERSIZE_A4
to.page_setup.fitToWidth = 1; to.page_setup.fitToHeight = 1
to.print_title_rows = "1:4"
for i, w in enumerate([20, 26], 1):
    to.column_dimensions[get_column_letter(i)].width = w

to.merge_cells("A1:B1")
c = to["A1"]; c.value = "Tabel Ongkir — per Pesanan"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
to.row_dimensions[1].height = 30
to.merge_cells("A2:B2")
c = to["A2"]; c.value = "S-16  •  Ongkir per wilayah  •  Sumber: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
to.row_dimensions[2].height = 18
to.merge_cells("A3:B3")
c = to["A3"]; c.value = "Tabel ini lengkap dan benar. Ambil ongkir dari sini dengan VLOOKUP berdasarkan Wilayah."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
to.row_dimensions[3].height = 16

for i, h in enumerate(["Wilayah", "Ongkir per Pesanan (Rp)"], 1):
    c = to.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
to.row_dimensions[4].height = 22

for idx, (w, ong) in enumerate(ongkir, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = to.cell(row=rr, column=1, value=w); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = to.cell(row=rr, column=2, value=ong); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt
    c.alignment = Alignment(vertical="center", horizontal="right")
    to.row_dimensions[rr].height = 16

to.freeze_panes = "A5"
to.auto_filter.ref = f"A4:B{4 + len(ongkir)}"
to.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-16",
    "pesanan_harapan": pesanan,
    "selisih_kotor_bersih": selisih,
    "sheets": ["Instruksi", "Pesanan", "Tabel Ongkir"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-16-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-16",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-16 Office Quest",
    "total_bersih": total_bersih,
    "total_kotor": total_kotor,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(pesanan)} pesanan, baris {first}..{last}; ongkir {len(ongkir)} wilayah")
print(f"Total kotor: {total_kotor}; total bersih: {total_bersih}; selisih: {selisih}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
