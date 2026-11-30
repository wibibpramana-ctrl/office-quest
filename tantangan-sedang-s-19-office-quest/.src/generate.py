#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-19 Office Quest (xlsx)."""
import json
import os
import random
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-19-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sedang S-19 Office Quest"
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
c = ws["A1"]; c.value = "S-19 — Rekap Retur Barang E-Commerce"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-19"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Jio"),
    ("Jenis", "Logistik"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Persen retur adalah angka yang benar-benar dipakai tim e-commerce."),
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
c = ws.cell(row=r, column=1, value="Setelah promo besar, retur menumpuk. Jio minta gudang tahu produk mana yang paling sering dikembalikan dan kenapa, sebelum stoknya dipesan lagi — jadi ia minta 120 pesanan terakhir dihitung: berapa retur per produk, persen retur tiap produk, dan alasan retur yang paling sering muncul.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet \u201cRetur\u201d. Di sana ada 120 baris pesanan (No Pesanan, Produk, Status \u2014 \u201cTerkirim\u201d atau \u201cRetur\u201d, Alasan Retur \u2014 hanya terisi bila Status \u201cRetur\u201d), plus blok \u201cRekap\u201d di bawah tabel yang masih kosong.", 42),
    ('2.  Di blok \u201cRekap\u201d, isi \u201cTotal Penjualan\u201d tiap produk dengan rumus COUNTIF \u2014 contoh untuk baris pertama Rekap (nama produk di A128): =COUNTIF($B$5:$B$124,$A128). Lalu isi \u201cJumlah Retur\u201d dengan COUNTIFS (Produk + Status \u201cRetur\u201d) \u2014 contoh: =COUNTIFS($B$5:$B$124,$A128,$C$5:$C$124,"Retur").', 56),
    ('3.  Isi \u201c% Retur\u201d dengan pembagian Jumlah Retur \u00f7 Total Penjualan \u2014 contoh: =D128/C128 (format sel sudah persen), lalu isi \u201cStatus\u201d dengan IF \u2014 contoh: =IF(E128>10%,"Periksa","Aman"). PERHATIAN: produk dengan persen retur TEPAT 10% TIDAK ditandai \u201cPeriksa\u201d \u2014 hanya yang DI ATAS 10% yang \u201cPeriksa\u201d.', 56),
    ("4.  Di baris terakhir Rekap, \u201cAlasan Retur Terbanyak\u201d, TULIS nama alasan yang paling sering muncul di kolom Alasan Retur sebagai teks (bukan rumus) \u2014 hitung dulu berapa kali tiap alasan muncul.", 42),
    ("5.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.", 28),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok Rekap \u2014 tiap Total Penjualan harus sama dengan hitungan COUNTIF, tiap Jumlah Retur sama dengan hitungan COUNTIFS (Produk + Status \u201cRetur\u201d), tiap % Retur sama dengan Jumlah Retur \u00f7 Total Penjualan, tiap Status \u201cPeriksa\u201d hanya bila % Retur di atas 10% (tepat 10% = \u201cAman\u201d), dan \u201cAlasan Retur Terbanyak\u201d harus nama alasan yang paling sering muncul. Satu baris salah mengurangi skor; syarat lulus skor \u2265 70.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Retur ----------
ds = wb.create_sheet("Retur")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
widths = [16, 26, 14, 26, 14, 14]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:F1")
c = ds["A1"]; c.value = "Retur — Pesanan Setelah Promo"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:F2")
c = ds["A2"]; c.value = "S-19  •  Rekap Retur Barang E-Commerce  •  Pemberi: Jio"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:F3")
c = ds["A3"]; c.value = "Hitung retur per produk di blok \u201cRekap\u201d di bawah tabel. Kolom Alasan Retur hanya terisi bila Status \u201cRetur\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No Pesanan", "Produk", "Status", "Alasan Retur"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

# Rencana data: 8 produk, 120 baris. (produk, total, retur, {alasan: jumlah})
# Persen retur semuanya bilangan bulat persen; tepat satu produk = 10%
# (Tas Selempang Kanvas -> "Aman", jebakan batas); ada produk di atas dan
# di bawah 10%. Alasan terbanyak "Salah ukuran" 6, unggul 2 dari "Rusak" 4.
PLAN = [
    ("Kaos Polos Hitam", 20, 3, {"Salah ukuran": 2, "Rusak": 1}),
    ("Celana Jeans Slim", 20, 1, {"Tidak sesuai deskripsi": 1}),
    ("Hoodie Polos Abu", 20, 4, {"Rusak": 2, "Salah ukuran": 1, "Terlambat": 1}),
    ("Kemeja Flanel Kotak", 15, 3, {"Salah ukuran": 2, "Terlambat": 1}),
    ("Sepatu Sneakers Putih", 15, 0, {}),
    ("Tas Selempang Kanvas", 10, 1, {"Salah ukuran": 1}),
    ("Topi Baseball Hitam", 10, 2, {"Rusak": 1, "Tidak sesuai deskripsi": 1}),
    ("Jam Tangan Kulit", 10, 0, {}),
]
assert sum(t for _, t, _, _ in PLAN) == 120
assert all(10 <= t <= 20 for _, t, _, _ in PLAN)
for produk, total, retur, alasan in PLAN:
    assert sum(alasan.values()) == retur, produk
    assert Fraction(retur, total) * 100 == int(Fraction(retur, total) * 100), produk

RETUR = "Retur"; KIRIM = "Terkirim"

pairs = []
for produk, total, retur, alasan in PLAN:
    retur_alasan = []
    for a, n in alasan.items():
        retur_alasan.extend([a] * n)
    assert len(retur_alasan) == retur
    pairs.extend([(produk, RETUR, a) for a in retur_alasan])
    pairs.extend([(produk, KIRIM, None)] * (total - retur))
rng = random.Random(619)
rng.shuffle(pairs)
assert len(pairs) == 120

FIRST = 5
LAST = FIRST + len(pairs) - 1  # 124
for i, (produk, status, alasan) in enumerate(pairs):
    row = FIRST + i
    fill = PatternFill("solid", fgColor=CREAM) if (row % 2 == 1) else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate((f"ORD-{i + 1:03d}", produk, status, alasan), 1):
        c = ds.cell(row=row, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col in (1, 3) else "left")
    ds.row_dimensions[row].height = 16

# ---------- Blok Rekap ----------
# Baris 125 kosong pemisah, heading 126, header 127, jawaban 128-135
# (8 produk, urutan abjad), baris 136 "Alasan Retur Terbanyak".
# Rekap: Produk digabung A:B, Total Penjualan C, Jumlah Retur D,
# % Retur E (format 0%), Status F. Keempat sel jawaban kuning kosong.
REKAP_FIRST = 128
ds.merge_cells(start_row=126, start_column=1, end_row=126, end_column=6)
c = ds.cell(row=126, column=1, value="Rekap — Retur per Produk")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[126].height = 20

rekap_headers = ["Produk", "Total Penjualan", "Jumlah Retur", "% Retur", "Status"]
ds.merge_cells(start_row=127, start_column=1, end_row=127, end_column=2)
for col, h in [(1, "Produk"), (3, "Total Penjualan"), (4, "Jumlah Retur"), (5, "% Retur"), (6, "Status")]:
    c = ds.cell(row=127, column=col, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
cc = ds.cell(row=127, column=2); cc.fill = PatternFill("solid", fgColor=GREEN); cc.border = border
ds.row_dimensions[127].height = 22

produk_rekap = sorted(p for p, _, _, _ in PLAN)
totals = {}
returs = {}
for produk, status, _ in pairs:
    totals[produk] = totals.get(produk, 0) + 1
    if status == RETUR:
        returs[produk] = returs.get(produk, 0) + 1
for p in totals:
    returs.setdefault(p, 0)

retur_harapan = []
for j, produk in enumerate(produk_rekap):
    rr = REKAP_FIRST + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    c = ds.cell(row=rr, column=1, value=produk); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    cc = ds.cell(row=rr, column=2); cc.fill = fill; cc.border = border
    # Sel jawaban: kosong, kuning — diisi pemain.
    for col, fmt in [(3, "#,##0"), (4, "#,##0"), (5, "0%"), (6, None)]:
        c = ds.cell(row=rr, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        if fmt:
            c.number_format = fmt
    ds.row_dimensions[rr].height = 16
    persen = Fraction(returs[produk], totals[produk])
    status = "Periksa" if persen > Fraction(1, 10) else "Aman"
    retur_harapan.append({
        "produk": produk,
        "total_penjualan": totals[produk],
        "jumlah_retur": returs[produk],
        "persen_retur": float(persen),
        "status": status,
    })

# Baris terakhir Rekap: alasan retur terbanyak (jawaban teks).
rr = REKAP_FIRST + 8  # 136
fill = PatternFill("solid", fgColor=CREAM)
ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=5)
c = ds.cell(row=rr, column=1, value="Alasan Retur Terbanyak"); c.font = label_font; c.fill = fill; c.border = border
c.alignment = Alignment(vertical="center")
for col in range(2, 6):
    cc = ds.cell(row=rr, column=col); cc.fill = fill; cc.border = border
c = ds.cell(row=rr, column=6, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:D{LAST}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

alasan_hitung = {}
for _, status, alasan in pairs:
    if status == RETUR:
        alasan_hitung[alasan] = alasan_hitung.get(alasan, 0) + 1
alasan_terbanyak = max(alasan_hitung, key=alasan_hitung.get)
jumlah_alasan_harapan = [{"alasan": a, "jumlah": n} for a, n in sorted(alasan_hitung.items(), key=lambda kv: -kv[1])]

meta = {
    "alasan_retur_terbanyak": alasan_terbanyak,
    "format": "xlsx",
    "hadiah_koin": 2500,
    "jumlah_alasan_harapan": jumlah_alasan_harapan,
    "kode_tantangan": "S-19",
    "retur_harapan": retur_harapan,
    "sheets": ["Instruksi", "Retur"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-19-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-19",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-19 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

print(f"Rows: {len(pairs)} baris pesanan, baris {FIRST}..{LAST}; Rekap baris {REKAP_FIRST}..{REKAP_FIRST + 8}; total retur: {sum(returs.values())}")
print("Retur per produk:", [(p, totals[p], returs[p], f"{float(Fraction(returs[p], totals[p]) * 100):g}%") for p in produk_rekap])
print("Alasan retur:", jumlah_alasan_harapan)
print("Alasan terbanyak:", alasan_terbanyak)
wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
