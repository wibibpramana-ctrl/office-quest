#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-09 Office Quest (xlsx)."""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-09-office-quest.xlsx")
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
wb.properties.title = "Tantangan Sulit U-09 Office Quest"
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
c = ws["A1"]; c.value = "U-09 — Simulasi Harga Toko Miko"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-09"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Miko"),
    ("Jenis", "Keuangan & Anggaran / Analisis"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70, termasuk rekomendasi yang sesuai dengan angka hasil hitungan sendiri"),
    ("Perkiraan", "Tantangan penalaran bisnis; jawaban teks dinilai dari kesesuaian dengan tabel."),
]
r = 4
for label, val in info:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    a = ws.cell(row=r, column=1, value=label); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    b = ws.cell(row=r, column=3, value=val); b.font = body_font; b.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 18 if len(val) <= 88 else 32
    r += 1

r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Cerita"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Miko mempertimbangkan menaikkan harga 10 barang di tokonya. Sebelum memutuskan, ia ingin melihat dampaknya ke laba bila jumlah terjual tetap — naik 5% atau 10%, mana yang lebih menguntungkan, dan barang apa yang tetap rugi?")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Simulasi Harga”. Di sana ada 10 barang dengan Harga Pokok, Harga Sekarang, dan Jumlah Terjual per bulan (baris 5–14).",
    "2.  Di kolom “Laba per Unit Sekarang” (sel kuning), isi tiap baris dengan Harga Sekarang dikurangi Harga Pokok — contoh untuk baris 5: =C5-B5. Laba boleh negatif: negatif berarti barang itu saat ini rugi.",
    "3.  Di kolom “Laba Sekarang” (sel kuning), isi tiap baris dengan Laba per Unit dikali Jumlah Terjual — contoh untuk baris 5: =E5*D5.",
    "4.  Di kolom “Harga Usulan +5%” (sel kuning), isi tiap baris dengan Harga Sekarang dikali 1,05 — contoh untuk baris 5: =C5*1,05; lalu di kolom “Laba Usulan +5%” (sel kuning), isi dengan (Harga Usulan +5% dikurangi Harga Pokok) dikali Jumlah Terjual — contoh untuk baris 5: =(G5-B5)*D5.",
    "5.  Di kolom “Harga Usulan +10%” (sel kuning), isi tiap baris dengan Harga Sekarang dikali 1,10 — contoh untuk baris 5: =C5*1,10; lalu di kolom “Laba Usulan +10%” (sel kuning), isi dengan (Harga Usulan +10% dikurangi Harga Pokok) dikali Jumlah Terjual — contoh untuk baris 5: =(I5-B5)*D5.",
    "6.  Di blok “Rekap” di bawah tabel, isi ketiga total laba dengan =SUM dari kolomnya — contoh: =SUM(F5:F14) untuk Total Laba Sekarang, =SUM(H5:H14) untuk Total Laba Usulan +5%, dan =SUM(J5:J14) untuk Total Laba Usulan +10%; lalu di blok “Rekomendasi”, tulis satu kalimat rekomendasi: pilih skenario dengan total laba tertinggi, dan sebutkan barang yang tetap rugi bila ada. Jumlah terjual dianggap TETAP di semua skenario. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 70 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    lines = max(2, -(-len(s) // 100))
    ws.row_dimensions[r].height = max(28, lines * 14)
    r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Laba per Unit Sekarang, Laba Sekarang, Harga Usulan +5% dan +10%, Laba Usulan +5% dan +10% tiap barang, ketiga total laba di blok Rekap, dan rekomendasi satu kalimat — rekomendasi harus sesuai dengan angka hasil hitungan sendiri: skenario dengan total laba tertinggi yang dipilih, dan barang yang tetap rugi harus disebut bila ada. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Simulasi Harga ----------
ds = wb.create_sheet("Simulasi Harga")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [26, 16, 17, 16, 18, 16, 16, 16, 17, 16]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:J1")
c = ds["A1"]; c.value = "Simulasi Harga — Toko Miko"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:J2")
c = ds["A2"]; c.value = "U-09  •  Simulasi Harga Toko Miko  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:J3")
c = ds["A3"]; c.value = "Isi sel kuning: Laba per Unit Sekarang, Laba Sekarang, Harga Usulan +5% dan +10%, Laba Usulan +5% dan +10%. Jumlah terjual dianggap tetap di semua skenario."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

headers = ["Barang", "Harga Pokok (Rp)", "Harga Sekarang (Rp)", "Jumlah Terjual (per bulan)",
           "Laba per Unit Sekarang (Rp)", "Laba Sekarang (Rp)",
           "Harga Usulan +5% (Rp)", "Laba Usulan +5% (Rp)",
           "Harga Usulan +10% (Rp)", "Laba Usulan +10% (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 32

# Data: (barang, harga_pokok, harga_sekarang, jumlah_terjual).
# Rancangan: tepat 3 barang rugi sekarang (No 8, 9, 10). Dari ketiganya, tepat 1
# (No 8, Kopi Bubuk Premium) masih rugi di +5% tapi untung di +10%; 2 lainnya
# (No 9 Teh Hijau Sachet, No 10 Susu UHT 1 L) tetap rugi bahkan di +10%.
# Harga Sekarang kelipatan 1.000 -> harga usulan +5% kelipatan 50, +10% kelipatan 100.
barang = [
    ("Kopi Tubruk 250g", 18000, 25000, 120),
    ("Kopi Susu Sachet", 12000, 15000, 200),
    ("Gula Pasir 1 kg", 17000, 20000, 150),
    ("Teh Melati", 8000, 12000, 100),
    ("Biskuit Cokelat", 10000, 14000, 80),
    ("Permen Mint", 5000, 8000, 180),
    ("Air Mineral 600 ml", 3000, 5000, 160),
    ("Kopi Bubuk Premium", 43000, 40000, 60),
    ("Teh Hijau Sachet", 35000, 30000, 50),
    ("Susu UHT 1 L", 18000, 15000, 90),
]
first, last = 5, 4 + len(barang)
for idx, row in enumerate(barang, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate(row, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col > 1 else "left")
        if col in (2, 3):
            c.number_format = "#,##0"
    # Kolom E-J: kosong, kuning — diisi pemain.
    for col in range(5, 11):
        c = ds.cell(row=rr, column=col, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:J{last}"

# Blok Rekap: baris 15 kosong pemisah, heading baris 16, total baris 17-19.
ds.merge_cells("A16:J16")
c = ds["A16"]; c.value = "Rekap — Total Laba per Skenario"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
rekap = [
    ("Total Laba Sekarang", 5, 6),       # label A17:E17, jawaban F17 (=SUM kolom F)
    ("Total Laba Usulan +5%", 7, 8),     # label A18:G18, jawaban H18 (=SUM kolom H)
    ("Total Laba Usulan +10%", 9, 10),   # label A19:I19, jawaban J19 (=SUM kolom J)
]
for i, (label, last_label_col, jawab_col) in enumerate(rekap):
    rr = 17 + i
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=last_label_col)
    c = ds.cell(row=rr, column=1, value=label); c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2)
    c.border = border; c.alignment = Alignment(vertical="center")
    for col in range(2, last_label_col + 1):
        cc = ds.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    c = ds.cell(row=rr, column=jawab_col, value=None); c.fill = PatternFill("solid", fgColor=YELLOW)
    c.border = border; c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 18

# Blok Rekomendasi: baris 20 kosong pemisah, heading baris 21, jawaban baris 22.
ds.merge_cells("A21:J21")
c = ds["A21"]; c.value = "Rekomendasi"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.merge_cells("A22:C22")
c = ds.cell(row=22, column=1, value="Rekomendasi (satu kalimat)"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border; c.alignment = Alignment(vertical="center", wrap_text=True)
for col in range(2, 4):
    cc = ds.cell(row=22, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
ds.merge_cells("D22:J22")
c = ds.cell(row=22, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW)
c.border = border; c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[22].height = 42

ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran dengan generator) ----------
# Harga usulan dihitung dengan aritmetika bulat (bukan float) supaya tidak ada
# artefak desimal: Harga Sekarang kelipatan 1.000 -> +5% = S*105//100, +10% = S*110//100.
barang_harapan = []
for nama, pokok, sekarang, qty in barang:
    lpu = sekarang - pokok
    laba = lpu * qty
    h5 = sekarang * 105 // 100
    l5 = (h5 - pokok) * qty
    h10 = sekarang * 110 // 100
    l10 = (h10 - pokok) * qty
    barang_harapan.append({
        "barang": nama,
        "laba_per_unit_sekarang": lpu,
        "laba_sekarang": laba,
        "harga_usulan_5": h5,
        "laba_usulan_5": l5,
        "harga_usulan_10": h10,
        "laba_usulan_10": l10,
    })
total_laba_sekarang = sum(b["laba_sekarang"] for b in barang_harapan)
total_laba_5 = sum(b["laba_usulan_5"] for b in barang_harapan)
total_laba_10 = sum(b["laba_usulan_10"] for b in barang_harapan)
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-09",
    "sheets": ["Instruksi", "Simulasi Harga"],
    "skor_minimum": 70,
    "slug": "tantangan-sulit-u-09-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-09",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-09 Office Quest",
    "type": "spreadsheet",
    "barang_harapan": barang_harapan,
    "total_laba_sekarang": total_laba_sekarang,
    "total_laba_5": total_laba_5,
    "total_laba_10": total_laba_10,
    "rekomendasi_arah": "Naikkan harga 10%: total laba 4.651.000 (tertinggi, vs 3.710.500 di +5% dan 2.770.000 sekarang). Catatan: Teh Hijau Sachet dan Susu UHT 1 L tetap rugi bahkan di +10% dan perlu ditinjau terpisah (turunkan harga pokoknya atau hentikan).",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Barang: {len(barang)} baris, baris {first}..{last}")
print(f"Total laba sekarang: {total_laba_sekarang}; +5%: {total_laba_5}; +10%: {total_laba_10}")
wb.save(OUT)
print("Saved:", OUT)
