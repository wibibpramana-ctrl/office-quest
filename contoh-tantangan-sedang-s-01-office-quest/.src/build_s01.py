# -*- coding: utf-8 -*-
"""Bangun ulang S-01 mengikuti pola file M-01 hasil polesan Claude.
Data 120 baris dibaca dari file S-01 asli (tidak diubah)."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from copy import copy

SRC = "/home/hatch/workspace/goals/office-quest/files/contoh-tantangan-sedang-s-01-office-quest/contoh-tantangan-sedang-s-01-office-quest.xlsx"
OUT = SRC

DARK = "0F2A24"; CREAM = "F2EEE3"; SAGE = "8FA39B"; GOLD = "D8C28A"
YELLOW = "FFF1A8"; GREY = "4F625B"; WHITE = "FFFFFF"

thin_sage = Side(style="thin", color=SAGE)
hair_sage = Side(style="hair", color=SAGE)
med_dark = Side(style="medium", color=DARK)
med_gold_b = Side(style="medium", color=GOLD)

def F(size=11, bold=False, color=DARK):
    return Font(name="Arial", size=size, bold=bold, color=color)

fill_dark = PatternFill("solid", fgColor=DARK)
fill_sage = PatternFill("solid", fgColor=SAGE)
fill_cream = PatternFill("solid", fgColor=CREAM)
fill_white = PatternFill("solid", fgColor=WHITE)
fill_gold = PatternFill("solid", fgColor=GOLD)
fill_yellow = PatternFill("solid", fgColor=YELLOW)

al_title = Alignment(horizontal="left", vertical="center")
al_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
al_left_c = Alignment(horizontal="left", vertical="center")
al_left_wrap = Alignment(horizontal="left", vertical="center", wrap_text=True)
al_right_c = Alignment(horizontal="right", vertical="center")
al_head = Alignment(horizontal="left", vertical="bottom")
NUMFMT = "#,##0"

def border_all(side):
    return Border(left=side, right=side, top=side, bottom=side)

def style_range_border(ws, rng, border):
    from openpyxl.utils import range_boundaries
    min_c, min_r, max_c, max_r = range_boundaries(rng)
    for r in range(min_r, max_r + 1):
        for c in range(min_c, max_c + 1):
            cell = ws.cell(row=r, column=c)
            old = cell.border
            cell.border = Border(
                left=border.left if c == min_c else old.left,
                right=border.right if c == max_c else old.right,
                top=border.top if r == min_r else old.top,
                bottom=border.bottom if r == max_r else old.bottom)

def setup_sheet(ws, area, titles, fit_h):
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 9
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_h
    ws.print_area = area
    if titles:
        ws.print_title_rows = titles
    ws.page_margins.left = 0.5; ws.page_margins.right = 0.5
    ws.page_margins.top = 0.6; ws.page_margins.bottom = 0.7
    ws.page_margins.header = 0.5; ws.page_margins.footer = 0.5
    ws.print_options.horizontalCentered = True
    ws.protection.sheet = True
    ws.protection.formatCells = True
    ws.protection.insertRows = True
    ws.protection.sort = True
    ws.protection.autoFilter = False
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = False

def banner(ws, last_col, title, subtitle, note=None):
    ws.merge_cells(f"A1:{last_col}1")
    c = ws["A1"]; c.value = title
    c.font = F(16, True, CREAM); c.fill = fill_dark; c.alignment = al_title
    ws.merge_cells(f"A2:{last_col}2")
    c = ws["A2"]; c.value = subtitle
    c.font = F(10, False, DARK); c.fill = fill_sage; c.alignment = al_title
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 20
    if note:
        ws.merge_cells(f"A3:{last_col}3")
        c = ws["A3"]; c.value = note
        c.font = F(10, False, GREY); c.fill = fill_cream; c.alignment = al_left_wrap
        ws.row_dimensions[3].height = 22

def header_row(ws, row, headers, widths=None):
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = F(11, True, CREAM); c.fill = fill_dark; c.alignment = al_center
        c.border = Border(bottom=med_gold_b)
    ws.row_dimensions[row].height = 26

# ---------- baca data asli ----------
src = openpyxl.load_workbook(SRC)
dws = src["Data Penjualan"]
rows = []
for r in range(2, 122):
    rows.append(tuple(dws.cell(row=r, column=col).value for col in range(1, 7)))
assert len(rows) == 120, len(rows)

wb = openpyxl.Workbook()
wb.properties.title = "S-01 — Lembur Besar: Rekap Penjualan Bulanan per Cabang"

# ---------- Sheet Instruksi ----------
ws = wb.active
ws.title = "Instruksi"
for col in "ABCDEF":
    ws.column_dimensions[col].width = 18
banner(ws, "F",
       "S-01 — Lembur Besar: Rekap Penjualan Bulanan per Cabang",
       "Contoh Tantangan  •  Tingkat Sedang  •  Office Quest")
ws.row_dimensions[3].height = 10

meta = [
    ("Kode tantangan", "S-01"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Lembur / Rekap & Laporan"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "SUMIF pertama di katalog; total keseluruhan harus sama dengan jumlah ketiga cabang."),
]
b_thin = border_all(thin_sage)
for i, (k, v) in enumerate(meta):
    r = 4 + i
    ws.merge_cells(f"A{r}:B{r}"); ws.merge_cells(f"C{r}:F{r}")
    a = ws.cell(row=r, column=1, value=k)
    a.font = F(11, True); a.fill = fill_cream
    a.alignment = Alignment(vertical="center")
    c = ws.cell(row=r, column=3, value=v)
    c.font = F(11); c.fill = fill_white
    c.alignment = Alignment(vertical="center")
    style_range_border(ws, f"A{r}:B{r}", b_thin)
    style_range_border(ws, f"C{r}:F{r}", b_thin)
    ws.row_dimensions[r].height = 22
ws.row_dimensions[11].height = 10

def section(ws, row_head, head, body_rows):
    ws.merge_cells(f"A{row_head}:F{row_head}")
    c = ws.cell(row=row_head, column=1, value=head)
    c.font = F(12, True); c.alignment = al_head
    ws.row_dimensions[row_head].height = 24
    for j, (txt, h) in enumerate(body_rows):
        r = row_head + 1 + j
        ws.merge_cells(f"A{r}:F{r}")
        c = ws.cell(row=r, column=1, value=txt)
        c.font = F(11); c.alignment = al_left_wrap
        ws.row_dimensions[r].height = h

section(ws, 12, "Cerita", [
    ("Akhir bulan. Penjualan tiga cabang — Jakarta, Bandung, dan Surabaya — masih tercampur dalam satu tabel panjang di sheet “Data Penjualan”, dan Pak Bima butuh rekap per cabang malam ini juga.", 38),
])
ws.row_dimensions[14].height = 8
section(ws, 15, "Yang dikerjakan", [
    ("1.  Buka sheet “Data Penjualan” (tab di bagian bawah layar). Di sana ada daftar penjualan bulan November 2026: 120 baris transaksi, dari baris 5 sampai baris 124, dengan kolom Tanggal, Cabang, Produk, Harga Satuan, Jumlah, dan Total.", 53),
    ("2.  Kolom “Total (Rp)” per baris sudah terisi rumus Jumlah × Harga Satuan — tidak perlu diubah, dan jangan mengubah data apa pun di sheet itu.", 38),
    ("3.  Pindah ke sheet “Rekap”. Isi sel kuning “Total Penjualan” untuk tiap cabang (Jakarta, Bandung, Surabaya) dengan rumus SUMIF dari sheet “Data Penjualan” — satu rumus untuk tiap cabang, ganti nama cabangnya saja.", 53),
    ("4.  Isi “Total Keseluruhan” dengan rumus SUM yang menjumlahkan ketiga total cabang, lalu isi “Selisih Cek (harus 0)”: Total Keseluruhan dikurangi TOTAL KESELURUHAN di bagian bawah sheet “Data Penjualan”. Hasilnya harus 0.", 53),
    ("5.  Periksa hasilmu sendiri dengan langkah “Cek silang” di bawah, simpan file ini (Ctrl+S), lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 70 = lulus, hadiah 2.500 koin diberikan sekali.", 53),
])
ws.row_dimensions[21].height = 8
section(ws, 22, "Rumus yang dipakai", [
    ("•  =SUMIF('Data Penjualan'!B5:B124; \"Jakarta\"; 'Data Penjualan'!F5:F124)  — SUMIF menjumlahkan hanya baris yang cabangnya cocok. Tiga bagiannya: rentang yang diperiksa (kolom Cabang), kriteria (nama cabang), lalu rentang yang dijumlahkan (kolom Total).", 53),
    ("•  =SUM(B5:B7)  — Total Keseluruhan di sheet “Rekap”: jumlah ketiga total cabang di atasnya.", 23),
    ("•  =B8-'Data Penjualan'!F126  — Selisih Cek di sheet “Rekap”. Ingat: setiap rumus selalu diawali tanda sama dengan ( = ).", 38),
])
ws.row_dimensions[26].height = 8
section(ws, 27, "Cek silang — periksa hasilmu sendiri", [
    ("1.  Klik tiap sel kuning di sheet “Rekap”: di bar rumus harus tampil rumus berawalan =SUMIF( (untuk tiap cabang) atau =SUM( (untuk Total Keseluruhan), bukan angka yang diketik manual.", 53),
    ("2.  Selisih Cek harus tepat 0. Kalau belum 0, berarti ada cabang yang terlewat atau rentang SUMIF-mu belum tepat — periksa lagi sebelum mengumpulkan.", 38),
    ("3.  Cek satu cabang secara manual: di sheet “Data Penjualan”, saring kolom Cabang ke satu cabang saja, lalu blok kolom Total pada baris yang terlihat — angka “Sum” / “Jumlah” di bilah status bawah harus sama dengan total cabang itu di sheet “Rekap”. Matikan lagi saringannya sesudahnya.", 68),
    ("4.  Pastikan tidak ada saringan (filter) yang tertinggal aktif di sheet “Data Penjualan” — semua 120 baris harus terlihat. Kalau sel kuning hanya berisi tanda pagar, kolomnya kurang lebar — lebarkan kolomnya.", 53),
])
ws.row_dimensions[32].height = 8
sw = ws["A33"]; sw.fill = fill_yellow; sw.border = border_all(med_dark)
ws.merge_cells("B33:F33")
c = ws["B33"]
c.value = "Sel kuning = sel jawaban (diisi pemain). Sel lain terkunci supaya data tidak berubah tanpa sengaja."
c.font = F(11, True); c.alignment = al_left_wrap
ws.row_dimensions[33].height = 28
ws.merge_cells("A34:F34")
c = ws["A34"]
c.value = "Sheet dilindungi tanpa kata sandi. Jangan mengubah data transaksi. Bila terpaksa membuka proteksi: tab Review/Tinjau → Unprotect Sheet/Buka Proteksi Lembar."
c.font = F(9, False, GREY); c.alignment = al_left_wrap
ws.row_dimensions[34].height = 35
ws.freeze_panes = "A3"
setup_sheet(ws, "'Instruksi'!$A$1:$F$34", "1:2", 0)

# ---------- Sheet Data Penjualan ----------
ws = wb.create_sheet("Data Penjualan")
widths = {"A": 13, "B": 15, "C": 20, "D": 20, "E": 10, "F": 20}
for col, w in widths.items():
    ws.column_dimensions[col].width = w
banner(ws, "F", "Data Penjualan — November 2026",
       "S-01  •  Lembur Besar: Rekap Penjualan Bulanan per Cabang  •  Pemberi: Pak Bima",
       note="Sheet ini hanya untuk dibaca — jangan mengubah data transaksi. Jawaban diisi pada sel kuning di sheet “Rekap”.")
header_row(ws, 4, ["Tanggal", "Cabang", "Produk", "Harga Satuan (Rp)", "Jumlah", "Total (Rp)"])
for i, vals in enumerate(rows):
    r = 5 + i
    fill = fill_white if i % 2 == 0 else fill_cream
    tgl, cabang, produk, harga, jumlah, _f = vals
    data = [
        (tgl, Alignment(horizontal="center", vertical="center"), "DD/MM/YYYY"),
        (cabang, al_left_c, "General"),
        (produk, al_left_c, "General"),
        (harga, al_right_c, NUMFMT),
        (jumlah, Alignment(horizontal="center", vertical="center"), "General"),
        (f"=E{r}*D{r}", al_right_c, NUMFMT),
    ]
    for ci, (v, al, fmt) in enumerate(data, start=1):
        c = ws.cell(row=r, column=ci, value=v)
        c.font = F(11); c.fill = fill; c.alignment = al; c.number_format = fmt
        left = thin_sage if ci == 1 else None
        right = thin_sage if ci == 6 else None
        c.border = Border(left=left, right=right, bottom=hair_sage)
    ws.row_dimensions[r].height = 20
ws.row_dimensions[125].height = 12
ws.merge_cells("A126:E126")
c = ws["A126"]; c.value = "TOTAL KESELURUHAN (referensi untuk cek silang)"
c.font = F(11, True); c.fill = fill_cream; c.alignment = al_left_c
style_range_border(ws, "A126:E126", b_thin)
c = ws["F126"]; c.value = "=SUM(F5:F124)"
c.font = F(11, True); c.fill = fill_white; c.alignment = al_right_c
c.number_format = NUMFMT; c.border = b_thin
ws.row_dimensions[126].height = 24
ws.merge_cells("A127:F127")
c = ws["A127"]
c.value = "Catatan: Baris TOTAL di atas adalah referensi. Di sheet “Rekap”, Selisih Cek = Total Keseluruhan (Rekap) − TOTAL di sini, dan harus 0."
c.font = F(9, False, GREY); c.alignment = al_left_wrap
ws.row_dimensions[127].height = 22
ws.freeze_panes = "A5"
ws.auto_filter.ref = "A4:F124"
setup_sheet(ws, "'Data Penjualan'!$A$1:$F$127", "4:4", 0)

# ---------- Sheet Rekap ----------
ws = wb.create_sheet("Rekap")
for col, w in {"A": 30, "B": 26, "C": 66}.items():
    ws.column_dimensions[col].width = w
banner(ws, "C", "Rekap Penjualan — per Cabang",
       "S-01  •  Lembur Besar: Rekap Penjualan Bulanan per Cabang  •  November 2026",
       note="Sel kuning = sel jawaban. Isi hanya sel kuning dengan rumus — jangan mengetik angka manual.")
header_row(ws, 4, ["Cabang", "Total Penjualan (Rp)", "Petunjuk"])
petunjuk = {
    5: "← ISI DENGAN SUMIF: totalkan kolom Total di 'Data Penjualan' untuk cabang ini saja",
    6: "← ISI DENGAN SUMIF: totalkan kolom Total di 'Data Penjualan' untuk cabang ini saja",
    7: "← ISI DENGAN SUMIF: totalkan kolom Total di 'Data Penjualan' untuk cabang ini saja",
    8: "← ISI DENGAN SUM: jumlahkan ketiga total cabang di atas",
    9: "← ISI: Total Keseluruhan di atas − TOTAL KESELURUHAN di sheet 'Data Penjualan'. Hasilnya harus 0.",
}
labels = {5: "Jakarta", 6: "Bandung", 7: "Surabaya",
          8: "Total Keseluruhan", 9: "Selisih Cek (harus 0)"}
for r in range(5, 10):
    total_row = r >= 8
    a = ws.cell(row=r, column=1, value=labels[r])
    a.font = F(11, total_row)
    a.fill = fill_gold if r == 8 else fill_cream
    a.alignment = al_left_c
    a.border = Border(left=thin_sage, bottom=hair_sage,
                      top=thin_sage if total_row else None)
    b = ws.cell(row=r, column=2)
    b.value = None
    b.font = F(11, total_row); b.fill = fill_yellow
    b.alignment = al_right_c; b.number_format = NUMFMT
    b.border = border_all(med_dark)
    b.protection = openpyxl.styles.Protection(locked=False)
    cc = ws.cell(row=r, column=3, value=petunjuk[r])
    cc.font = F(10); cc.alignment = al_left_wrap
    cc.border = Border(right=thin_sage, bottom=hair_sage,
                       top=thin_sage if total_row else None)
    ws.row_dimensions[r].height = 28
ws.row_dimensions[9].height = 32
ws.row_dimensions[10].height = 12
sw = ws["A11"]; sw.fill = fill_yellow; sw.border = border_all(med_dark)
ws.merge_cells("B11:C11")
c = ws["B11"]
c.value = "Sel kuning = sel jawaban (diisi pemain). Sel lain terkunci supaya data tidak berubah tanpa sengaja. Selisih Cek harus 0 sebelum file dikumpulkan."
c.font = F(11, True); c.alignment = al_left_wrap
ws.row_dimensions[11].height = 28
ws.merge_cells("A12:C12")
c = ws["A12"]
c.value = "Contoh pola SUMIF (rentang mengikuti sheet “Data Penjualan”):  =SUMIF('Data Penjualan'!B5:B124; \"Jakarta\"; 'Data Penjualan'!F5:F124)   •   Skor ≥ 70 = lulus   •   Hadiah: 2.500 koin"
c.font = F(9, False, GREY); c.alignment = al_left_wrap
ws.row_dimensions[12].height = 28
ws.freeze_panes = "A5"
setup_sheet(ws, "'Rekap'!$A$1:$C$12", None, 1)

wb.active = 0
wb.save(OUT)
print("saved", OUT)
