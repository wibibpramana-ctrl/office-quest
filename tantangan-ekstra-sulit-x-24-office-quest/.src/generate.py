#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-24 Office Quest (xlsx).

Simulasi Gangguan Rantai Pasok Tiga Skenario — 6 bulan, 6 produk,
2 kelompok (Kritis / Tidak Kritis).
Pola batch M-02/M-03/M-04 (palet Forest Cream, subjudul "Status: DRAFT",
0 rumus terisi; pemain menulis rumusnya sendiri). Generator sekaligus
menulis meta.json (satu sumber kebenaran, dari data yang sama).

ATURAN KONSTRUKSI (model biaya harapan / expected cost, 6 bulan):
- Parameter (Tabel 2, sheet Data Rantai Pasok): Probabilitas Gangguan
  30% (0.3), Lama Gangguan 2 bulan, Stok Pengaman 2 bulan permintaan,
  Biaya Simpan 1% per bulan atas nilai stok, Periode 6 bulan.
- (A) Stok Pengaman: Nilai Stok = Permintaan per Bulan x Stok Pengaman
  (bulan) x Harga Beli Utama; Biaya A = Nilai Stok x Biaya Simpan per
  bulan x 6 bulan. Stoknya sendiri akhirnya terjual, jadi yang dihitung
  hanya biaya simpannya.
- (B) Supplier Cadangan, dipakai HANYA bila gangguan terjadi, selama
  Lama Gangguan: Biaya B = Probabilitas x (Harga Cadangan - Harga
  Utama) x Permintaan per Bulan x Lama Gangguan.
- (C) Terima Risiko: bila gangguan terjadi, penjualan hilang selama
  Lama Gangguan (margin per unit hilang): Biaya C = Probabilitas x
  Margin per Unit x Permintaan per Bulan x Lama Gangguan, dengan
  Margin = Harga Jual - Harga Beli Utama.
- Kolom Waktu Tunggu (Utama/Cadangan) adalah data pendukung konteks:
  menjelaskan kenapa stok pengaman 2 bulan dan kenapa gangguan
  2 bulan — TIDAK masuk rumus biaya (pola X-11: kolom Jam Mesin).

DESAIN ANGKA (semua biaya bilangan bulat rupiah; ditune sampai hasil
di bawah tercapai — asersi di bawah gagal keras bila dilanggar):
- Kelompok Kritis (margin TEBAL: 180.000-450.000/unit) memilih
  skenario A — Stok Pengaman: total A Rp29.400.000 < B Rp41.400.000
  < C Rp207.000.000 (jarak termurah ke kedua 40,8%).
- Kelompok Tidak Kritis (margin TIPIS: 1.000-4.000/unit) memilih
  skenario C — Terima Risiko: total C Rp9.000.000 < B Rp12.900.000
  < A Rp15.720.000 (jarak termurah ke kedua 43,3%).
- Dua kelompok BERBEDA jawabannya (inilah nilai kasusnya); Total
  Biaya Harapan Rp38.400.000; Penghematan vs Skenario Termahal
  Rp184.320.000.
"""
import json
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-24-office-quest.xlsx")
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
money_fmt = "#,##0"
pct_fmt = "0%"
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left_mid = Alignment(horizontal="left", vertical="center", wrap_text=True)
right_mid = Alignment(horizontal="right", vertical="center")

# ---------------- Data ----------------
# (produk, kelompok, permintaan/bln, harga jual, harga utama, harga cadangan,
#  waktu tunggu utama (bln), waktu tunggu cadangan (bln))
PRODUK = [
    ("Komponen Mesin Presisi", "Kritis", 400, 500_000, 200_000, 260_000, 3, 1),
    ("Modul Kontrol Elektronik", "Kritis", 300, 800_000, 350_000, 450_000, 4, 2),
    ("Bahan Kimia Khusus", "Kritis", 500, 300_000, 120_000, 150_000, 2, 1),
    ("Karton Kemasan", "Tidak Kritis", 2_000, 25_000, 22_000, 26_000, 2, 1),
    ("Paku & Sekrup", "Tidak Kritis", 1_500, 40_000, 36_000, 41_000, 3, 1),
    ("Label & Stiker", "Tidak Kritis", 3_000, 12_000, 11_000, 13_000, 1, 1),
]
PROB = Fraction(3, 10)          # 30% gangguan dalam 6 bulan
LAMA_GANGGUAN = 2               # bulan
STOK_PENGAMAN = 2               # bulan permintaan
BIAYA_SIMPAN = Fraction(1, 100)  # 1% per bulan atas nilai stok
PERIODE = 6                     # bulan

# ---------------- Hitung jawaban (Fraction) ----------------
produk_harapan = []
tot = {"Kritis": [Fraction(0)] * 3, "Tidak Kritis": [Fraction(0)] * 3}
for nama, kl, d, hj, hu, hc, wtu, wtc in PRODUK:
    margin = hj - hu
    nilai_stok = d * STOK_PENGAMAN * hu
    biaya_a = Fraction(nilai_stok) * BIAYA_SIMPAN * PERIODE
    biaya_b = PROB * (hc - hu) * d * LAMA_GANGGUAN
    biaya_c = PROB * margin * d * LAMA_GANGGUAN
    produk_harapan.append({
        "produk": nama,
        "kelompok": kl,
        "permintaan_6_bulan": d * PERIODE,
        "margin_per_unit": margin,
        "nilai_stok": nilai_stok,
        "biaya_a": int(biaya_a),
        "biaya_b": int(biaya_b),
        "biaya_c": int(biaya_c),
    })
    for i, v in enumerate((biaya_a, biaya_b, biaya_c)):
        tot[kl][i] += v

kelompok_harapan = []
for kl in ("Kritis", "Tidak Kritis"):
    a, b, c = (int(v) for v in tot[kl])
    terpilih = min((("A — Stok Pengaman", a), ("B — Supplier Cadangan", b),
                    ("C — Terima Risiko", c)), key=lambda x: x[1])[0]
    kelompok_harapan.append({
        "kelompok": kl,
        "total_a": a,
        "total_b": b,
        "total_c": c,
        "skenario_terpilih": terpilih,
    })

rekap_harapan = {
    "skenario_kritis": kelompok_harapan[0]["skenario_terpilih"],
    "skenario_tidak_kritis": kelompok_harapan[1]["skenario_terpilih"],
    "total_biaya_harapan": kelompok_harapan[0]["total_" + kelompok_harapan[0]["skenario_terpilih"][0].lower()]
                            + kelompok_harapan[1]["total_" + kelompok_harapan[1]["skenario_terpilih"][0].lower()],
    "penghematan_vs_termahal": (
        max(kelompok_harapan[0]["total_a"], kelompok_harapan[0]["total_b"], kelompok_harapan[0]["total_c"])
        + max(kelompok_harapan[1]["total_a"], kelompok_harapan[1]["total_b"], kelompok_harapan[1]["total_c"])
    ),
}
rekap_harapan["penghematan_vs_termahal"] -= rekap_harapan["total_biaya_harapan"]

# ---------------- Asersi desain ----------------
assert kelompok_harapan[0]["skenario_terpilih"] == "A — Stok Pengaman", kelompok_harapan[0]
assert kelompok_harapan[1]["skenario_terpilih"] == "C — Terima Risiko", kelompok_harapan[1]
assert kelompok_harapan[0]["skenario_terpilih"] != kelompok_harapan[1]["skenario_terpilih"], "kelompok sama jawabannya"
for kh in kelompok_harapan:
    vals = sorted((kh["total_a"], kh["total_b"], kh["total_c"]))
    assert Fraction(vals[1] - vals[0], vals[0]) >= Fraction(1, 10), f"jarak tipis di {kh['kelompok']}: {vals}"
assert all(isinstance(p[k], int) for p in produk_harapan
           for k in ("biaya_a", "biaya_b", "biaya_c")), "ada biaya pecahan"
assert rekap_harapan["total_biaya_harapan"] == 38_400_000, rekap_harapan
assert rekap_harapan["penghematan_vs_termahal"] == 184_320_000, rekap_harapan

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-24 Office Quest"
wb.properties.creator = "Office Quest"


def judul_sheet(ws, judul, subjudul, n_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_col)
    c = ws["A1"]; c.value = judul; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_col)
    c = ws["A2"]; c.value = subjudul; c.font = sub_font
    c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 20


def section(ws, row, teks, n_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_col)
    c = ws.cell(row=row, column=1, value=teks)
    c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
    c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 22


def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 30


def sel_kuning(ws, row, col, fmt=None):
    c = ws.cell(row=row, column=col)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    if fmt:
        c.number_format = fmt
    return c


def sel_isi(ws, row, col, val, fill=None, fmt=None, bold=False, align=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name="Calibri", size=11, bold=bold, color=BLACK)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    c.border = border
    if fmt:
        c.number_format = fmt
    c.alignment = align or left_mid
    return c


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
c = ws["A1"]; c.value = "X-24 — Simulasi Gangguan Rantai Pasok Tiga Skenario"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-24"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Miko"),
    ("Jenis", "Studi Kasus — Manajemen Risiko"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80, termasuk pilihan skenario yang sesuai hitungan sendiri per kelompok produk"),
    ("Perkiraan", "Tidak ada satu jawaban untuk semua produk — memaksakan satu skenario untuk semua adalah kesalahan kasus ini."),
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
c = ws.cell(row=r, column=1, value="Supplier utama perusahaan berasal dari satu negara. Bila pengiriman dari sana terganggu, perusahaan punya tiga pilihan mahal: menimbun stok pengaman besar, memakai supplier cadangan yang lebih mahal, atau menerima risiko kehabisan stok. Direksi minta ketiganya dihitung, bukan didiskusikan — per kelompok produk, selama 6 bulan ke depan.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Data Rantai Pasok”. Di sana ada 6 produk dalam 2 kelompok (Kritis dan Tidak Kritis) beserta permintaan, harga jual, harga beli supplier utama dan cadangan, dan waktu tunggunya — plus Tabel Parameter Skenario (probabilitas gangguan 30%, lama gangguan 2 bulan, stok pengaman 2 bulan permintaan, biaya simpan 1% per bulan, periode 6 bulan).",
    "2.  Isi Blok 1 di sheet “Simulasi Skenario”: Permintaan 6 Bulan = Permintaan per Bulan × 6 — contoh produk pertama (baris 7): ='Data Rantai Pasok'!C7*6; Margin per Unit = Harga Jual − Harga Beli Utama — contoh: ='Data Rantai Pasok'!D7-'Data Rantai Pasok'!E7; Nilai Stok Pengaman = Permintaan per Bulan × Stok Pengaman × Harga Beli Utama — contoh: ='Data Rantai Pasok'!C7*'Data Rantai Pasok'!$E$18*'Data Rantai Pasok'!E7.",
    "3.  Isi Biaya A — Stok Pengaman = Nilai Stok Pengaman × Biaya Simpan × 6 bulan — contoh: =E7*'Data Rantai Pasok'!$E$19*'Data Rantai Pasok'!$E$20. Stoknya sendiri akhirnya terjual, jadi hanya biaya simpan yang dihitung — bukan nilai stoknya.",
    "4.  Isi Biaya B — Supplier Cadangan = Probabilitas × (Harga Cadangan − Harga Utama) × Permintaan per Bulan × Lama Gangguan — contoh: ='Data Rantai Pasok'!$E$16*('Data Rantai Pasok'!F7-'Data Rantai Pasok'!E7)*'Data Rantai Pasok'!C7*'Data Rantai Pasok'!$E$17. Cadangan hanya dipakai bila gangguan terjadi, jadi dikali probabilitas.",
    "5.  Isi Biaya C — Terima Risiko = Probabilitas × Margin per Unit × Permintaan per Bulan × Lama Gangguan — contoh: ='Data Rantai Pasok'!$E$16*D7*'Data Rantai Pasok'!C7*'Data Rantai Pasok'!$E$17. Bila gangguan terjadi, penjualan hilang selama 2 bulan dan margin per unitnya ikut hilang.",
    "6.  Isi Blok 2 — Total Biaya per Kelompok dengan SUMIF atas kolom Kelompok — contoh Total Biaya A kelompok Kritis (baris 16): =SUMIF($B$7:$B$12,$A16,$F$7:$F$12); lalu pilih Skenario Terpilih, yaitu yang total biayanya TERENDAH di kelompok itu, dan tulis Alasannya. Kritis dan Tidak Kritis BOLEH berbeda — jangan dipaksakan sama.",
    "7.  Isi Blok 3 — Rekap: Skenario Kelompok Kritis dan Tidak Kritis dirujuk dari Blok 2; Total Biaya Harapan = Total Biaya skenario terpilih Kritis + Total Biaya skenario terpilih Tidak Kritis — contoh: =B16+D17; Penghematan vs Skenario Termahal = jumlah total biaya skenario termahal tiap kelompok − Total Biaya Harapan — contoh: =MAX(B16:D16)+MAX(B17:D17)-D22.",
    "8.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 58; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning — 6 kolom jawaban × 6 produk di Blok 1, total biaya + skenario terpilih + alasan 2 kelompok di Blok 2, dan 4 sel Rekap di Blok 3. Skenario Terpilih harus yang total biayanya terendah di kelompoknya; satu skenario yang tidak sesuai hitungan sendiri mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Rantai Pasok ----------
ds = wb.create_sheet("Data Rantai Pasok")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:2"
for col, w in zip("ABCDEFGH", [28, 16, 20, 20, 22, 22, 18, 20]):
    ds.column_dimensions[col].width = w

judul_sheet(ds, "Data Rantai Pasok — Produk dan Parameter Skenario (6 Bulan)",
            "X-24  •  Simulasi Gangguan Rantai Pasok Tiga Skenario  •  Pemberi: Miko", 8)
ds.merge_cells("A3:H3")
c = ds["A3"]; c.value = "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk mengisi sheet “Simulasi Skenario”."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

section(ds, 5, "Tabel 1 — Produk", 8)
header_row(ds, 6, ["Produk", "Kelompok", "Permintaan per Bulan (unit)",
                    "Harga Jual per Unit (Rp)", "Harga Beli Supplier Utama (Rp)",
                    "Harga Beli Supplier Cadangan (Rp)", "Waktu Tunggu Utama (bulan)",
                    "Waktu Tunggu Cadangan (bulan)"])
for i, (nama, kl, d, hj, hu, hc, wtu, wtc) in enumerate(PRODUK):
    rr = 7 + i
    fill = CREAM if i % 2 == 0 else WHITE
    sel_isi(ds, rr, 1, nama, fill=fill)
    sel_isi(ds, rr, 2, kl, fill=fill, align=center)
    sel_isi(ds, rr, 3, d, fill=fill, fmt="#,##0", align=right_mid)
    sel_isi(ds, rr, 4, hj, fill=fill, fmt=money_fmt, align=right_mid)
    sel_isi(ds, rr, 5, hu, fill=fill, fmt=money_fmt, align=right_mid)
    sel_isi(ds, rr, 6, hc, fill=fill, fmt=money_fmt, align=right_mid)
    sel_isi(ds, rr, 7, wtu, fill=fill, align=center)
    sel_isi(ds, rr, 8, wtc, fill=fill, align=center)
    ds.row_dimensions[rr].height = 18

section(ds, 14, "Tabel 2 — Parameter Skenario (6 Bulan)", 8)
ds.merge_cells("A15:D15")
c = ds.cell(row=15, column=1, value="Parameter"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
for col in range(2, 5):
    c = ds.cell(row=15, column=col); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
c = ds.cell(row=15, column=5, value="Nilai"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.merge_cells("F15:H15")
c = ds.cell(row=15, column=6, value="Keterangan"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
for col in (7, 8):
    c = ds.cell(row=15, column=col); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
ds.row_dimensions[15].height = 22

params = [
    ("Probabilitas Gangguan (dalam 6 bulan)", Fraction(3, 10), pct_fmt,
     "Peluang pengiriman supplier utama terganggu selama 6 bulan ke depan."),
    ("Lama Gangguan (bulan)", LAMA_GANGGUAN, None,
     "Bila gangguan terjadi, pengiriman berhenti selama ini."),
    ("Stok Pengaman (bulan permintaan)", STOK_PENGAMAN, None,
     "Skenario A menimbun stok sebanyak ini kali permintaan bulanan."),
    ("Biaya Simpan (per bulan, atas nilai stok)", Fraction(1, 100), pct_fmt,
     "Biaya gudang + modal yang tertahan, per bulan."),
    ("Periode Simulasi (bulan)", PERIODE, None,
     "Seluruh model dihitung untuk periode ini."),
]
for i, (label, val, fmt, ket) in enumerate(params):
    rr = 16 + i
    fill = CREAM if i % 2 == 0 else WHITE
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    a = ds.cell(row=rr, column=1, value=label); a.font = body_font; a.fill = PatternFill("solid", fgColor=fill)
    a.border = border; a.alignment = left_mid
    for col in range(2, 5):
        c = ds.cell(row=rr, column=col); c.fill = PatternFill("solid", fgColor=fill); c.border = border
    v = float(val) if isinstance(val, Fraction) else val
    c = ds.cell(row=rr, column=5, value=v); c.font = body_font
    c.fill = PatternFill("solid", fgColor=fill); c.border = border; c.alignment = center
    if fmt:
        c.number_format = fmt
    ds.merge_cells(start_row=rr, start_column=6, end_row=rr, end_column=8)
    g = ds.cell(row=rr, column=6, value=ket); g.font = body_font
    g.fill = PatternFill("solid", fgColor=fill); g.border = border; g.alignment = left_mid
    for col in (7, 8):
        c = ds.cell(row=rr, column=col); c.fill = PatternFill("solid", fgColor=fill); c.border = border
    ds.row_dimensions[rr].height = 18

section(ds, 22, "Aturan Model — Biaya Harapan (Expected Cost) 6 Bulan", 8)
aturan = [
    "Skenario A — Stok Pengaman: Nilai Stok = Permintaan per Bulan × Stok Pengaman × Harga Beli Utama; Biaya A = Nilai Stok × Biaya Simpan × 6 bulan. Stoknya sendiri akhirnya terjual, jadi yang dihitung hanya biaya simpannya.",
    "Skenario B — Supplier Cadangan: dipakai HANYA bila gangguan terjadi, selama Lama Gangguan; Biaya B = Probabilitas × (Harga Cadangan − Harga Utama) × Permintaan per Bulan × Lama Gangguan.",
    "Skenario C — Terima Risiko: bila gangguan terjadi, penjualan hilang selama Lama Gangguan dan margin per unitnya ikut hilang; Biaya C = Probabilitas × Margin per Unit × Permintaan per Bulan × Lama Gangguan, dengan Margin = Harga Jual − Harga Beli Utama.",
    "Kolom Waktu Tunggu (Utama/Cadangan) adalah data pendukung konteks — menjelaskan kenapa stok pengaman 2 bulan dan kenapa gangguan 2 bulan — dan TIDAK masuk rumus biaya.",
]
for i, teks in enumerate(aturan):
    rr = 23 + i
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=8)
    c = ds.cell(row=rr, column=1, value=teks); c.font = body_font; c.alignment = wrap
    ds.row_dimensions[rr].height = 30
ds.freeze_panes = "A7"
ds.auto_filter.ref = "A6:H12"

# ---------- Sheet 3: Simulasi Skenario ----------
sm = wb.create_sheet("Simulasi Skenario")
sm.sheet_properties.pageSetUpPr.fitToPage = True
sm.page_setup.orientation = "landscape"; sm.page_setup.paperSize = sm.PAPERSIZE_A4
sm.page_setup.fitToWidth = 1; sm.page_setup.fitToHeight = 1
sm.print_title_rows = "1:2"
for col, w in zip("ABCDEFGH", [28, 16, 20, 18, 20, 20, 22, 20]):
    sm.column_dimensions[col].width = w

judul_sheet(sm, "Simulasi Skenario — Gangguan Rantai Pasok (6 Bulan)",
            "X-24  •  Simulasi Gangguan Rantai Pasok Tiga Skenario  •  Pemberi: Miko", 8)
sm.merge_cells("A3:H3")
c = sm["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Pilih skenario TERENDAH per kelompok — Kritis dan Tidak Kritis boleh berbeda."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
sm.row_dimensions[3].height = 28

section(sm, 5, "Blok 1 — Biaya Harapan per Produk (6 Bulan)", 8)
header_row(sm, 6, ["Produk", "Kelompok", "Permintaan 6 Bulan (unit)", "Margin per Unit (Rp)",
                    "Nilai Stok Pengaman (Rp)", "Biaya A — Stok Pengaman (Rp)",
                    "Biaya B — Supplier Cadangan (Rp)", "Biaya C — Terima Risiko (Rp)"])
for i, (nama, kl, d, hj, hu, hc, wtu, wtc) in enumerate(PRODUK):
    rr = 7 + i
    fill = CREAM if i % 2 == 0 else WHITE
    sel_isi(sm, rr, 1, nama, fill=fill)
    sel_isi(sm, rr, 2, kl, fill=fill, align=center)
    for col in (3, 4, 5, 6, 7, 8):
        sel_kuning(sm, rr, col, fmt=money_fmt)
    sm.row_dimensions[rr].height = 18

section(sm, 14, "Blok 2 — Total Biaya per Kelompok", 8)
header_row(sm, 15, ["Kelompok", "Total Biaya A (Rp)", "Total Biaya B (Rp)", "Total Biaya C (Rp)",
                     "Skenario Terpilih", "Alasan"])
for col in (7, 8):
    c = sm.cell(row=15, column=col); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
for i, kl in enumerate(("Kritis", "Tidak Kritis")):
    rr = 16 + i
    fill = CREAM if i % 2 == 0 else WHITE
    sel_isi(sm, rr, 1, kl, fill=fill, align=center)
    for col in (2, 3, 4):
        sel_kuning(sm, rr, col, fmt=money_fmt)
    sel_kuning(sm, rr, 5)  # Skenario Terpilih (teks)
    sel_kuning(sm, rr, 6)  # Alasan (teks)
    sm.row_dimensions[rr].height = 18

section(sm, 19, "Blok 3 — Rekap", 8)
rekap_rows = [
    ("Skenario Kelompok Kritis", "Rujukan ke Skenario Terpilih Blok 2 (Kritis)."),
    ("Skenario Kelompok Tidak Kritis", "Rujukan ke Skenario Terpilih Blok 2 (Tidak Kritis)."),
    ("Total Biaya Harapan (Rp)", "Total Biaya skenario terpilih Kritis + Tidak Kritis."),
    ("Penghematan vs Skenario Termahal (Rp)", "Jumlah total biaya skenario termahal tiap kelompok − Total Biaya Harapan."),
]
for i, (uraian, ket) in enumerate(rekap_rows):
    rr = 20 + i
    sm.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    a = sm.cell(row=rr, column=1, value=uraian); a.font = label_font; a.border = border; a.alignment = left_mid
    for col in (2, 3):
        c = sm.cell(row=rr, column=col); c.border = border
    c = sm.cell(row=rr, column=4); c.border = border
    if i < 2:
        sel_kuning(sm, rr, 4)
    else:
        sel_kuning(sm, rr, 4, fmt=money_fmt)
    sm.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=8)
    g = sm.cell(row=rr, column=5, value=ket); g.font = body_font; g.border = border; g.alignment = left_mid
    for col in (6, 7, 8):
        c = sm.cell(row=rr, column=col); c.border = border
    sm.row_dimensions[rr].height = 18

sm.freeze_panes = "A7"
sm.auto_filter.ref = "A6:H12"

wb.save(OUT)
print(f"Saved: {OUT}")
print(f"Kritis A {kelompok_harapan[0]['total_a']:,} / B {kelompok_harapan[0]['total_b']:,} / C {kelompok_harapan[0]['total_c']:,} -> {kelompok_harapan[0]['skenario_terpilih']}")
print(f"Tidak Kritis A {kelompok_harapan[1]['total_a']:,} / B {kelompok_harapan[1]['total_b']:,} / C {kelompok_harapan[1]['total_c']:,} -> {kelompok_harapan[1]['skenario_terpilih']}")
print(f"Total Biaya Harapan {rekap_harapan['total_biaya_harapan']:,}; Penghematan {rekap_harapan['penghematan_vs_termahal']:,}")

# ---------------- meta.json ----------------
meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kelompok_harapan": kelompok_harapan,
    "kode_tantangan": "X-24",
    "produk_harapan": produk_harapan,
    "rekap_harapan": rekap_harapan,
    "sheets": ["Instruksi", "Data Rantai Pasok", "Simulasi Skenario"],
    "skor_minimum": 80,
    "slug": "tantangan-ekstra-sulit-x-24-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-24",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-24 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print(f"Saved: {META}")
