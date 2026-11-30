#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-21 Office Quest (xlsx).

Forecast arus kas 3 bulan (13 minggu) UMKM ekspor. Pola batch M-02-M-04:
palet Forest Cream, subjudul "Status: DRAFT", sel jawaban kuning kosong,
0 rumus terisi, meta.json ditulis generator dari data yang sama
(satu sumber kebenaran).
"""
import json
import os
from datetime import date, timedelta
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-21-office-quest.xlsx")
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
date_fmt = "DD/MM/YYYY"

# ---------- Data (jutaan Rp; semua kelipatan 1.000.000) ----------
# (kas_masuk, bahan_baku, gaji, ongkir) per minggu.
# Kas masuk kecil di awal (piutang lama saja — pembeli ekspor baru membayar
# 60 hari sesudah kirim), besar di minggu akhir. Bahan baku besar di awal
# (dibayar tunai sekarang), mengecil sesudahnya. Gaji tetap 12 per minggu.
MINGGU = [
    (10_000_000, 30_000_000, 12_000_000, 4_000_000),   # 1
    (12_000_000, 28_000_000, 12_000_000, 5_000_000),   # 2
    (15_000_000, 20_000_000, 12_000_000, 4_000_000),   # 3
    (18_000_000, 15_000_000, 12_000_000, 6_000_000),   # 4
    (22_000_000, 10_000_000, 12_000_000, 3_000_000),   # 5
    (28_000_000, 8_000_000, 12_000_000, 5_000_000),    # 6
    (35_000_000, 6_000_000, 12_000_000, 4_000_000),    # 7
    (45_000_000, 6_000_000, 12_000_000, 5_000_000),    # 8
    (60_000_000, 5_000_000, 12_000_000, 4_000_000),    # 9
    (70_000_000, 5_000_000, 12_000_000, 6_000_000),    # 10
    (80_000_000, 5_000_000, 12_000_000, 4_000_000),    # 11
    (85_000_000, 4_000_000, 12_000_000, 5_000_000),    # 12
    (90_000_000, 4_000_000, 12_000_000, 4_000_000),    # 13
]
SALDO_AWAL = 50_000_000
TANGGAL_MULAI = date(2027, 1, 4)  # Senin, minggu pertama Januari 2027

# ---------- Hitung jawaban harapan + asersi rancangan ----------
assert len(MINGGU) == 13
assert TANGGAL_MULAI.weekday() == 0  # Senin
for masuk, bahan, gaji, ongkir in MINGGU:
    assert masuk >= 0 and bahan >= 0 and gaji >= 0 and ongkir >= 0
    assert masuk % 1_000_000 == 0 and bahan % 1_000_000 == 0
    assert gaji % 1_000_000 == 0 and ongkir % 1_000_000 == 0

minggu_harapan = []
saldo = SALDO_AWAL
pernah_negatif = False
pulih = False
for i, (masuk, bahan, gaji, ongkir) in enumerate(MINGGU, 1):
    total_keluar = bahan + gaji + ongkir
    bersih = masuk - total_keluar
    saldo = saldo + bersih
    status = "Butuh Talangan" if saldo < 0 else "Aman"
    if saldo < 0:
        pernah_negatif = True
    elif pernah_negatif and saldo > 0:
        pulih = True
    assert total_keluar % 1_000_000 == 0
    assert bersih % 1_000_000 == 0
    assert saldo % 1_000_000 == 0
    minggu_harapan.append({
        "minggu": f"Minggu {i}",
        "total_kas_keluar": total_keluar,
        "arus_kas_bersih": bersih,
        "saldo_kas": saldo,
        "status": status,
    })

saldo_list = [m["saldo_kas"] for m in minggu_harapan]
jumlah_negatif = sum(1 for s in saldo_list if s < 0)
saldo_min = min(saldo_list)
idx_min = saldo_list.index(saldo_min)
assert jumlah_negatif >= 3, f"minggu negatif {jumlah_negatif} < 3"
assert pulih, "tidak ada minggu yang pulih ke positif sesudah negatif"
assert saldo_list[-1] > 0, f"saldo akhir {saldo_list[-1]} tidak positif"
assert saldo_list.count(saldo_min) == 1, "saldo terendah seri"
assert saldo_min < 0

minggu_terendah = f"Minggu {idx_min + 1}"
dana_talangan = -saldo_min
saldo_akhir = saldo_list[-1]

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-21 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, lebar_kolom=108):
    """Tinggi baris (pt) untuk teks wrap di Instruksi, 6 kolom x lebar 22."""
    import math
    baris = max(1, math.ceil(len(teks) / lebar_kolom))
    return max(28, 14 * baris + 6)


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
c = ws["A1"]; c.value = "U-21 — Forecast Arus Kas Tiga Bulan UMKM Ekspor"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-21"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Rina"),
    ("Jenis", "Keuangan & Anggaran — studi kasus ekspor"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Intinya di waktu pembayaran, bukan di besarnya laba."),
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
cerita = ("Sebuah UMKM kerajinan menerima pesanan ekspor besar ke Eropa. Pembelinya membayar 60 hari setelah "
          "barang dikirim, sementara bahan baku harus dibayar tunai sekarang. Di atas kertas pesanannya untung "
          "besar — tapi kasnya bisa habis duluan sebelum pembayaran masuk. Rina minta proyeksi arus kas 3 bulan "
          "per minggu supaya UMKM itu tahu kapan kasnya menipis dan berapa dana talangan yang harus disiapkan.")
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita); c.font = body_font; c.alignment = wrap
ws.row_dimensions[r].height = tinggi_teks(cerita); r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Arus Kas”. Di sana ada proyeksi 13 minggu (4 Januari–29 Maret 2027): Kas Masuk dari piutang, dan tiga jenis Kas Keluar (Bahan Baku, Gaji, Ongkir Ekspor). Saldo Awal Kas Rp50.000.000 sudah terisi di baris 3.",
    "2.  Isi “Total Kas Keluar” tiap minggu = Bahan Baku + Gaji + Ongkir Ekspor — contoh untuk baris pertama (minggu ke-1, baris 5): =SUM(D5:F5). Lalu isi “Arus Kas Bersih” = Kas Masuk − Total Kas Keluar — contoh: =C5-G5.",
    "3.  Isi “Saldo Kas”: minggu ke-1 = Saldo Awal + Arus Kas Bersih minggu ke-1 — contoh: =$C$3+H5. Minggu berikutnya = Saldo Kas minggu sebelumnya + Arus Kas Bersih minggu itu — contoh untuk minggu ke-2 (baris 6): =I5+H6. PERHATIAN: saldo berjalan — jangan memakai Saldo Awal terus, kalau tidak semua saldo dari minggu ke-2 akan salah.",
    "4.  Isi “Status” dengan IF — contoh untuk baris 5: =IF(I5<0,\"Butuh Talangan\",\"Aman\"). Saldo Kas di bawah 0 = “Butuh Talangan”; Saldo Kas 0 atau lebih = “Aman” (tepat 0 = “Aman”).",
    "5.  Di blok “Rekap — Kebutuhan Dana” di bawah tabel, isi “Minggu dengan Saldo Terendah” dengan teks (mis. “Minggu 5”) — cari minggu yang Saldo Kas-nya paling kecil; isi “Besar Dana Talangan (Rp)” dengan =−Saldo Terendah — contoh: =-MIN(I5:I17); isi “Jumlah Minggu Butuh Talangan” dengan COUNTIF — contoh: =COUNTIF(J5:J17,\"Butuh Talangan\").",
    "6.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = tinggi_teks(s); r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah tiap Total Kas Keluar sama dengan jumlah tiga jenis keluar, tiap Arus Kas Bersih sama dengan Kas Masuk − Total Kas Keluar, tiap Saldo Kas sama dengan saldo berjalan dari Saldo Awal (minggu ke-1 = Saldo Awal + Arus Bersih; minggu berikutnya = saldo minggu sebelumnya + Arus Bersih), tiap Status “Butuh Talangan” hanya bila Saldo Kas di bawah 0, dan blok Rekap: minggu saldo terendah harus minggu yang Saldo Kas-nya paling kecil, dana talangan sama dengan |saldo terendah|, dan jumlah minggu butuh talangan sama dengan hitungan COUNTIF. Satu baris salah mengurangi skor; syarat lulus skor ≥ 80.")
c.font = small_font; c.alignment = wrap
ws.row_dimensions[r].height = tinggi_teks(c.value)

# ---------- Sheet 2: Arus Kas ----------
ak = wb.create_sheet("Arus Kas")
ak.sheet_properties.pageSetUpPr.fitToPage = True
ak.page_setup.orientation = "landscape"; ak.page_setup.paperSize = ak.PAPERSIZE_A4
ak.page_setup.fitToWidth = 1; ak.page_setup.fitToHeight = 0
ak.print_title_rows = "1:4"
widths = [12, 14, 18, 18, 16, 18, 18, 18, 18, 16]
for i, w in enumerate(widths, 1):
    ak.column_dimensions[get_column_letter(i)].width = w

ak.merge_cells("A1:J1")
c = ak["A1"]; c.value = "Arus Kas — Forecast Tiga Bulan UMKM Ekspor"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ak.row_dimensions[1].height = 30
ak.merge_cells("A2:J2")
c = ak["A2"]; c.value = "U-21  •  Forecast Arus Kas Tiga Bulan UMKM Ekspor  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ak.row_dimensions[2].height = 18

ak.merge_cells("A3:B3")
a = ak.cell(row=3, column=1, value="Saldo Awal Kas (Rp)"); a.font = label_font
a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
cc = ak.cell(row=3, column=2); cc.fill = PatternFill("solid", fgColor=CREAM2)
c = ak.cell(row=3, column=3, value=SALDO_AWAL); c.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
c.border = border
ak.merge_cells("D3:J3")
c = ak.cell(row=3, column=4, value="Kas di tangan pada 4 Januari 2027, sebelum minggu ke-1.")
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ak.row_dimensions[3].height = 18

headers = ["Minggu", "Tanggal Mulai", "Kas Masuk — Piutang (Rp)", "Kas Keluar — Bahan Baku (Rp)",
           "Kas Keluar — Gaji (Rp)", "Kas Keluar — Ongkir Ekspor (Rp)", "Total Kas Keluar (Rp)",
           "Arus Kas Bersih (Rp)", "Saldo Kas (Rp)", "Status"]
for i, h in enumerate(headers, 1):
    c = ak.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ak.row_dimensions[4].height = 32

FIRST = 5
LAST = FIRST + len(MINGGU) - 1  # 17
for i, (masuk, bahan, gaji, ongkir) in enumerate(MINGGU, 1):
    rr = FIRST + i - 1
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 1 else PatternFill("solid", fgColor=WHITE)
    tanggal = TANGGAL_MULAI + timedelta(days=7 * (i - 1))
    data = [
        (1, f"Minggu {i}", None, "center"),
        (2, tanggal, date_fmt, "center"),
        (3, masuk, money_fmt, "right"),
        (4, bahan, money_fmt, "right"),
        (5, gaji, money_fmt, "right"),
        (6, ongkir, money_fmt, "right"),
    ]
    for col, v, fmt, align in data:
        c = ak.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        if fmt:
            c.number_format = fmt
        c.alignment = Alignment(vertical="center", horizontal=align)
    # Sel jawaban: kosong, kuning — diisi pemain.
    for col, fmt in [(7, money_fmt), (8, money_fmt), (9, money_fmt), (10, None)]:
        c = ak.cell(row=rr, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        if fmt:
            c.number_format = fmt
        c.alignment = Alignment(vertical="center", horizontal="right" if fmt else "center")
    ak.row_dimensions[rr].height = 16

# ---------- Blok Rekap — Kebutuhan Dana ----------
# Baris 18 pemisah kosong, heading 19, jawaban 20-22.
# Pola U-12: label gabung A:F, pengisi G:H, jawaban di kolom I (kolom Saldo Kas).
ak.merge_cells("A18:J18")
ak.row_dimensions[18].height = 8
ak.merge_cells("A19:J19")
c = ak.cell(row=19, column=1, value="Rekap — Kebutuhan Dana")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
c.alignment = Alignment(vertical="center")
ak.row_dimensions[19].height = 20

rekap = [
    ("Minggu dengan Saldo Terendah", None),
    ("Besar Dana Talangan (Rp)", money_fmt),
    ("Jumlah Minggu Butuh Talangan", "#,##0"),
]
for j, (label, fmt) in enumerate(rekap):
    rr = 20 + j
    ak.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
    a = ak.cell(row=rr, column=1, value=label); a.font = label_font
    a.fill = PatternFill("solid", fgColor=CREAM2); a.border = border
    a.alignment = Alignment(vertical="center")
    for col in range(2, 9):
        cc = ak.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    c = ak.cell(row=rr, column=9, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    if fmt:
        c.number_format = fmt
    c.alignment = Alignment(vertical="center", horizontal="right" if fmt else "center")
    ak.row_dimensions[rr].height = 18

ak.freeze_panes = "A5"
ak.auto_filter.ref = f"A4:J{LAST}"
ak.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "dana_talangan": dana_talangan,
    "format": "xlsx",
    "hadiah_koin": 10000,
    "jumlah_minggu_negatif": jumlah_negatif,
    "kode_tantangan": "U-21",
    "minggu_harapan": minggu_harapan,
    "minggu_saldo_terendah": minggu_terendah,
    "saldo_awal": SALDO_AWAL,
    "saldo_akhir": saldo_akhir,
    "sheets": ["Instruksi", "Arus Kas"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-21-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-21",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-21 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

print(f"Minggu: 13, baris {FIRST}..{LAST}; Rekap baris 20..22")
print("Saldo per minggu:", saldo_list)
print(f"Terendah: {minggu_terendah} ({saldo_min:,}); dana talangan: {dana_talangan:,}; "
      f"minggu negatif: {jumlah_negatif}; saldo akhir: {saldo_akhir:,}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
