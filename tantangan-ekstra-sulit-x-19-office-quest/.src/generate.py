#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-19 Office Quest (xlsx).

Model Keuangan Proyek Properti 24 Bulan — Cluster Mawar Asri.
Pola batch M-02/M-03/M-04 (palet Forest Cream, subjudul "Status: DRAFT",
0 rumus terisi; pemain menulis rumusnya sendiri). Generator sekaligus
menulis meta.json (satu sumber kebenaran, dari data yang sama).

DESAIN ANGKA (semua kelipatan Rp1.000.000):
- 40 unit x Rp500.000.000 = total penerimaan Rp20.000.000.000.
- Biaya: Tanah Rp4.000.000.000 (Bulan 1); Konstruksi Rp300.000.000/bulan
  x 12 bulan (Bulan 2-13) = Rp3.600.000.000; Biaya Lain Rp200.000.000
  (Bulan 1). Total biaya Rp7.800.000.000.
- Pinjaman konstruksi Rp6.000.000.000, penarikan Bulan 1/4/7 @
  Rp2.000.000.000; bunga 1% per bulan atas (Saldo Pinjaman Awal +
  Penarikan bulan itu); pelunasan pokok lunas sekaligus Bulan 24.
- Penjualan: Bulan 10-19 = 2 unit/bulan (Rp1.000.000.000), Bulan 20-24
  = 4 unit/bulan (Rp2.000.000.000). Total 40 unit.
- HASIL: total bunga Rp1.260.000.000; laba proyek Rp10.940.000.000
  (= saldo kas kumulatif akhir); kebutuhan kas terbesar Rp2.860.000.000
  di Bulan 3 (saldo kas kumulatif terendah, TUNGGAL); 10 bulan negatif.
- Asersi di bawah gagal keras bila syarat desain dilanggar.
"""
import json
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-19-office-quest.xlsx")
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
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left_mid = Alignment(horizontal="left", vertical="center", wrap_text=True)
right_mid = Alignment(horizontal="right", vertical="center")

# ---------------- Data proyek ----------------
NAMA_CLUSTER = "Cluster Mawar Asri"
JUMLAH_UNIT = 40
HARGA_UNIT = 500_000_000
TANAH = 4_000_000_000
KONSTRUKSI_PER_BULAN = 300_000_000
BIAYA_LAIN = 200_000_000
FASILITAS = 6_000_000_000
PENARIKAN = {1: 2_000_000_000, 4: 2_000_000_000, 7: 2_000_000_000}
PELUNASAN = {24: 6_000_000_000}
BUNGA_PERSEN = Fraction(1, 100)  # 1% per bulan

BULAN_KALENDER = [
    "Januari 2027", "Februari 2027", "Maret 2027", "April 2027",
    "Mei 2027", "Juni 2027", "Juli 2027", "Agustus 2027",
    "September 2027", "Oktober 2027", "November 2027", "Desember 2027",
    "Januari 2028", "Februari 2028", "Maret 2028", "April 2028",
    "Mei 2028", "Juni 2028", "Juli 2028", "Agustus 2028",
    "September 2028", "Oktober 2028", "November 2028", "Desember 2028",
]

def biaya_tanah(b):
    return TANAH if b == 1 else 0

def biaya_konstruksi(b):
    return KONSTRUKSI_PER_BULAN if 2 <= b <= 13 else 0

def biaya_lain(b):
    return BIAYA_LAIN if b == 1 else 0

def penerimaan(b):
    if 10 <= b <= 19:
        return 2 * HARGA_UNIT
    if 20 <= b <= 24:
        return 4 * HARGA_UNIT
    return 0

# ---------------- Simulasi 24 bulan (Fraction, untuk meta.json) ----------------
saldo_pinjam = Fraction(0)
saldo_kas = Fraction(0)
arus = []
for b in range(1, 25):
    awal = saldo_pinjam
    tarik = Fraction(PENARIKAN.get(b, 0))
    lunas = Fraction(PELUNASAN.get(b, 0))
    bunga = (awal + tarik) * BUNGA_PERSEN
    akhir = awal + tarik - lunas
    akb = (Fraction(penerimaan(b)) + tarik - bunga - lunas
           - Fraction(biaya_tanah(b)) - Fraction(biaya_konstruksi(b))
           - Fraction(biaya_lain(b)))
    saldo_kas += akb
    arus.append({
        "bulan": f"Bulan {b}",
        "bunga": int(bunga),
        "saldo_pinjaman_akhir": int(akhir),
        "arus_kas_bersih": int(akb),
        "saldo_kas_kumulatif": int(saldo_kas),
    })
    saldo_pinjam = akhir

total_penerimaan = sum(penerimaan(b) for b in range(1, 25))
total_biaya = TANAH + 12 * KONSTRUKSI_PER_BULAN + BIAYA_LAIN
total_bunga = sum(a["bunga"] for a in arus)
laba_proyek = total_penerimaan - total_biaya - total_bunga
terendah = min(a["saldo_kas_kumulatif"] for a in arus)
bulan_terendah = [a["bulan"] for a in arus if a["saldo_kas_kumulatif"] == terendah]

# ---------------- Asersi desain ----------------
assert total_penerimaan == JUMLAH_UNIT * HARGA_UNIT, "total penerimaan != unit x harga"
assert sum(PENARIKAN.values()) == sum(PELUNASAN.values()) == FASILITAS, "penarikan != pelunasan"
assert arus[-1]["saldo_pinjaman_akhir"] == 0, "pinjaman tidak lunas di Bulan 24"
assert len(bulan_terendah) == 1, f"bulan terendah tidak tunggal: {bulan_terendah}"
assert terendah < 0, "saldo kas kumulatif tidak pernah negatif"
assert arus[-1]["saldo_kas_kumulatif"] == laba_proyek > 0, "laba proyek <= 0 atau != saldo akhir"
assert all(v % 1_000_000 == 0 for a in arus
           for v in (a["bunga"], a["saldo_pinjaman_akhir"], a["arus_kas_bersih"], a["saldo_kas_kumulatif"])), \
    "ada nilai bukan kelipatan Rp1.000.000"
assert total_bunga == 1_260_000_000 and laba_proyek == 10_940_000_000, "angka kunci berubah"

rekap = {
    "bulan_kebutuhan_terbesar": bulan_terendah[0],
    "kebutuhan_kas_terbesar": -terendah,
    "total_penerimaan": total_penerimaan,
    "total_biaya": total_biaya,
    "total_bunga": total_bunga,
    "laba_proyek": laba_proyek,
}

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-19 Office Quest"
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

def kuning(ws, row, col):
    c = ws.cell(row=row, column=col)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = money_fmt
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
c = ws["A1"]; c.value = "X-19 — Model Keuangan Proyek Properti 24 Bulan"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-19"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Studi Kasus — Keuangan Proyek"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 85"),
    ("Perkiraan", "Model bulanan terpanjang di katalog; satu bulan yang bergeser mengubah bunga dan kasnya."),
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
c = ws.cell(row=r, column=1, value="Developer kecil membangun satu cluster perumahan, Cluster Mawar Asri, selama 24 bulan (Januari 2027 – Desember 2028). Uang keluar untuk tanah dan konstruksi jauh mendahului uang masuk dari penjualan unit yang bertahap — dan pinjaman konstruksi bunganya berjalan selama proyek belum lunas. Pak Bima minta model arus kas bulanannya: kapan kas paling tipis, dan berapa laba proyek akhirnya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Data Proyek”. Di sana ada info proyek (40 unit, harga Rp500.000.000 per unit), biaya (tanah, konstruksi, biaya lain), pinjaman konstruksi (fasilitas Rp6.000.000.000, 3 penarikan, bunga 1% per bulan, lunas di Bulan 24), dan jadwal penjualan unit.",
    "2.  Isi Saldo Pinjaman Awal (kolom B) di sheet “Model Arus Kas”: Bulan 1 = 0; Bulan 2 sampai 24 = Saldo Pinjaman Akhir bulan lalu — contoh Bulan 2 (baris 8): =F7.",
    "3.  Isi Bunga (kolom D) = 1% × (Saldo Pinjaman Awal + Penarikan bulan itu) — contoh Bulan 1 (baris 7): =1%*(B7+C7). Bunga berjalan selama pinjaman belum lunas, jadi bunganya berubah tiap kali ada penarikan.",
    "4.  Isi Saldo Pinjaman Akhir (kolom F) = Saldo Pinjaman Awal + Penarikan − Pelunasan Pokok — contoh Bulan 1: =B7+C7-E7. Bulan terakhir harus 0 — pinjaman lunas.",
    "5.  Isi Arus Kas Bersih (kolom K) = Penerimaan + Penarikan − Bunga − Pelunasan Pokok − Biaya Tanah − Biaya Konstruksi − Biaya Lain — contoh Bulan 1: =J7+C7-D7-E7-G7-H7-I7.",
    "6.  Isi Saldo Kas Kumulatif (kolom L): Bulan 1 = Arus Kas Bersih bulan itu — contoh: =K7; Bulan 2 sampai 24 = Saldo Kas Kumulatif bulan lalu + Arus Kas Bersih bulan ini — contoh Bulan 2: =L7+K8.",
    "7.  Isi Blok Rekap: Bulan Kebutuhan Kas Terbesar = bulan dengan Saldo Kas Kumulatif PALING RENDAH; Kebutuhan Kas Terbesar = −MIN(Saldo Kas Kumulatif) — contoh: =-MIN(L7:L30); Total Penerimaan = SUM Penerimaan 24 bulan — contoh: =SUM(J7:J30); Total Biaya = SUM ketiga kolom biaya — contoh: =SUM(G7:G30)+SUM(H7:H30)+SUM(I7:I30); Total Bunga = SUM Bunga 24 bulan — contoh: =SUM(D7:D30); Laba Proyek = Total Penerimaan − Total Biaya − Total Bunga — contoh: =F36-F37-F38. Pokok pinjaman bukan biaya — penarikan dan pelunasan saling meniadakan.",
    "8.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 85 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 44; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning — saldo pinjaman awal, bunga, dan saldo pinjaman akhir tiap bulan (24 × 3), arus kas bersih dan saldo kas kumulatif tiap bulan (24 × 2), serta 6 sel Blok Rekap. Saldo pinjaman akhir Bulan 24 harus 0; saldo kas kumulatif akhir harus sama dengan laba proyek.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Proyek ----------
ds = wb.create_sheet("Data Proyek")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:2"
for col, w in zip("ABCD", [38, 24, 24, 46]):
    ds.column_dimensions[col].width = w

judul_sheet(ds, "Data Proyek — Cluster Mawar Asri (24 Bulan)",
            "X-19  •  Model Keuangan Proyek Properti 24 Bulan  •  Pemberi: Pak Bima", 4)
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk mengisi sheet “Model Arus Kas”."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

def data_row(row, a, b, cval, dval, money_b=False):
    ca = ds.cell(row=row, column=1, value=a); ca.font = body_font; ca.border = border; ca.alignment = left_mid
    cb = ds.cell(row=row, column=2, value=b); cb.font = body_font; cb.border = border; cb.alignment = left_mid
    if money_b:
        cb.number_format = money_fmt; cb.alignment = right_mid
    cc = ds.cell(row=row, column=3, value=cval); cc.font = body_font; cc.border = border; cc.alignment = left_mid
    if isinstance(cval, (int, float)):
        cc.number_format = money_fmt; cc.alignment = right_mid
    cd = ds.cell(row=row, column=4, value=dval); cd.font = body_font; cd.border = border; cd.alignment = left_mid
    ds.row_dimensions[row].height = 18

section(ds, 5, "Tabel 1 — Info Proyek", 4)
header_row(ds, 6, ["Uraian", "Nilai", "Keterangan", ""])
ds.merge_cells("C6:D6")
data_row(7, "Nama cluster", NAMA_CLUSTER, "Satu cluster perumahan.", "")
data_row(8, "Jumlah unit", JUMLAH_UNIT, "unit", "")
data_row(9, "Harga jual per unit (Rp)", HARGA_UNIT, "Per unit, sama untuk semua unit.", "", money_b=True)
data_row(10, "Periode proyek", "Januari 2027 – Desember 2028", "24 bulan (Bulan 1 – Bulan 24).", "")
# Keterangan Tabel 1 di kolom C digabung C:D seperti headernya (pelajaran X-11:
# baris judul yang hanya di-merge sebagian meninggalkan sel kosong liar).
for _r in range(7, 11):
    ds.merge_cells(start_row=_r, start_column=3, end_row=_r, end_column=4)

section(ds, 12, "Tabel 2 — Biaya", 4)
header_row(ds, 13, ["Uraian", "Bulan", "Nilai (Rp)", "Keterangan"])
data_row(14, "Tanah", "Bulan 1", TANAH, "Dibayar lunas di Bulan 1.")
data_row(15, "Konstruksi", "Bulan 2–13", KONSTRUKSI_PER_BULAN, "Per bulan, selama 12 bulan (total Rp3.600.000.000).")
data_row(16, "Biaya lain (perizinan + pemasaran)", "Bulan 1", BIAYA_LAIN, "Dibayar di Bulan 1.")

section(ds, 18, "Tabel 3 — Pinjaman Konstruksi", 4)
header_row(ds, 19, ["Uraian", "Nilai", "Keterangan", ""])
ds.merge_cells("C19:D19")
data_row(20, "Total fasilitas pinjaman (Rp)", FASILITAS, "Batas atas penarikan.", "", money_b=True)
data_row(21, "Bunga", "1% per bulan", "Atas saldo pinjaman sesudah penarikan bulan itu.", "")
data_row(22, "Aturan bunga", "Bunga = 1% × (Saldo Pinjaman Awal + Penarikan)", "Bunga berjalan selama pinjaman belum lunas.", "")
data_row(23, "Penarikan — Bulan 1 (Rp)", PENARIKAN[1], "Ditarik di awal proyek.", "", money_b=True)
data_row(24, "Penarikan — Bulan 4 (Rp)", PENARIKAN[4], "Ditarik sesudah 3 bulan berjalan.", "", money_b=True)
data_row(25, "Penarikan — Bulan 7 (Rp)", PENARIKAN[7], "Penarikan terakhir.", "", money_b=True)
data_row(26, "Pelunasan pokok (Rp)", PELUNASAN[24], "Lunas sekaligus di Bulan 24 dari hasil penjualan.", "", money_b=True)
# Keterangan Tabel 3 di kolom C digabung C:D seperti headernya (pelajaran X-11).
for _r in range(20, 27):
    ds.merge_cells(start_row=_r, start_column=3, end_row=_r, end_column=4)

section(ds, 28, "Tabel 4 — Penjualan Unit", 4)
header_row(ds, 29, ["Periode", "Unit terjual per bulan", "Penerimaan per bulan (Rp)", "Keterangan"])
data_row(30, "Bulan 1–9", 0, 0, "Belum ada serah terima.")
data_row(31, "Bulan 10–19", 2, 2 * HARGA_UNIT, "2 unit × Rp500.000.000.")
data_row(32, "Bulan 20–24", 4, 4 * HARGA_UNIT, "4 unit × Rp500.000.000.")
data_row(33, "Total unit terjual", JUMLAH_UNIT, "Total 40 unit = 2 × 10 bulan + 4 × 5 bulan.", "")
ds.merge_cells("C33:D33")
ds.freeze_panes = "A4"

# ---------- Sheet 3: Model Arus Kas ----------
mk = wb.create_sheet("Model Arus Kas")
mk.sheet_properties.pageSetUpPr.fitToPage = True
mk.page_setup.orientation = "landscape"; mk.page_setup.paperSize = mk.PAPERSIZE_A4
mk.page_setup.fitToWidth = 1; mk.page_setup.fitToHeight = 1
mk.print_title_rows = "1:2"
widths = [24, 18, 18, 16, 18, 18, 17, 18, 16, 20, 19, 20]
for i, w in enumerate(widths, 1):
    mk.column_dimensions[get_column_letter(i)].width = w

judul_sheet(mk, "Model Arus Kas — Cluster Mawar Asri (24 Bulan)",
            "X-19  •  Model Keuangan Proyek Properti 24 Bulan  •  Pemberi: Pak Bima", 12)
mk.merge_cells("A3:L3")
c = mk["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Saldo Pinjaman Akhir Bulan 24 harus 0; Saldo Kas Kumulatif akhir harus sama dengan Laba Proyek di Blok Rekap."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
mk.row_dimensions[3].height = 28

section(mk, 5, "Tabel Model Arus Kas Bulanan — 24 Bulan", 12)
header_row(mk, 6, ["Bulan", "Saldo Pinjaman Awal (Rp)", "Penarikan Pinjaman (Rp)",
                    "Bunga (Rp)", "Pelunasan Pokok (Rp)", "Saldo Pinjaman Akhir (Rp)",
                    "Biaya Tanah (Rp)", "Biaya Konstruksi (Rp)", "Biaya Lain (Rp)",
                    "Penerimaan Penjualan (Rp)", "Arus Kas Bersih (Rp)", "Saldo Kas Kumulatif (Rp)"])
for b in range(1, 25):
    r = 6 + b
    fill = PatternFill("solid", fgColor=CREAM) if b % 2 == 1 else PatternFill("solid", fgColor=WHITE)
    ca = mk.cell(row=r, column=1, value=f"Bulan {b} ({BULAN_KALENDER[b-1]})")
    ca.font = body_font; ca.fill = fill; ca.border = border; ca.alignment = left_mid
    # Kolom TERISI: Penarikan (C), Pelunasan (E), Biaya Tanah (G), Konstruksi (H), Lain (I), Penerimaan (J)
    for col, val in ((3, PENARIKAN.get(b, 0)), (5, PELUNASAN.get(b, 0)),
                     (7, biaya_tanah(b)), (8, biaya_konstruksi(b)),
                     (9, biaya_lain(b)), (10, penerimaan(b))):
        c = mk.cell(row=r, column=col, value=val); c.font = body_font; c.fill = fill
        c.border = border; c.number_format = money_fmt; c.alignment = right_mid
    # Kolom JAWABAN (kuning kosong): B, D, F, K, L
    for col in (2, 4, 6, 11, 12):
        kuning(mk, r, col)
    mk.row_dimensions[r].height = 18

mk.freeze_panes = "A7"
mk.auto_filter.ref = "A6:L30"

# Blok Rekap
section(mk, 32, "Blok Rekap", 12)
mk.merge_cells("A33:E33")
c = mk.cell(row=33, column=1, value="Uraian"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
for col in range(2, 6):
    c = mk.cell(row=33, column=col); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
c = mk.cell(row=33, column=6, value="Nilai"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
mk.merge_cells("G33:L33")
c = mk.cell(row=33, column=7, value="Keterangan"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
for col in range(8, 13):
    c = mk.cell(row=33, column=col); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
mk.row_dimensions[33].height = 22

rekap_rows = [
    ("Bulan Kebutuhan Kas Terbesar", "Bulan dengan Saldo Kas Kumulatif paling rendah."),
    ("Kebutuhan Kas Terbesar (Rp)", "Rumus: −MIN(Saldo Kas Kumulatif)."),
    ("Total Penerimaan (Rp)", "SUM Penerimaan 24 bulan."),
    ("Total Biaya (Rp)", "SUM Biaya Tanah + Konstruksi + Lain 24 bulan."),
    ("Total Bunga (Rp)", "SUM Bunga 24 bulan."),
    ("Laba Proyek (Rp)", "Total Penerimaan − Total Biaya − Total Bunga."),
]
for i, (uraian, ket) in enumerate(rekap_rows):
    r = 34 + i
    mk.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    a = mk.cell(row=r, column=1, value=uraian); a.font = label_font; a.border = border; a.alignment = left_mid
    for col in range(2, 6):
        c = mk.cell(row=r, column=col); c.border = border
    kuning(mk, r, 6)
    mk.merge_cells(start_row=r, start_column=7, end_row=r, end_column=12)
    g = mk.cell(row=r, column=7, value=ket); g.font = body_font; g.border = border; g.alignment = left_mid
    for col in range(8, 13):
        c = mk.cell(row=r, column=col); c.border = border
    mk.row_dimensions[r].height = 18

wb.save(OUT)
print(f"Saved: {OUT}")
print(f"Total penerimaan {total_penerimaan:,}; total biaya {total_biaya:,}; "
      f"total bunga {total_bunga:,}; laba proyek {laba_proyek:,}; "
      f"kebutuhan kas terbesar {rekap['kebutuhan_kas_terbesar']:,} di {rekap['bulan_kebutuhan_terbesar']}")

# ---------------- meta.json ----------------
meta = {
    "arus_kas_harapan": arus,
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-19",
    "rekap_harapan": rekap,
    "sheets": ["Instruksi", "Data Proyek", "Model Arus Kas"],
    "skor_minimum": 85,
    "slug": "tantangan-ekstra-sulit-x-19-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-19",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-19 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print(f"Saved: {META}")
