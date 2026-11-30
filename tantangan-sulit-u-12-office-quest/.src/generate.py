#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-12 Office Quest (xlsx).

Dua sheet: "Instruksi" dan "PPh 21" (25 karyawan, 6 kolom jawaban kuning
+ tabel acuan PTKP di kolom K:L + blok Rekap Total PPh 21 Terutang).
Generator juga menulis meta.json dari data yang sama (satu sumber kebenaran).

Aturan pajak (UU HPP, ditulis lengkap di Instruksi):
- PTKP: TK/0 54.000.000; K/0 58.500.000; K/1 63.000.000; K/2 67.500.000;
  K/3 72.000.000.
- Tarif progresif berlapis: 5% s.d. 60jt; 15% di atas 60jt s.d. 250jt;
  25% di atas 250jt s.d. 500jt; 30% di atas 500jt.
- Biaya jabatan = 5% x Bruto, maksimal 6.000.000 per tahun.
- PKP = MAX(Neto - PTKP, 0).

Aturan desain data (25 karyawan, gaji dirancang tetap, bukan acak):
- Tiap status PTKP tepat 5 karyawan.
- 4 karyawan PKP = 0 (Agus Setiawan, Sinta Maharani, Joko Susilo,
  Fajar Nugroho).
- Lina Marlina gajinya tepat 10.000.000/bulan -> Bruto tepat 120.000.000,
  Biaya Jabatan tepat 6.000.000 (jebakan batas).
- Lapis tarif yang terisi: 5% saja 8 karyawan, 15% 9 karyawan,
  25% 4 karyawan (Rizal Ramadhan, Eko Prasetyo, Lukman Hakim,
  Chandra Gunawan). Lapis 30% tidak terisi: PKP terbesar 480.000.000
  (gaji maksimal 45.000.000/bulan).
- Semua PKP kelipatan 1.000 (bahkan kelipatan 60.000) dan semua PPh 21
  bilangan bulat — tanpa pembulatan dalam rumus.
"""
import json
import math
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-12-office-quest.xlsx")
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

PTKP = {
    "TK/0": 54000000,
    "K/0": 58500000,
    "K/1": 63000000,
    "K/2": 67500000,
    "K/3": 72000000,
}
BATAS_BIAYA_JABATAN = 6000000
LAPIS = [(60000000, Fraction(5, 100)), (250000000, Fraction(15, 100)),
         (500000000, Fraction(25, 100)), (None, Fraction(30, 100))]


def hitung_pph21(pkp):
    """Tarif progresif berlapis; tiap lapis hanya untuk bagian PKP di lapis itu."""
    pajak = Fraction(0)
    bawah = 0
    for atas, tarif in LAPIS:
        if atas is None:
            bagian = max(pkp - bawah, 0)
        else:
            bagian = max(min(pkp, atas) - bawah, 0)
        pajak += tarif * bagian
        if atas is None:
            break
        bawah = atas
    return pajak


# ---------- 25 karyawan (nama, status PTKP, gaji per bulan) ----------
karyawan = [
    ("Agus Setiawan", "TK/0", 4000000),
    ("Ratna Dewi", "TK/0", 6000000),
    ("Budi Santoso", "TK/0", 8500000),
    ("Maya Kusuma", "TK/0", 12000000),
    ("Rizal Ramadhan", "TK/0", 45000000),
    ("Sinta Maharani", "K/0", 4500000),
    ("Dedi Kurniawan", "K/0", 7000000),
    ("Fitri Handayani", "K/0", 9000000),
    ("Andi Wijaya", "K/0", 15000000),
    ("Dewi Anggraini", "K/0", 25000000),
    ("Joko Susilo", "K/1", 5000000),
    ("Lina Marlina", "K/1", 10000000),
    ("Bambang Sutrisno", "K/1", 11000000),
    ("Citra Lestari", "K/1", 20000000),
    ("Eko Prasetyo", "K/1", 35000000),
    ("Fajar Nugroho", "K/2", 5500000),
    ("Hana Wijayanti", "K/2", 8000000),
    ("Indra Lesmana", "K/2", 13000000),
    ("Kartika Sari", "K/2", 18000000),
    ("Lukman Hakim", "K/2", 30000000),
    ("Nadia Putri", "K/3", 6500000),
    ("Putri Ayu Lestari", "K/3", 9500000),
    ("Rina Wijaya", "K/3", 14000000),
    ("Slamet Riyadi", "K/3", 22000000),
    ("Chandra Gunawan", "K/3", 40000000),
]
assert len(karyawan) == 25 and len({n for n, _, _ in karyawan}) == 25
from collections import Counter
hitung_status = Counter(s for _, s, _ in karyawan)
assert all(hitung_status[s] >= 3 for s in PTKP), hitung_status
assert all(g % 100000 == 0 and 4000000 <= g <= 45000000 for _, _, g in karyawan)

# ---------- Hitung jawaban harapan (Fraction, satu sumber kebenaran) ----------
karyawan_harapan = []
total_pph21 = 0
for nama, status, gaji in karyawan:
    bruto = gaji * 12
    biaya = min(Fraction(bruto * 5, 100), BATAS_BIAYA_JABATAN)
    neto = bruto - biaya
    ptkp = PTKP[status]
    pkp = max(neto - ptkp, 0)
    pph = hitung_pph21(pkp)
    assert biaya.denominator == 1 and neto.denominator == 1
    assert pkp % 1000 == 0, (nama, pkp)
    assert pph.denominator == 1, (nama, pph)
    total_pph21 += int(pph)
    karyawan_harapan.append({
        "nama": nama,
        "status_ptkp": status,
        "gaji_per_bulan": gaji,
        "bruto_setahun": bruto,
        "biaya_jabatan": int(biaya),
        "neto": int(neto),
        "ptkp": ptkp,
        "pkp": int(pkp),
        "pph21": int(pph),
    })

# ---------- Asersi aturan desain ----------
pkp_nol = [e["nama"] for e in karyawan_harapan if e["pkp"] == 0]
assert len(pkp_nol) >= 2, pkp_nol
batas_tepat = [e["nama"] for e in karyawan_harapan
              if e["bruto_setahun"] == 120000000 and e["biaya_jabatan"] == 6000000]
assert batas_tepat == ["Lina Marlina"], batas_tepat


def lapis_terisi(pkp):
    if pkp == 0:
        return None
    if pkp <= 60000000:
        return "5%"
    if pkp <= 250000000:
        return "15%"
    if pkp <= 500000000:
        return "25%"
    return "30%"


hitung_lapis = Counter(lapis_terisi(e["pkp"]) for e in karyawan_harapan)
assert hitung_lapis["5%"] >= 1 and hitung_lapis["15%"] >= 1 and hitung_lapis["25%"] >= 1, hitung_lapis
assert hitung_lapis.get("30%", 0) == 0, hitung_lapis

# ---------- Workbook ----------
wb = Workbook()
wb.properties.title = "Tantangan Sulit U-12 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, lebar_karakter=125):
    baris = max(1, math.ceil(len(teks) / lebar_karakter))
    return max(18, baris * 15 + 4)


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
c = ws["A1"]; c.value = "U-12 — Hitung PPh 21 dengan PTKP Berbeda"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-12"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Absensi & HR / Pajak — studi kasus payroll"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Tarif dan tabel PTKP ditulis lengkap di brief; yang diuji urutan dan ketelitian hitung berlapisnya."),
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
cerita = ("Karyawan kantor status perkawinannya berbeda-beda — ada yang lajang, ada yang punya tiga "
          "tanggungan — jadi pajak penghasilannya tidak bisa dihitung dengan satu tarif rata. "
          "Bu Olla minta PPh 21 tiap karyawan dihitung berlapis, dari bruto setahun sampai pajak terutang.")
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita)
c.font = body_font; c.alignment = wrap
ws.row_dimensions[r].height = tinggi_teks(cerita)
ws.row_dimensions[r + 1].height = tinggi_teks(cerita)
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “PPh 21”. Di sana ada 25 karyawan (Nama, Status PTKP, dan Gaji per Bulan sudah terisi). Enam kolom berikutnya masih kosong (sel kuning): Penghasilan Bruto Setahun, Biaya Jabatan, Penghasilan Neto, PTKP, PKP, dan PPh 21 Terutang.",
    "2.  Isi Penghasilan Bruto Setahun = Gaji per Bulan × 12 — contoh untuk baris pertama: =C5*12.",
    "3.  Isi Biaya Jabatan = 5% × Bruto Setahun, maksimal 6.000.000 setahun — contoh: =MIN(D5*5%,6000000). Perhatian jebakan batasnya: Lina Marlina gajinya tepat 10.000.000 per bulan, jadi 5% × 120.000.000 = 6.000.000 tepat di batas — tidak boleh lebih dari 6.000.000.",
    "4.  Isi Penghasilan Neto = Bruto Setahun − Biaya Jabatan — contoh: =D5-E5. Lalu isi PTKP dengan VLOOKUP dari tabel acuan di kanan atas sheet PPh 21 (kolom K:L) berdasarkan Status PTKP — contoh: =VLOOKUP(B5,$K$5:$L$9,2,FALSE). Tabel PTKP-nya: TK/0 54.000.000, K/0 58.500.000, K/1 63.000.000, K/2 67.500.000, K/3 72.000.000.",
    "5.  Isi PKP = MAX(Neto − PTKP, 0) — contoh: =MAX(F5-G5,0). Bila Neto tidak melebihi PTKP, PKP = 0 dan PPh 21-nya 0: ada karyawan yang memang tidak kena pajak.",
    "6.  Isi PPh 21 Terutang dengan tarif progresif berlapis — contoh untuk baris pertama: =5%*MIN(H5,60000000)+15%*MIN(MAX(H5-60000000,0),190000000)+25%*MIN(MAX(H5-250000000,0),250000000)+30%*MAX(H5-500000000,0). Tarifnya: 5% untuk PKP s.d. 60.000.000; 15% untuk PKP di atas 60.000.000 s.d. 250.000.000; 25% untuk PKP di atas 250.000.000 s.d. 500.000.000; 30% untuk PKP di atas 500.000.000. Tiap lapis hanya dikenakan pada bagian PKP yang masuk lapis itu — jangan kalikan seluruh PKP dengan satu tarif.",
    "7.  Di blok “Rekap” di bawah tabel, isi “Total PPh 21 Terutang” (sel kuning) dengan =SUM dari kolom PPh 21 — contoh: =SUM(I5:I29). Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = tinggi_teks(s); r += 1
r += 1
catatan = ("Catatan penilaian: yang diperiksa adalah Bruto Setahun, Biaya Jabatan, Neto, PTKP, PKP, dan "
           "PPh 21 Terutang tiap karyawan (25 baris) serta Total PPh 21 Terutang. Satu sel salah mengurangi skor. "
           "Biaya Jabatan tidak boleh melebihi 6.000.000; PKP tidak boleh negatif; PPh 21 harus dihitung "
           "berlapis, bukan satu tarif untuk seluruh PKP.")
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan)
c.font = small_font; c.alignment = wrap


def judul_sheet(sheet, judul, subjudul, catatan_teks, n_col):
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1; sheet.page_setup.fitToHeight = 1
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_col)
    c = sheet.cell(row=1, column=1, value=judul); c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    sheet.row_dimensions[1].height = 30
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_col)
    c = sheet.cell(row=2, column=1, value=subjudul); c.font = sub_font
    c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    sheet.row_dimensions[2].height = 18
    sheet.merge_cells(start_row=3, start_column=1, end_row=3, end_column=n_col)
    c = sheet.cell(row=3, column=1, value=catatan_teks)
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
    sheet.row_dimensions[3].height = 16


def tulis_header(sheet, headers, row=4):
    for i, h in enumerate(headers, 1):
        c = sheet.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    sheet.row_dimensions[row].height = 22


# ---------- Sheet 2: PPh 21 (25 baris + tabel acuan PTKP K:L) ----------
pp = wb.create_sheet("PPh 21")
pp.page_setup.orientation = "landscape"
judul_sheet(pp, "PPh 21 — 25 Karyawan",
            "U-12  •  Hitung PPh 21 dengan PTKP Berbeda  •  Pemberi: Bu Olla",
            "Sel kuning = sel jawaban. Isi hanya kolom D–I dengan rumus. Jangan ubah Nama, Status PTKP, dan Gaji per Bulan.",
            9)
for i, w in enumerate([26, 14, 18, 20, 18, 20, 18, 18, 20], 1):
    pp.column_dimensions[get_column_letter(i)].width = w
pp.column_dimensions["J"].width = 3
pp.column_dimensions["K"].width = 14
pp.column_dimensions["L"].width = 18
tulis_header(pp, ["Nama", "Status PTKP", "Gaji per Bulan (Rp)",
                  "Penghasilan Bruto Setahun (Rp)", "Biaya Jabatan (Rp)",
                  "Penghasilan Neto (Rp)", "PTKP (Rp)", "PKP (Rp)",
                  "PPh 21 Terutang (Rp)"])
for idx, (nama, status, gaji) in enumerate(karyawan, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate((nama, status, gaji), 1):
        c = pp.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col == 2 else "left")
        if col == 3:
            c.number_format = money_fmt
            c.alignment = Alignment(vertical="center", horizontal="right")
    # 6 kolom jawaban: kosong + kuning.
    for col in range(4, 10):
        c = pp.cell(row=rr, column=col)
        c.value = None
        c.fill = PatternFill("solid", fgColor=YELLOW)
        c.border = border
        c.number_format = money_fmt
        c.alignment = Alignment(vertical="center", horizontal="right")
    pp.row_dimensions[rr].height = 16
pp.freeze_panes = "A5"
pp.auto_filter.ref = "A4:I29"

# Tabel acuan PTKP di kanan atas (K1:L9), sejajar dengan judul + header tabel.
pp.merge_cells("K1:L1")
c = pp["K1"]; c.value = "Tabel PTKP 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
pp.merge_cells("K2:L2")
c = pp["K2"]; c.value = "Acuan VLOOKUP — berdasarkan Status PTKP"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
pp.merge_cells("K3:L3")
c = pp["K3"]; c.value = "Pakai VLOOKUP dari kolom B."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
for i, h in enumerate(["Status PTKP", "PTKP (Rp)"], 11):
    c = pp.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
for idx, status in enumerate(["TK/0", "K/0", "K/1", "K/2", "K/3"], 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = pp.cell(row=rr, column=11, value=status); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = pp.cell(row=rr, column=12, value=PTKP[status]); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt
    c.alignment = Alignment(vertical="center", horizontal="right")
    pp.row_dimensions[rr].height = 16

# ---------- Blok Rekap: Total PPh 21 Terutang ----------
pp.merge_cells("A30:I30")  # baris pemisah kosong
pp.merge_cells("A31:I31")
c = pp.cell(row=31, column=1, value="Rekap — Total PPh 21 Terutang")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
c.alignment = Alignment(vertical="center")
pp.row_dimensions[31].height = 20
pp.merge_cells("A32:C32")
a = pp.cell(row=32, column=1, value="Total PPh 21 Terutang"); a.font = label_font
a.fill = PatternFill("solid", fgColor=CREAM2); a.border = border
a.alignment = Alignment(vertical="center")
for col in range(2, 4):
    cc = pp.cell(row=32, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
for col in range(4, 9):
    cc = pp.cell(row=32, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
c = pp.cell(row=32, column=9)
c.value = None
c.fill = PatternFill("solid", fgColor=YELLOW)
c.border = border
c.number_format = money_fmt
c.alignment = Alignment(vertical="center", horizontal="right")
pp.row_dimensions[32].height = 18
pp.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "karyawan_harapan": karyawan_harapan,
    "hadiah_koin": 10000,
    "kode_tantangan": "U-12",
    "sheets": ["Instruksi", "PPh 21"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-12-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-12",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-12 Office Quest",
    "total_pph21": total_pph21,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Karyawan: {len(karyawan)}; status: {dict(hitung_status)}")
print(f"PKP = 0: {pkp_nol}")
print(f"Biaya jabatan tepat 6.000.000: {batas_tepat}")
print(f"Lapis terisi: {dict(hitung_lapis)}")
print(f"Total PPh 21 terutang: {total_pph21}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
