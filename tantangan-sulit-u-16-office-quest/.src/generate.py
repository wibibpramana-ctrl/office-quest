#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-16 Office Quest (xlsx).

Konsolidasi Laporan Lima Cabang Retail — 5 cabang mengirim laporan dalam
format yang SENGAJA tidak seragam; pemain menyeragamkan ke 4 akun standar,
menjumlahkan per akun, menghitung kontribusi laba November, dan menandai
cabang yang labanya negatif dua bulan berturut-turut.
Pola + palet Forest Cream sama seperti M-02-M-04/S-14/U-10.
Generator ini juga menulis meta.json dari data yang sama (satu sumber
kebenaran), seperti M-09/M-13/S-05/U-10.

Data (dirancang supaya semua syarat terpenuhi):
- 5 cabang, 2 bulan (Oktober, November 2026), 4 akun standar:
  Penjualan (netto), HPP, Biaya Operasional, Laba = Penjualan-HPP-Biaya.
- Semua jumlah uang kelipatan 100.000 — KECUALI Penjualan Bruto dan PPN
  Bandung (Bruto = Netto x 1,11 persis, jadi kelipatan 111.000; PPN =
  Netto x 0,11, kelipatan 11.000). Pembagian Bruto / 1,11 selalu bulat.
- Laba November: JP 35, Bandung 28, Surabaya 22, Medan -4, JS 19 jt —
  total TEPAT 100.000.000; kontribusi 35/28/22/-4/19% (persen bulat).
- Laba Oktober: JP 30, Bandung 24, Surabaya 18, Medan -6, JS -3 jt —
  semua berbeda per bulan; Medan rugi KEDUA bulan; Jakarta Selatan rugi
  SATU bulan saja (Oktober) — jebakan untuk "rugi 2 bulan berturut-turut".
- Format sumber tidak seragam: JP rapi (dengan baris Laba); Bandung
  Penjualan termasuk PPN + baris PPN terpisah; Surabaya urutan akun
  berbeda, "Pendapatan" = Penjualan, biaya NEGATIF; Medan dua tabel
  terpisah dengan urutan akun berbeda; Jakarta Selatan transpos
  (bulan = baris, akun = kolom) + "Omzet"/"Biaya Pokok"/"Biaya Lain".
"""
import json
import math
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-16-office-quest.xlsx")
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
section_font = Font(name="Calibri", size=12, bold=True, color=GREEN)
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

# ---------------- Data ----------------
CABANG = ["Jakarta Pusat", "Bandung", "Surabaya", "Medan", "Jakarta Selatan"]
BULAN = ["Oktober", "November"]
AKUN = ["Penjualan", "HPP", "Biaya Operasional", "Laba"]

# (penjualan_netto, hpp, biaya_operasional) per cabang per bulan, dalam Rp.
DATA = {
    "Jakarta Pusat": {"Oktober": (110000000, 50000000, 30000000),
                      "November": (120000000, 55000000, 30000000)},
    "Bandung": {"Oktober": (85000000, 38000000, 23000000),
                "November": (95000000, 42000000, 25000000)},
    "Surabaya": {"Oktober": (80000000, 38000000, 24000000),
                 "November": (88000000, 40000000, 26000000)},
    "Medan": {"Oktober": (55000000, 36000000, 25000000),
              "November": (60000000, 38000000, 26000000)},
    "Jakarta Selatan": {"Oktober": (68000000, 40000000, 31000000),
                        "November": (76000000, 35000000, 22000000)},
}


def laba(cabang, bulan):
    p, h, b = DATA[cabang][bulan]
    return p - h - b


# ---------------- Asersi desain (gagal bila data tidak memenuhi syarat) ----------------
for cab in CABANG:
    for bln in BULAN:
        p, h, b = DATA[cab][bln]
        assert p % 100000 == 0 and h % 100000 == 0 and b % 100000 == 0, \
            "Semua jumlah uang harus kelipatan 100.000"
for bln in BULAN:
    assert len({laba(c, bln) for c in CABANG}) == 5, \
        f"Laba {bln} tiap cabang harus berbeda"
    assert len({DATA[c][bln][0] for c in CABANG}) == 5, \
        f"Penjualan {bln} tiap cabang harus berbeda"
rugi_dua = [c for c in CABANG
            if laba(c, "Oktober") < 0 and laba(c, "November") < 0]
assert rugi_dua == ["Medan"], f"Harus tepat 1 cabang rugi 2 bulan (Medan), dapat {rugi_dua}"
rugi_satu = [c for c in CABANG
             if (laba(c, "Oktober") < 0) != (laba(c, "November") < 0)]
assert rugi_satu == ["Jakarta Selatan"], \
    f"Harus tepat 1 cabang rugi 1 bulan (Jakarta Selatan), dapat {rugi_satu}"
total_laba_nov = sum(laba(c, "November") for c in CABANG)
assert total_laba_nov == 100000000, \
    f"Total Laba November harus tepat 100.000.000, dapat {total_laba_nov}"
for c in CABANG:
    assert laba(c, "November") % 1000000 == 0, \
        "Laba November tiap cabang harus kelipatan 1.000.000"
    kontrib = Fraction(laba(c, "November"), total_laba_nov) * 100
    assert kontrib.denominator == 1, \
        f"Kontribusi {c} harus persen bulat, dapat {kontrib}"
for cab in CABANG:
    for bln in BULAN:
        netto = DATA[cab][bln][0] if cab == "Bandung" else None
        if netto is not None:
            assert (netto * 111) % 100 == 0, "Bruto Bandung harus bulat"
            assert (netto * 11) % 100 == 0, "PPN Bandung harus bulat"

tot_okt = [sum(DATA[c]["Oktober"][i] for c in CABANG) for i in range(3)]
tot_nov = [sum(DATA[c]["November"][i] for c in CABANG) for i in range(3)]
tot_okt.append(tot_okt[0] - tot_okt[1] - tot_okt[2])
tot_nov.append(tot_nov[0] - tot_nov[1] - tot_nov[2])

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-16 Office Quest"
wb.properties.creator = "Office Quest"


def judul_sheet(ws, n_col, judul, subjudul, catatan):
    """Baris 1-3 standar: judul hijau, subjudul hijau tua, catatan miring."""
    last = get_column_letter(n_col)
    ws.merge_cells(f"A1:{last}1")
    c = ws.cell(row=1, column=1, value=judul); c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{last}2")
    c = ws.cell(row=2, column=1, value=subjudul); c.font = sub_font
    c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 18
    ws.merge_cells(f"A3:{last}3")
    c = ws.cell(row=3, column=1, value=catatan)
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY)
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 28


def tulis_header(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 22


def sel_uang(ws, row, col, nilai, kuning=False, fmt="#,##0"):
    c = ws.cell(row=row, column=col, value=nilai)
    c.font = body_font
    c.fill = PatternFill("solid", fgColor=YELLOW if kuning else WHITE)
    c.border = border; c.number_format = fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    return c


def sel_jawaban(ws, row, col, fmt="#,##0"):
    return sel_uang(ws, row, col, None, kuning=True, fmt=fmt)


def baris_data(ws, row, label, nilai_list, genap):
    fill = PatternFill("solid", fgColor=CREAM) if genap else PatternFill("solid", fgColor=WHITE)
    c = ws.cell(row=row, column=1, value=label); c.font = body_font; c.fill = fill
    c.border = border; c.alignment = Alignment(vertical="center")
    for i, v in enumerate(nilai_list, 2):
        cc = ws.cell(row=row, column=i, value=v); cc.font = body_font; cc.fill = fill
        cc.border = border; cc.number_format = "#,##0"
        cc.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[row].height = 16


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
c = ws["A1"]; c.value = "U-16 — Konsolidasi Laporan Lima Cabang Retail"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-16"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Rekap & Laporan — studi kasus retail"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Kesulitannya bukan di rumus, tapi di format sumber yang sengaja tidak seragam."),
]
r = 4
for label, val in info:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    a = ws.cell(row=r, column=1, value=label); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    b = ws.cell(row=r, column=3, value=val); b.font = body_font; b.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 18
    r += 1

r += 1  # baris 11 kosong
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Cerita"); c.font = section_font; r += 1
cerita = ("Jaringan retail dengan 5 cabang mengirim laporan dalam format yang tidak seragam: "
          "ada cabang yang memisahkan PPN, ada yang tidak, dan urutan akunnya berbeda-beda. "
          "Laporan-laporan itu harus diseragamkan ke satu format supaya laba tiap cabang "
          "bisa dibandingkan dan dijumlahkan.")
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita); c.font = body_font; c.alignment = wrap
baris_cerita = math.ceil(len(cerita) / 125)
for rr in (r, r + 1):
    ws.row_dimensions[rr].height = max(16, math.ceil(baris_cerita * 15 / 2))
r += 3  # baris 15 kosong

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = section_font; r += 1
steps = [
    "1.  Buka 5 sheet cabang (Jakarta Pusat, Bandung, Surabaya, Medan, Jakarta Selatan). Seragamkan tiap laporan ke 4 akun standar — Penjualan (netto), HPP, Biaya Operasional, Laba. Bandung: Penjualan di sana TERMASUK PPN, jadi Penjualan netto = Bruto ÷ 1,11 — contoh untuk Oktober (baris 5): =B5/1,11; baris PPN tidak masuk konsolidasi. Surabaya: “Pendapatan” = Penjualan, dan biaya yang bertanda negatif diubah jadi positif — contoh HPP Oktober (baris 5): =-B5. Medan: gabungkan kedua tabel bulanannya. Jakarta Selatan: bacalah tabel transposnya — “Omzet” = Penjualan, “Biaya Pokok” = HPP, “Biaya Lain” = Biaya Operasional.",
    "2.  Di sheet “Konsolidasi”, isi blok Oktober (baris 6–9) dan blok November (baris 13–16): tiap sel per cabang per akun diisi dari sheet cabangnya (boleh SUMIF lintas sheet), Total dengan SUM — contoh Total Penjualan Oktober (baris 6): =SUM(B6:F6). Contoh SUMIF lintas sheet: Jakarta Pusat, Penjualan Oktober — =SUMIF('Jakarta Pusat'!A5:A8,\"Penjualan\",'Jakarta Pusat'!B5:B8); Surabaya, Pendapatan Oktober — =SUMIF('Surabaya'!A5:A7,\"Pendapatan\",'Surabaya'!B5:B7); Medan, Penjualan Oktober — =SUMIF('Medan'!A6:A8,\"Penjualan\",'Medan'!B6:B8) (tabel November Medan ada di baris 12–14, polanya sama). Jakarta Selatan dibaca langsung (tabel transpos): Omzet Oktober — ='Jakarta Selatan'!B5. Bandung diisi dengan rumus pembagian dari langkah 1, bukan SUMIF.",
    "3.  Isi Laba tiap cabang = Penjualan − HPP − Biaya Operasional — contoh untuk Jakarta Pusat Oktober (baris 9, kolom B): =B6-B7-B8. Periksa dengan baris Laba di sheet cabang: Jakarta Pusat sudah menulisnya, cabang lain harus dihitung.",
    "4.  Di blok “Kontribusi Laba — November” (baris 20–24), isi Laba November tiap cabang — boleh referensi ke blok November, contoh untuk Jakarta Pusat: =B16 — lalu isi Kontribusi = Laba Cabang ÷ Total Laba November (sel sudah diformat persen) — contoh untuk Jakarta Pusat: =B20/G16.",
    "5.  Isi “Cabang yang Rugi 2 Bulan Berturut-turut” (baris 26, sel kuning) dengan nama cabang yang labanya negatif di Oktober DAN November. Perhatian: cabang yang rugi satu bulan saja tidak dihitung — periksa kedua bulan sebelum menulis namanya.",
    "6.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = max(28, math.ceil(len(s) / 125) * 15 + 4); r += 1
r += 1
catatan = ("Catatan penilaian: yang diperiksa adalah blok Konsolidasi Oktober dan November "
           "(Penjualan, HPP, Biaya Operasional, Laba tiap cabang dan Total), blok Kontribusi "
           "Laba November (Laba dan Kontribusi tiap cabang), dan nama cabang yang rugi dua "
           "bulan berturut-turut. Satu angka salah mengurangi skor. Penjualan Bandung yang "
           "masuk konsolidasi adalah netto (Bruto ÷ 1,11), bukan bruto; biaya Surabaya yang "
           "bertanda negatif harus dibalik jadi positif.")
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan); c.font = small_font; c.alignment = wrap
baris_catatan = math.ceil(len(catatan) / 125)
for rr in (r, r + 1):
    ws.row_dimensions[rr].height = max(16, math.ceil(baris_catatan * 15 / 2))

SUB = "U-16  •  Konsolidasi Laporan Lima Cabang Retail  •  Pemberi: Pak Bima"

# ---------- Sheet 2: Jakarta Pusat (format rapi) ----------
jp = wb.create_sheet("Jakarta Pusat")
jp.sheet_properties.pageSetUpPr.fitToPage = True
jp.page_setup.orientation = "portrait"; jp.page_setup.paperSize = jp.PAPERSIZE_A4
jp.page_setup.fitToWidth = 1; jp.page_setup.fitToHeight = 1
jp.print_title_rows = "1:4"
for i, w in enumerate([26, 20, 20], 1):
    jp.column_dimensions[get_column_letter(i)].width = w
judul_sheet(jp, 3, "Laporan Cabang — Jakarta Pusat", SUB,
            "Format rapi: Akun di kolom A, Oktober di kolom B, November di kolom C. Baris Laba sudah terisi — pakai untuk memeriksa hitunganmu.")
tulis_header(jp, 4, ["Akun", "Oktober", "November"])
for idx, akun in enumerate(AKUN, 1):
    rr = 4 + idx
    p, h, b = DATA["Jakarta Pusat"]["Oktober"]
    p2, h2, b2 = DATA["Jakarta Pusat"]["November"]
    nilai = {"Penjualan": (p, p2), "HPP": (h, h2),
             "Biaya Operasional": (b, b2),
             "Laba": (laba("Jakarta Pusat", "Oktober"), laba("Jakarta Pusat", "November"))}[akun]
    baris_data(jp, rr, akun, list(nilai), idx % 2 == 0)
jp.freeze_panes = "A5"
jp.auto_filter.ref = "A4:C8"

# ---------- Sheet 3: Bandung (Penjualan termasuk PPN) ----------
bd = wb.create_sheet("Bandung")
bd.sheet_properties.pageSetUpPr.fitToPage = True
bd.page_setup.orientation = "portrait"; bd.page_setup.paperSize = bd.PAPERSIZE_A4
bd.page_setup.fitToWidth = 1; bd.page_setup.fitToHeight = 1
bd.print_title_rows = "1:4"
for i, w in enumerate([30, 20, 20], 1):
    bd.column_dimensions[get_column_letter(i)].width = w
judul_sheet(bd, 3, "Laporan Cabang — Bandung", SUB,
            "Penjualan di sini TERMASUK PPN (bruto). Hitung Penjualan netto = Bruto ÷ 1,11 — baris PPN tidak masuk konsolidasi.")
tulis_header(bd, 4, ["Akun", "Oktober", "November"])
bruto = {bln: DATA["Bandung"][bln][0] * 111 // 100 for bln in BULAN}
ppn = {bln: DATA["Bandung"][bln][0] * 11 // 100 for bln in BULAN}
baris_bd = [
    ("Penjualan Bruto (termasuk PPN)", [bruto["Oktober"], bruto["November"]]),
    ("PPN", [ppn["Oktober"], ppn["November"]]),
    ("HPP", [DATA["Bandung"]["Oktober"][1], DATA["Bandung"]["November"][1]]),
    ("Biaya Operasional", [DATA["Bandung"]["Oktober"][2], DATA["Bandung"]["November"][2]]),
]
for idx, (label, nilai) in enumerate(baris_bd, 1):
    baris_data(bd, 4 + idx, label, nilai, idx % 2 == 0)
bd.freeze_panes = "A5"
bd.auto_filter.ref = "A4:C8"

# ---------- Sheet 4: Surabaya (urutan berbeda, "Pendapatan", biaya negatif) ----------
sb = wb.create_sheet("Surabaya")
sb.sheet_properties.pageSetUpPr.fitToPage = True
sb.page_setup.orientation = "portrait"; sb.page_setup.paperSize = sb.PAPERSIZE_A4
sb.page_setup.fitToWidth = 1; sb.page_setup.fitToHeight = 1
sb.print_title_rows = "1:4"
for i, w in enumerate([26, 20, 20], 1):
    sb.column_dimensions[get_column_letter(i)].width = w
judul_sheet(sb, 3, "Laporan Cabang — Surabaya", SUB,
            "Urutan akun berbeda dan namanya tidak sama: “Pendapatan” = Penjualan. Biaya ditulis NEGATIF — ubah jadi positif di konsolidasi.")
tulis_header(sb, 4, ["Akun", "Oktober", "November"])
baris_sb = [
    ("HPP", [-DATA["Surabaya"]["Oktober"][1], -DATA["Surabaya"]["November"][1]]),
    ("Pendapatan", [DATA["Surabaya"]["Oktober"][0], DATA["Surabaya"]["November"][0]]),
    ("Biaya Operasional", [-DATA["Surabaya"]["Oktober"][2], -DATA["Surabaya"]["November"][2]]),
]
for idx, (label, nilai) in enumerate(baris_sb, 1):
    baris_data(sb, 4 + idx, label, nilai, idx % 2 == 0)
sb.freeze_panes = "A5"
sb.auto_filter.ref = "A4:C7"

# ---------- Sheet 5: Medan (dua tabel terpisah, urutan berbeda) ----------
md = wb.create_sheet("Medan")
md.sheet_properties.pageSetUpPr.fitToPage = True
md.page_setup.orientation = "portrait"; md.page_setup.paperSize = md.PAPERSIZE_A4
md.page_setup.fitToWidth = 1; md.page_setup.fitToHeight = 1
md.print_title_rows = "1:4"
for i, w in enumerate([26, 20], 1):
    md.column_dimensions[get_column_letter(i)].width = w
judul_sheet(md, 2, "Laporan Cabang — Medan", SUB,
            "Dua tabel terpisah — Oktober di atas, November di bawah — dan urutan akunnya berbeda di tiap tabel.")
md.merge_cells("A4:B4")
c = md.cell(row=4, column=1, value="Oktober 2026"); c.font = section_font; c.alignment = Alignment(vertical="center")
md.row_dimensions[4].height = 20
tulis_header(md, 5, ["Akun", "Jumlah (Rp)"])
baris_md_okt = [
    ("Biaya Operasional", DATA["Medan"]["Oktober"][2]),
    ("Penjualan", DATA["Medan"]["Oktober"][0]),
    ("HPP", DATA["Medan"]["Oktober"][1]),
]
for idx, (label, nilai) in enumerate(baris_md_okt, 1):
    baris_data(md, 5 + idx, label, [nilai], idx % 2 == 0)
# Baris 9 kosong pemisah.
md.merge_cells("A10:B10")
c = md.cell(row=10, column=1, value="November 2026"); c.font = section_font; c.alignment = Alignment(vertical="center")
md.row_dimensions[10].height = 20
tulis_header(md, 11, ["Akun", "Jumlah (Rp)"])
baris_md_nov = [
    ("HPP", DATA["Medan"]["November"][1]),
    ("Biaya Operasional", DATA["Medan"]["November"][2]),
    ("Penjualan", DATA["Medan"]["November"][0]),
]
for idx, (label, nilai) in enumerate(baris_md_nov, 1):
    baris_data(md, 11 + idx, label, [nilai], idx % 2 == 0)
md.freeze_panes = "A6"
md.auto_filter.ref = "A5:B8"

# ---------- Sheet 6: Jakarta Selatan (transpos: bulan = baris, akun = kolom) ----------
js = wb.create_sheet("Jakarta Selatan")
js.sheet_properties.pageSetUpPr.fitToPage = True
js.page_setup.orientation = "portrait"; js.page_setup.paperSize = js.PAPERSIZE_A4
js.page_setup.fitToWidth = 1; js.page_setup.fitToHeight = 1
js.print_title_rows = "1:4"
for i, w in enumerate([20, 20, 20, 20], 1):
    js.column_dimensions[get_column_letter(i)].width = w
judul_sheet(js, 4, "Laporan Cabang — Jakarta Selatan", SUB,
            "Bulan sebagai BARIS dan akun sebagai KOLOM (kebalikan dari cabang lain). “Omzet” = Penjualan, “Biaya Pokok” = HPP, “Biaya Lain” = Biaya Operasional.")
tulis_header(js, 4, ["Bulan", "Omzet (Rp)", "Biaya Pokok (Rp)", "Biaya Lain (Rp)"])
for idx, bln in enumerate(BULAN, 1):
    rr = 4 + idx
    p, h, b = DATA["Jakarta Selatan"][bln]
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = js.cell(row=rr, column=1, value=bln); c.font = body_font; c.fill = fill
    c.border = border; c.alignment = Alignment(vertical="center")
    for col, v in enumerate((p, h, b), 2):
        cc = js.cell(row=rr, column=col, value=v); cc.font = body_font; cc.fill = fill
        cc.border = border; cc.number_format = "#,##0"
        cc.alignment = Alignment(horizontal="right", vertical="center")
    js.row_dimensions[rr].height = 16
js.freeze_panes = "A5"
js.auto_filter.ref = "A4:D6"

# ---------- Sheet 7: Konsolidasi ----------
ks = wb.create_sheet("Konsolidasi")
ks.sheet_properties.pageSetUpPr.fitToPage = True
ks.page_setup.orientation = "landscape"; ks.page_setup.paperSize = ks.PAPERSIZE_A4
ks.page_setup.fitToWidth = 1; ks.page_setup.fitToHeight = 1
ks.print_title_rows = "1:3"
for i, w in enumerate([24, 18, 18, 18, 18, 18, 18], 1):
    ks.column_dimensions[get_column_letter(i)].width = w
judul_sheet(ks, 7, "Konsolidasi — Laporan Lima Cabang Retail", SUB,
            "Isi sel kuning dari sheet cabang (seragamkan dulu formatnya), Total dengan SUM.")

header_kons = ["Akun"] + CABANG + ["Total"]


def blok_konsolidasi(baris_judul, bulan):
    ks.merge_cells(start_row=baris_judul, start_column=1, end_row=baris_judul, end_column=7)
    c = ks.cell(row=baris_judul, column=1, value=f"Konsolidasi — {bulan} 2026")
    c.font = section_font; c.alignment = Alignment(vertical="center")
    ks.row_dimensions[baris_judul].height = 20
    tulis_header(ks, baris_judul + 1, header_kons)
    for idx, akun in enumerate(AKUN, 1):
        rr = baris_judul + 1 + idx
        fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
        c = ks.cell(row=rr, column=1, value=akun); c.font = body_font; c.fill = fill
        c.border = border; c.alignment = Alignment(vertical="center")
        for col in range(2, 8):
            sel_jawaban(ks, rr, col, "#,##0")
        ks.row_dimensions[rr].height = 18


blok_konsolidasi(4, "Oktober")   # judul 4, header 5, data 6-9
# Baris 10 kosong pemisah.
blok_konsolidasi(11, "November")  # judul 11, header 12, data 13-16
# Baris 17 kosong pemisah.

ks.merge_cells("A18:G18")
c = ks.cell(row=18, column=1, value="Kontribusi Laba — November 2026")
c.font = section_font; c.alignment = Alignment(vertical="center")
ks.row_dimensions[18].height = 20
tulis_header(ks, 19, ["Cabang", "Laba November (Rp)", "Kontribusi", "", "", "", ""])
ks.merge_cells("D19:G19")
c = ks.cell(row=19, column=4, value="Kontribusi = Laba Cabang ÷ Total Laba November")
c.font = Font(name="Calibri", size=10, italic=True, color=GREY)
c.fill = PatternFill("solid", fgColor=WHITE)
c.alignment = Alignment(vertical="center")
for idx, cab in enumerate(CABANG, 1):
    rr = 19 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ks.cell(row=rr, column=1, value=cab); c.font = body_font; c.fill = fill
    c.border = border; c.alignment = Alignment(vertical="center")
    sel_jawaban(ks, rr, 2, "#,##0")
    sel_jawaban(ks, rr, 3, "0%")
    ks.row_dimensions[rr].height = 18
# Baris 25 kosong pemisah.
c = ks.cell(row=26, column=1, value="Cabang yang Rugi 2 Bulan Berturut-turut")
c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
c.alignment = Alignment(vertical="center", wrap_text=True)
sel_jawaban(ks, 26, 2, "General")
ks.merge_cells("C26:G26")
c = ks.cell(row=26, column=3, value="Nama cabang yang labanya negatif di Oktober DAN November 2026.")
c.font = small_font; c.alignment = Alignment(vertical="center", wrap_text=True)
ks.row_dimensions[26].height = 32

ks.freeze_panes = "A6"

# ---------------- meta.json (satu sumber kebenaran: data yang sama) ----------------
konsolidasi = []
for bln, tot in (("Oktober", tot_okt), ("November", tot_nov)):
    for cab in CABANG:
        p, h, b = DATA[cab][bln]
        konsolidasi.append({
            "bulan": bln, "cabang": cab, "penjualan_netto": p,
            "hpp": h, "biaya_operasional": b, "laba": p - h - b,
        })
    konsolidasi.append({
        "bulan": bln, "cabang": "Total", "penjualan_netto": tot[0],
        "hpp": tot[1], "biaya_operasional": tot[2], "laba": tot[3],
    })
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-16",
    "sheets": ["Instruksi", "Jakarta Pusat", "Bandung", "Surabaya", "Medan",
               "Jakarta Selatan", "Konsolidasi"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-16-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-16",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-16 Office Quest",
    "type": "spreadsheet",
    "konsolidasi_harapan": konsolidasi,
    "kontribusi_laba": [
        {"cabang": cab, "laba_november": laba(cab, "November"),
         "kontribusi": float(Fraction(laba(cab, "November"), total_laba_nov))}
        for cab in CABANG
    ],
    "cabang_rugi_berturut": "Medan",
    "laba_per_cabang_bulanan": [
        {"cabang": cab, "oktober": laba(cab, "Oktober"),
         "november": laba(cab, "November")}
        for cab in CABANG
    ],
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

wb.save(OUT)
print(f"Total Laba Oktober: {tot_okt[3]}; Total Laba November: {tot_nov[3]}")
print(f"Laba per cabang November: {dict((c, laba(c, 'November')) for c in CABANG)}")
print(f"Kontribusi November: {dict((c, float(Fraction(laba(c, 'November'), total_laba_nov))) for c in CABANG)}")
print(f"Cabang rugi 2 bulan berturut-turut: {rugi_dua[0]}; rugi 1 bulan: {rugi_satu[0]}")
print("Saved:", OUT)
print("Saved:", META)
