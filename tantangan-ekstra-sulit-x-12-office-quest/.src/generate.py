#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-12 Office Quest (xlsx).

X-12 — Anggaran Induk Satu Kuartal Penuh (Pak Bima, skor >= 85).
Tujuh anggaran berantai: penjualan -> produksi -> pembelian bahan ->
tenaga kerja -> overhead -> kas -> laporan laba rugi anggaran.

DESAIN ANGKA (dipilih supaya semua syarat terpenuhi):
- Penjualan unit Jan/Feb/Mar 10.000/15.000/20.000, prakiraan April 25.000.
  Semuanya kelipatan 5.000 (bukan 10.000/12.000/14.000 seperti contoh brief):
  dengan penjualan 12.000, persediaan akhir Jan = 20% x 12.000 = 2.400
  sehingga produksi Jan = 10.400 (bukan kelipatan 1.000) dan pembelian
  bahan Maret = 29.120 kg -> biaya Rp291.200.000 (bukan kelipatan
  Rp1.000.000) — melanggar syarat (b). Dengan kelipatan 5.000, semua
  produksi kelipatan 1.000 dan semua pembelian bahan kelipatan 100 kg.
- Overhead variabel Rp2.500/unit (contoh brief) tidak bisa dipakai:
  11.000 unit x Rp2.500 = Rp27.500.000 (bukan kelipatan Rp1.000.000).
  Dipakai Rp5.000/unit; overhead tetap Rp48.000.000/bulan (bukan
  Rp50.000.000 contoh brief): 3 x 48jt = 144jt; 144jt / 48.000 unit
  produksi = Rp3.000/unit persis, sehingga overhead per unit =
  5.000 + 3.000 = Rp8.000 dan HPP per unit = 20.000 + 5.000 + 8.000
  = Rp33.000 (bilangan bulat). Dengan tetap Rp50jt, 150jt / 48.000
  = Rp3.125/unit — HPP per unit tidak bulat.
- Semua nilai uang kelipatan Rp1.000.000; saldo akhir kas >= minimum
  Rp100.000.000 di semua bulan (surplus 137jt/139jt/362jt);
  laba bersih anggaran Rp645.000.000 > 0.

Pola batch M-02-M-04: palet Forest Cream, subjudul "Status: DRAFT",
sel jawaban kuning (FFF3B0) KOSONG, 0 rumus terisi, meta.json ditulis
dari data yang sama (satu sumber kebenaran).
"""
import json
import os
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-12-office-quest.xlsx")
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
right = Alignment(vertical="center", horizontal="right")

# ---------------- Asumsi (satu sumber kebenaran) ----------------
HARGA_JUAL = 50_000
JUAL = {"januari": 10_000, "februari": 15_000, "maret": 20_000}
PRAKIRAAN_APRIL = 25_000
TAGIH_TUNAI = Fraction(3, 5)        # 60% di bulan penjualan
TAGIH_BERIKUT = Fraction(2, 5)      # 40% bulan berikut
PIUTANG_AWAL = 200_000_000
PERS_AKHIR_PERSEN = Fraction(1, 5)  # 20% dari penjualan bulan berikut
PERS_AWAL_JAN = 2_000               # = 20% x penjualan Januari (konsisten)
BAHAN_PER_UNIT = 2
HARGA_BAHAN = 10_000
PERS_BAHAN_PERSEN = Fraction(1, 10)  # 10% dari kebutuhan bulan berikut
PERS_BAHAN_AWAL_JAN = 2_200         # = 10% x kebutuhan Januari (konsisten)
UPAH_PER_UNIT = 5_000
OV_VAR_PER_UNIT = 5_000
OV_TETAP_PER_BULAN = 48_000_000
BAYAR_BULAN_INI = Fraction(1, 2)    # 50% di bulan pembelian
BAYAR_BULAN_BERIKUT = Fraction(1, 2)  # 50% bulan berikut
UTANG_AWAL = 100_000_000
KAS_AWAL_JAN = 150_000_000
KAS_MINIMUM = 100_000_000
BEBAN_ADMIN_PER_BULAN = 40_000_000
PERALATAN = {"januari": 0, "februari": 120_000_000, "maret": 0}

BULAN = ["januari", "februari", "maret"]
NAMA_BULAN = {"januari": "Januari", "februari": "Februari", "maret": "Maret"}


def hitung():
    """Seluruh rantai anggaran dengan Fraction. Semua hasil bilangan bulat."""
    p = {"penjualan": {}, "produksi": {}, "pembelian_bahan": {},
         "tenaga_kerja": {}, "overhead": {}, "kas": {}}
    # Blok 1 — Penjualan
    for b in BULAN:
        p["penjualan"][b] = {"unit_terjual": JUAL[b], "harga_jual": HARGA_JUAL,
                             "penjualan": JUAL[b] * HARGA_JUAL}
    # Blok 2 — Produksi
    pers_awal = {"januari": PERS_AWAL_JAN}
    for i, b in enumerate(BULAN):
        jual_berikut = JUAL[BULAN[i + 1]] if i < 2 else PRAKIRAAN_APRIL
        pers_akhir = Fraction(jual_berikut) * PERS_AKHIR_PERSEN
        assert pers_akhir.denominator == 1, f"persediaan akhir {b} tidak bulat"
        pers_akhir = int(pers_akhir)
        if i > 0:
            pers_awal[b] = p["produksi"][BULAN[i - 1]]["persediaan_akhir"]
        p["produksi"][b] = {"unit_terjual": JUAL[b], "persediaan_akhir": pers_akhir,
                            "persediaan_awal": pers_awal[b],
                            "unit_diproduksi": JUAL[b] + pers_akhir - pers_awal[b]}
    # Blok 3 — Pembelian bahan
    kebutuhan = {b: p["produksi"][b]["unit_diproduksi"] * BAHAN_PER_UNIT for b in BULAN}
    keb_april = PRAKIRAAN_APRIL * BAHAN_PER_UNIT
    pb_awal = {"januari": PERS_BAHAN_AWAL_JAN}
    assert Fraction(kebutuhan["januari"]) * PERS_BAHAN_PERSEN == PERS_BAHAN_AWAL_JAN
    for i, b in enumerate(BULAN):
        keb_berikut = kebutuhan[BULAN[i + 1]] if i < 2 else keb_april
        pb_akhir = Fraction(keb_berikut) * PERS_BAHAN_PERSEN
        assert pb_akhir.denominator == 1, f"persediaan akhir bahan {b} tidak bulat"
        pb_akhir = int(pb_akhir)
        if i > 0:
            pb_awal[b] = p["pembelian_bahan"][BULAN[i - 1]]["persediaan_akhir_bahan"]
        beli = kebutuhan[b] + pb_akhir - pb_awal[b]
        p["pembelian_bahan"][b] = {
            "unit_diproduksi": p["produksi"][b]["unit_diproduksi"],
            "bahan_per_unit": BAHAN_PER_UNIT, "kebutuhan_bahan": kebutuhan[b],
            "persediaan_akhir_bahan": pb_akhir, "persediaan_awal_bahan": pb_awal[b],
            "pembelian_bahan": beli, "harga_per_kg": HARGA_BAHAN,
            "biaya_pembelian": beli * HARGA_BAHAN}
    # Blok 4 — Tenaga kerja
    for b in BULAN:
        p["tenaga_kerja"][b] = {
            "unit_diproduksi": p["produksi"][b]["unit_diproduksi"],
            "upah_per_unit": UPAH_PER_UNIT,
            "biaya_tenaga_kerja": p["produksi"][b]["unit_diproduksi"] * UPAH_PER_UNIT}
    # Blok 5 — Overhead
    for b in BULAN:
        p["overhead"][b] = {
            "unit_diproduksi": p["produksi"][b]["unit_diproduksi"],
            "overhead_variabel": p["produksi"][b]["unit_diproduksi"] * OV_VAR_PER_UNIT,
            "overhead_tetap": OV_TETAP_PER_BULAN,
            "total_overhead": p["produksi"][b]["unit_diproduksi"] * OV_VAR_PER_UNIT + OV_TETAP_PER_BULAN}
    # Blok 6 — Kas
    saldo_awal = {"januari": KAS_AWAL_JAN}
    for i, b in enumerate(BULAN):
        terima = (Fraction(3, 5) * p["penjualan"][b]["penjualan"]
                  + (PIUTANG_AWAL if i == 0
                     else Fraction(2, 5) * p["penjualan"][BULAN[i - 1]]["penjualan"]))
        bayar = (Fraction(1, 2) * p["pembelian_bahan"][b]["biaya_pembelian"]
                 + (UTANG_AWAL if i == 0
                    else Fraction(1, 2) * p["pembelian_bahan"][BULAN[i - 1]]["biaya_pembelian"]))
        assert terima.denominator == 1 and bayar.denominator == 1
        saldo_akhir = (saldo_awal[b] + int(terima) - int(bayar)
                       - p["tenaga_kerja"][b]["biaya_tenaga_kerja"]
                       - p["overhead"][b]["total_overhead"]
                       - BEBAN_ADMIN_PER_BULAN - PERALATAN[b])
        p["kas"][b] = {
            "saldo_awal": saldo_awal[b], "penerimaan": int(terima),
            "pembayaran_pembelian": int(bayar),
            "biaya_tenaga_kerja": p["tenaga_kerja"][b]["biaya_tenaga_kerja"],
            "total_overhead": p["overhead"][b]["total_overhead"],
            "beban_administrasi": BEBAN_ADMIN_PER_BULAN,
            "pembelian_peralatan": PERALATAN[b], "saldo_akhir": saldo_akhir,
            "saldo_minimum": KAS_MINIMUM, "surplus": saldo_akhir - KAS_MINIMUM}
        if i < 2:
            saldo_awal[BULAN[i + 1]] = saldo_akhir
    # Blok 7 — Laba rugi anggaran
    tot_prod = sum(p["produksi"][b]["unit_diproduksi"] for b in BULAN)
    tot_ov = sum(p["overhead"][b]["total_overhead"] for b in BULAN)
    hpp_unit = Fraction(BAHAN_PER_UNIT) * HARGA_BAHAN + UPAH_PER_UNIT + Fraction(tot_ov) / tot_prod
    assert hpp_unit.denominator == 1, "HPP per unit tidak bulat"
    hpp_unit = int(hpp_unit)
    lr = {}
    for b in BULAN:
        hpp = hpp_unit * JUAL[b]
        lr[b] = {"penjualan": p["penjualan"][b]["penjualan"], "hpp_per_unit": hpp_unit,
                 "unit_terjual": JUAL[b], "hpp": hpp,
                 "laba_kotor": p["penjualan"][b]["penjualan"] - hpp,
                 "beban_administrasi": BEBAN_ADMIN_PER_BULAN,
                 "laba_bersih": p["penjualan"][b]["penjualan"] - hpp - BEBAN_ADMIN_PER_BULAN}
    tot_jual = sum(JUAL.values())
    tot_penj = sum(p["penjualan"][b]["penjualan"] for b in BULAN)
    tot_hpp = hpp_unit * tot_jual
    lr["total"] = {"penjualan": tot_penj, "hpp_per_unit": hpp_unit, "unit_terjual": tot_jual,
                   "hpp": tot_hpp, "laba_kotor": tot_penj - tot_hpp,
                   "beban_administrasi": 3 * BEBAN_ADMIN_PER_BULAN,
                   "laba_bersih": tot_penj - tot_hpp - 3 * BEBAN_ADMIN_PER_BULAN}
    # Asersi rancangan
    semua_uang = []
    for blok in ("penjualan", "pembelian_bahan", "tenaga_kerja", "overhead", "kas"):
        for b in BULAN:
            for k, v in p[blok][b].items():
                if "rp" in k or k in ("penjualan", "biaya_pembelian", "biaya_tenaga_kerja",
                                     "overhead_variabel", "overhead_tetap", "total_overhead",
                                     "saldo_awal", "penerimaan", "pembayaran_pembelian",
                                     "beban_administrasi", "pembelian_peralatan",
                                     "saldo_akhir", "saldo_minimum", "surplus"):
                    semua_uang.append(v)
    semua_uang += [lr["total"][k] for k in ("penjualan", "hpp", "laba_kotor",
                                            "beban_administrasi", "laba_bersih")]
    assert all(v % 1_000_000 == 0 for v in semua_uang), "ada nilai uang bukan kelipatan 1jt"
    assert all(p["kas"][b]["saldo_akhir"] >= KAS_MINIMUM for b in BULAN), "ada defisit kas"
    assert all(p["kas"][b]["surplus"] > 0 for b in BULAN), "surplus harus positif"
    assert lr["total"]["laba_bersih"] > 0, "laba bersih harus positif"
    return p, lr, hpp_unit


ANGGARAN, LABA_RUGI, HPP_UNIT = hitung()

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-12 Office Quest"
wb.properties.creator = "Office Quest"


def judul_sheet(ws_, ncols, judul, subjudul, catatan):
    for col, w in zip("ABCDE", [46, 19, 19, 19, 19][:ncols]):
        ws_.column_dimensions[col].width = w
    ws_.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws_["A1"]; c.value = judul; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
    ws_.row_dimensions[1].height = 30
    ws_.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    c = ws_["A2"]; c.value = subjudul; c.font = sub_font
    c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws_.row_dimensions[2].height = 18
    ws_.merge_cells(start_row=3, start_column=1, end_row=3, end_column=ncols)
    c = ws_["A3"]; c.value = catatan
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY)
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws_.row_dimensions[3].height = 16


def judul_blok(ws_, row, teks, ncols):
    ws_.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws_.cell(row=row, column=1, value=teks)
    c.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    ws_.row_dimensions[row].height = 22


def header_tabel(ws_, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws_.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws_.row_dimensions[row].height = 22


def baris_anggaran(ws_, row, label, nilai, genap, tebal=False, persen=None):
    """nilai: list per kolom B.. (None = sel jawaban kuning kosong).
    persen: indeks kolom (0-based dari B) yang memakai format persen."""
    f = Font(name="Calibri", size=11, bold=tebal, color=BLACK)
    fill = PatternFill("solid", fgColor=CREAM) if genap else PatternFill("solid", fgColor=WHITE)
    c = ws_.cell(row=row, column=1, value=label); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    for j, v in enumerate(nilai):
        col = 2 + j
        c = ws_.cell(row=row, column=col)
        if v is None:
            c.fill = PatternFill("solid", fgColor=YELLOW)
        else:
            c.value = v; c.fill = fill
        c.font = f; c.border = border; c.alignment = right
        c.number_format = "#,##0"
    ws_.row_dimensions[row].height = 18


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
c = ws["A1"]; c.value = "X-12 — Anggaran Induk Satu Kuartal Penuh"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-12"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Studi Kasus — Master Budget"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian) + EKS-13 Jas Direktur Hitam Lis Emas"),
    ("Syarat lulus", "Skor ≥ 85"),
    ("Perkiraan", "Tantangan berantai terpanjang di katalog; pemeriksa mengecek mata rantai antar anggarannya, bukan hanya angka akhir."),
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
c = ws.cell(row=r, column=1, value="Perusahaan dagang tempat Pak Bima bekerja menyusun anggaran induk untuk kuartal berikutnya (Januari–Maret). Semua anggarannya saling mengunci: penjualan menentukan produksi, produksi menentukan pembelian dan tenaga kerja, dan semuanya bermuara ke anggaran kas — satu angka salah di awal merusak semuanya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Asumsi & Data Awal”. Semua asumsi sudah terisi: harga jual, penjualan tiap bulan dan prakiraan April, pola penagihan dan pembayaran, persediaan, bahan, upah, overhead, saldo kas awal, dan beban administrasi. Jangan mengubahnya.",
    "2.  Blok 1 — Anggaran Penjualan: isi Penjualan = Unit Terjual × Harga Jual — contoh Januari: =B7*B8. Lalu Blok 2 — Anggaran Produksi: isi Persediaan Akhir = 20% × penjualan bulan berikut — contoh Januari: =20%*C7 (Februari: =20%*D7; Maret memakai prakiraan April: =20%*'Asumsi & Data Awal'!B11). Persediaan Awal Januari sudah terisi (2.000 unit); Februari dan Maret = Persediaan Akhir bulan sebelumnya — contoh Februari: =B14. Unit Diproduksi = Unit Terjual + Persediaan Akhir − Persediaan Awal — contoh Januari: =B13+B14-B15. Unit Terjual di blok ini merujuk ke Blok 1 — contoh Januari: =B7.",
    "3.  Blok 3 — Anggaran Pembelian Bahan: isi Kebutuhan Bahan = Unit Diproduksi × Bahan per Unit — contoh Januari: =B20*B21. Persediaan Akhir Bahan = 10% × kebutuhan bulan berikut — contoh Januari: =10%*C22 (Februari: =10%*D22; Maret memakai kebutuhan April, yaitu prakiraan April × Bahan per Unit: =10%*'Asumsi & Data Awal'!B11*'Asumsi & Data Awal'!B20). Persediaan Awal Bahan Januari sudah terisi (2.200 kg); Februari dan Maret = Persediaan Akhir Bahan bulan sebelumnya — contoh Februari: =B23. Pembelian Bahan = Kebutuhan + Persediaan Akhir − Persediaan Awal — contoh Januari: =B22+B23-B24. Biaya Pembelian = Pembelian × Harga per kg — contoh Januari: =B25*B26. Unit Diproduksi di blok ini merujuk ke Blok 2 — contoh Januari: =B16.",
    "4.  Blok 4 — Anggaran Tenaga Kerja: isi Biaya Tenaga Kerja = Unit Diproduksi × Upah per Unit — contoh Januari: =B31*B32. Unit Diproduksi merujuk ke Blok 2 — contoh Januari: =B16.",
    "5.  Blok 5 — Anggaran Overhead: isi Overhead Variabel = Unit Diproduksi × tarif variabel — contoh Januari: =B37*'Asumsi & Data Awal'!B25. Total Overhead = Overhead Variabel + Overhead Tetap — contoh Januari: =B38+B39. Unit Diproduksi merujuk ke Blok 2 — contoh Januari: =B16.",
    "6.  Blok 6 — Anggaran Kas: Saldo Awal Januari sudah terisi (Rp150.000.000); Februari dan Maret = Saldo Akhir bulan sebelumnya — contoh Februari: =B51. Penerimaan Penjualan = 60% × Penjualan bulan ini + 40% × Penjualan bulan lalu — contoh Februari: =60%*C9+40%*B9; Januari memakai Piutang Awal: =60%*B9+'Asumsi & Data Awal'!B14. Pembayaran Pembelian = 50% × Biaya Pembelian bulan ini + 50% × Biaya Pembelian bulan lalu — contoh Februari: =50%*C27+50%*B27; Januari memakai Utang Awal: =50%*B27+'Asumsi & Data Awal'!B32. Biaya Tenaga Kerja merujuk ke Blok 4 — contoh Januari: =B33; Total Overhead merujuk ke Blok 5 — contoh Januari: =B40. Saldo Akhir Kas = Saldo Awal + Penerimaan − Pembayaran Pembelian − Biaya Tenaga Kerja − Total Overhead − Beban Administrasi − Pembelian Peralatan — contoh Januari: =B44+B45-B46-B47-B48-B49-B50. Surplus/(Defisit) = Saldo Akhir − Saldo Kas Minimum — contoh Januari: =B51-B52.",
    "7.  Blok 7 — Laporan Laba Rugi Anggaran: isi Penjualan tiap bulan dari Blok 1 — contoh Januari: =B9 (Total Kuartal: =SUM(B57:D57)). HPP per Unit = Bahan per Unit × Harga per kg + Upah per Unit + (Total Overhead kuartal ÷ Total Unit Diproduksi kuartal) — contoh kolom Total Kuartal: ='Asumsi & Data Awal'!B20*'Asumsi & Data Awal'!B21+'Asumsi & Data Awal'!B24+SUM(B40:D40)/SUM(B16:D16) (nilainya sama untuk tiap bulan). Unit Terjual tiap bulan dari Blok 1 — contoh Januari: =B7 (Total Kuartal: =SUM(B59:D59)). HPP = HPP per Unit × Unit Terjual — contoh Total Kuartal: =E58*E59. Laba Kotor = Penjualan − HPP — contoh Total Kuartal: =E57-E60. Beban Administrasi tiap bulan dari Blok 6 — contoh Januari: =B49 (Total Kuartal: =SUM(B62:D62)). Laba Bersih Anggaran = Laba Kotor − Beban Administrasi — contoh Total Kuartal: =E61-E62.",
    "8.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 85 = lulus, hadiah 15.000 koin + EKS-13 Jas Direktur Hitam Lis Emas diberikan sekali.",
]
for i, s in enumerate(steps):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 58 if i in (1, 2, 5, 6) else 30
    r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning di tujuh blok — mata rantai antar anggaran diperiksa, bukan hanya angka akhir. Satu angka salah di awal (misalnya Unit Diproduksi) merusak semua blok sesudahnya, jadi kerjakan berurutan dari Blok 1 ke Blok 7 dan periksa kembali tiap blok sebelum lanjut. Saldo Akhir Kas harus di atas Saldo Kas Minimum di semua bulan.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Asumsi & Data Awal ----------
da = wb.create_sheet("Asumsi & Data Awal")
da.sheet_properties.pageSetUpPr.fitToPage = True
da.page_setup.orientation = "portrait"; da.page_setup.paperSize = da.PAPERSIZE_A4
da.page_setup.fitToWidth = 1; da.page_setup.fitToHeight = 1
da.print_title_rows = "1:3"
judul_sheet(da, 3, "Asumsi & Data Awal — Anggaran Induk Kuartal I",
            "X-12  •  Anggaran Induk Satu Kuartal Penuh  •  Pemberi: Pak Bima",
            "Semua angka di bawah ini sudah terisi — ini asumsi dan data awal. Jangan mengubahnya; pakai untuk menyusun sheet “Anggaran Induk”.")
da.column_dimensions["A"].width = 46
da.column_dimensions["B"].width = 20
da.column_dimensions["C"].width = 56


def baris_asumsi(row, label, nilai, ket, genap, persen=False):
    f = Font(name="Calibri", size=11, bold=False, color=BLACK)
    fill = PatternFill("solid", fgColor=CREAM) if genap else PatternFill("solid", fgColor=WHITE)
    c = da.cell(row=row, column=1, value=label); c.font = f; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    c = da.cell(row=row, column=2, value=nilai); c.font = f; c.fill = fill; c.border = border
    c.alignment = right
    c.number_format = "0%" if persen else "#,##0"
    c = da.cell(row=row, column=3, value=ket); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    da.row_dimensions[row].height = 18


def header_asumsi(row):
    header_tabel(da, row, ["Item", "Nilai", "Keterangan"])


judul_blok(da, 5, "Penjualan", 3)
header_asumsi(6)
baris_asumsi(7, "Harga Jual per Unit (Rp)", HARGA_JUAL, "Harga jual tiap unit yang terjual.", True)
baris_asumsi(8, "Penjualan Januari (unit)", JUAL["januari"], "Unit yang diperkirakan terjual di Januari.", False)
baris_asumsi(9, "Penjualan Februari (unit)", JUAL["februari"], "Unit yang diperkirakan terjual di Februari.", True)
baris_asumsi(10, "Penjualan Maret (unit)", JUAL["maret"], "Unit yang diperkirakan terjual di Maret.", False)
baris_asumsi(11, "Prakiraan Penjualan April (unit)", PRAKIRAAN_APRIL, "Dipakai untuk persediaan akhir Maret (20%) dan kebutuhan bahan April.", True)
baris_asumsi(12, "Penagihan Tunai (% penjualan bulan ini)", float(TAGIH_TUNAI), "60% penjualan dibayar tunai di bulan penjualan.", False, persen=True)
baris_asumsi(13, "Penagihan Bulan Berikut (%)", float(TAGIH_BERIKUT), "40% penjualan ditagih bulan berikut.", True, persen=True)
baris_asumsi(14, "Piutang Awal (Rp)", PIUTANG_AWAL, "Piutang dari penjualan Desember; ditagih penuh di Januari.", False)
baris_asumsi(15, "Persediaan Akhir Target (% penjualan bulan berikut)", float(PERS_AKHIR_PERSEN), "Persediaan akhir = 20% × penjualan bulan berikut.", True, persen=True)
baris_asumsi(16, "Persediaan Awal Januari (unit)", PERS_AWAL_JAN, "20% × penjualan Januari (konsisten).", False)

judul_blok(da, 18, "Produksi & Bahan", 3)
header_asumsi(19)
baris_asumsi(20, "Bahan per Unit (kg)", BAHAN_PER_UNIT, "Bahan baku yang dipakai tiap unit produk.", True)
baris_asumsi(21, "Harga Bahan per kg (Rp)", HARGA_BAHAN, "Harga beli bahan baku per kg.", False)
baris_asumsi(22, "Persediaan Akhir Bahan Target (% kebutuhan bulan berikut)", float(PERS_BAHAN_PERSEN), "Persediaan akhir bahan = 10% × kebutuhan bulan berikut.", True, persen=True)
baris_asumsi(23, "Persediaan Awal Bahan Januari (kg)", PERS_BAHAN_AWAL_JAN, "10% × kebutuhan Januari (konsisten).", False)
baris_asumsi(24, "Upah per Unit (Rp)", UPAH_PER_UNIT, "Upah tenaga kerja langsung per unit yang diproduksi.", True)
baris_asumsi(25, "Overhead Variabel per Unit (Rp)", OV_VAR_PER_UNIT, "Overhead variabel per unit yang diproduksi.", False)
baris_asumsi(26, "Overhead Tetap per Bulan (Rp)", OV_TETAP_PER_BULAN, "Overhead tetap tiap bulan, berapa pun produksinya.", True)

judul_blok(da, 28, "Pembayaran & Kas", 3)
header_asumsi(29)
baris_asumsi(30, "Pembayaran Pembelian Bulan Ini (%)", float(BAYAR_BULAN_INI), "50% pembelian dibayar di bulan pembelian.", True, persen=True)
baris_asumsi(31, "Pembayaran Pembelian Bulan Berikut (%)", float(BAYAR_BULAN_BERIKUT), "50% pembelian dibayar bulan berikut.", False, persen=True)
baris_asumsi(32, "Utang Usaha Awal (Rp)", UTANG_AWAL, "Utang dari pembelian Desember; dibayar penuh di Januari.", True)
baris_asumsi(33, "Saldo Kas Awal Januari (Rp)", KAS_AWAL_JAN, "Kas di tangan awal Januari.", False)
baris_asumsi(34, "Saldo Kas Minimum (Rp)", KAS_MINIMUM, "Saldo akhir kas tiap bulan harus di atas angka ini.", True)
baris_asumsi(35, "Beban Administrasi per Bulan (Rp)", BEBAN_ADMIN_PER_BULAN, "Beban administrasi tiap bulan, dibayar tunai.", False)
baris_asumsi(36, "Pembelian Peralatan — Januari (Rp)", PERALATAN["januari"], "Tidak ada pembelian peralatan di Januari.", True)
baris_asumsi(37, "Pembelian Peralatan — Februari (Rp)", PERALATAN["februari"], "Pembelian peralatan satu kali di Februari, dibayar tunai.", False)
baris_asumsi(38, "Pembelian Peralatan — Maret (Rp)", PERALATAN["maret"], "Tidak ada pembelian peralatan di Maret.", True)
da.freeze_panes = "A4"

# ---------- Sheet 3: Anggaran Induk ----------
ag = wb.create_sheet("Anggaran Induk")
ag.sheet_properties.pageSetUpPr.fitToPage = True
ag.page_setup.orientation = "landscape"; ag.page_setup.paperSize = ag.PAPERSIZE_A4
ag.page_setup.fitToWidth = 1; ag.page_setup.fitToHeight = 1
ag.print_title_rows = "1:3"
judul_sheet(ag, 5, "Anggaran Induk — Kuartal I (Januari–Maret)",
            "X-12  •  Anggaran Induk Satu Kuartal Penuh  •  Pemberi: Pak Bima",
            "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Kerjakan berurutan dari Blok 1 ke Blok 7 — tiap blok memakai hasil blok sebelumnya.")
ag.column_dimensions["A"].width = 44
for col in "BCDE":
    ag.column_dimensions[col].width = 19

H3 = ["Uraian", "Januari", "Februari", "Maret"]
H4 = ["Uraian", "Januari", "Februari", "Maret", "Total Kuartal"]
Y = None  # sel jawaban kuning kosong

# Blok 1 — Penjualan (baris 5-9)
judul_blok(ag, 5, "Blok 1 — Anggaran Penjualan", 5)
header_tabel(ag, 6, H3)
baris_anggaran(ag, 7, "Unit Terjual (unit)", [JUAL["januari"], JUAL["februari"], JUAL["maret"]], True)
baris_anggaran(ag, 8, "Harga Jual (Rp/unit)", [HARGA_JUAL] * 3, False)
baris_anggaran(ag, 9, "Penjualan (Rp)", [Y, Y, Y], True, tebal=True)

# Blok 2 — Produksi (baris 11-16)
judul_blok(ag, 11, "Blok 2 — Anggaran Produksi", 5)
header_tabel(ag, 12, H3)
baris_anggaran(ag, 13, "Unit Terjual (unit)", [Y, Y, Y], True)
baris_anggaran(ag, 14, "+ Persediaan Akhir (unit)", [Y, Y, Y], False)
baris_anggaran(ag, 15, "− Persediaan Awal (unit)", [PERS_AWAL_JAN, Y, Y], True)
baris_anggaran(ag, 16, "Unit Diproduksi (unit)", [Y, Y, Y], False, tebal=True)

# Blok 3 — Pembelian bahan (baris 18-27)
judul_blok(ag, 18, "Blok 3 — Anggaran Pembelian Bahan", 5)
header_tabel(ag, 19, H3)
baris_anggaran(ag, 20, "Unit Diproduksi (unit)", [Y, Y, Y], True)
baris_anggaran(ag, 21, "Bahan per Unit (kg)", [BAHAN_PER_UNIT] * 3, False)
baris_anggaran(ag, 22, "Kebutuhan Bahan (kg)", [Y, Y, Y], True)
baris_anggaran(ag, 23, "+ Persediaan Akhir Bahan (kg)", [Y, Y, Y], False)
baris_anggaran(ag, 24, "− Persediaan Awal Bahan (kg)", [PERS_BAHAN_AWAL_JAN, Y, Y], True)
baris_anggaran(ag, 25, "Pembelian Bahan (kg)", [Y, Y, Y], False, tebal=True)
baris_anggaran(ag, 26, "Harga Bahan per kg (Rp)", [HARGA_BAHAN] * 3, True)
baris_anggaran(ag, 27, "Biaya Pembelian (Rp)", [Y, Y, Y], False, tebal=True)

# Blok 4 — Tenaga kerja (baris 29-33)
judul_blok(ag, 29, "Blok 4 — Anggaran Tenaga Kerja", 5)
header_tabel(ag, 30, H3)
baris_anggaran(ag, 31, "Unit Diproduksi (unit)", [Y, Y, Y], True)
baris_anggaran(ag, 32, "Upah per Unit (Rp)", [UPAH_PER_UNIT] * 3, False)
baris_anggaran(ag, 33, "Biaya Tenaga Kerja (Rp)", [Y, Y, Y], True, tebal=True)

# Blok 5 — Overhead (baris 35-40)
judul_blok(ag, 35, "Blok 5 — Anggaran Overhead", 5)
header_tabel(ag, 36, H3)
baris_anggaran(ag, 37, "Unit Diproduksi (unit)", [Y, Y, Y], True)
baris_anggaran(ag, 38, "Overhead Variabel (Rp)", [Y, Y, Y], False)
baris_anggaran(ag, 39, "Overhead Tetap (Rp)", [OV_TETAP_PER_BULAN] * 3, True)
baris_anggaran(ag, 40, "Total Overhead (Rp)", [Y, Y, Y], False, tebal=True)

# Blok 6 — Kas (baris 42-53)
judul_blok(ag, 42, "Blok 6 — Anggaran Kas", 5)
header_tabel(ag, 43, H3)
baris_anggaran(ag, 44, "Saldo Awal Kas (Rp)", [KAS_AWAL_JAN, Y, Y], True)
baris_anggaran(ag, 45, "+ Penerimaan Penjualan (Rp)", [Y, Y, Y], False)
baris_anggaran(ag, 46, "− Pembayaran Pembelian (Rp)", [Y, Y, Y], True)
baris_anggaran(ag, 47, "− Biaya Tenaga Kerja (Rp)", [Y, Y, Y], False)
baris_anggaran(ag, 48, "− Total Overhead (Rp)", [Y, Y, Y], True)
baris_anggaran(ag, 49, "− Beban Administrasi (Rp)", [BEBAN_ADMIN_PER_BULAN] * 3, False)
baris_anggaran(ag, 50, "− Pembelian Peralatan (Rp)", [PERALATAN["januari"], PERALATAN["februari"], PERALATAN["maret"]], True)
baris_anggaran(ag, 51, "Saldo Akhir Kas (Rp)", [Y, Y, Y], False, tebal=True)
baris_anggaran(ag, 52, "Saldo Kas Minimum (Rp)", [KAS_MINIMUM] * 3, True)
baris_anggaran(ag, 53, "Surplus/(Defisit) (Rp)", [Y, Y, Y], False, tebal=True)

# Blok 7 — Laba rugi anggaran (baris 55-63)
judul_blok(ag, 55, "Blok 7 — Laporan Laba Rugi Anggaran", 5)
header_tabel(ag, 56, H4)
baris_anggaran(ag, 57, "Penjualan (Rp)", [Y, Y, Y, Y], True)
baris_anggaran(ag, 58, "HPP per Unit (Rp)", [Y, Y, Y, Y], False)
baris_anggaran(ag, 59, "Unit Terjual (unit)", [Y, Y, Y, Y], True)
baris_anggaran(ag, 60, "HPP (Rp)", [Y, Y, Y, Y], False)
baris_anggaran(ag, 61, "Laba Kotor (Rp)", [Y, Y, Y, Y], True)
baris_anggaran(ag, 62, "Beban Administrasi (Rp)", [Y, Y, Y, Y], False)
baris_anggaran(ag, 63, "Laba Bersih Anggaran (Rp)", [Y, Y, Y, Y], True, tebal=True)
ag.freeze_panes = "A4"

# ---------------- meta.json ----------------
meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-12",
    "tingkat": "Ekstra Sulit",
    "skor_minimum": 85,
    "sheets": ["Instruksi", "Asumsi & Data Awal", "Anggaran Induk"],
    "slug": "tantangan-ekstra-sulit-x-12-office-quest",
    "title": "Tantangan Ekstra Sulit X-12 Office Quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-12",
    "type": "spreadsheet",
    "item_eksklusif": "EKS-13 Jas Direktur Hitam Lis Emas",
    "hpp_per_unit": HPP_UNIT,
    "anggaran_harapan": {
        "penjualan": {b: ANGGARAN["penjualan"][b] for b in BULAN},
        "penjualan_total": sum(ANGGARAN["penjualan"][b]["penjualan"] for b in BULAN),
        "produksi": {b: ANGGARAN["produksi"][b] for b in BULAN},
        "total_unit_diproduksi": sum(ANGGARAN["produksi"][b]["unit_diproduksi"] for b in BULAN),
        "pembelian_bahan": {b: ANGGARAN["pembelian_bahan"][b] for b in BULAN},
        "total_biaya_pembelian": sum(ANGGARAN["pembelian_bahan"][b]["biaya_pembelian"] for b in BULAN),
        "tenaga_kerja": {b: ANGGARAN["tenaga_kerja"][b] for b in BULAN},
        "total_biaya_tenaga_kerja": sum(ANGGARAN["tenaga_kerja"][b]["biaya_tenaga_kerja"] for b in BULAN),
        "overhead": {b: ANGGARAN["overhead"][b] for b in BULAN},
        "total_overhead": sum(ANGGARAN["overhead"][b]["total_overhead"] for b in BULAN),
        "kas": {b: ANGGARAN["kas"][b] for b in BULAN},
    },
    "laba_rugi_harapan": LABA_RUGI,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

wb.save(OUT)
print("Saved:", OUT)
print("Penjualan kuartal:", meta["anggaran_harapan"]["penjualan_total"])
print("Total unit diproduksi:", meta["anggaran_harapan"]["total_unit_diproduksi"])
print("Saldo akhir kas Maret:", ANGGARAN["kas"]["maret"]["saldo_akhir"])
print("Laba bersih anggaran:", LABA_RUGI["total"]["laba_bersih"])
print("HPP per unit:", HPP_UNIT)
