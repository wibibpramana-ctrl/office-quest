#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-04 Office Quest (xlsx).

Desain angka (dipilih lewat solver Fraction, ~/workspace/oq-test/desain-x04-v6.py):
- Investasi awal Rp3.312.000.000; Pinjaman bank Rp1.500.000.000 (modal sendiri
  Rp1.812.000.000); bunga 12%/tahun; tenor 5 tahun; cicilan pokok Rp300.000.000/tahun.
- Diskonto NPV 10%/tahun; HPP 40% x Penjualan; Sewa Rp600.000.000/tahun;
  Gaji Rp360.000.000/tahun.
- Pesimis: Penjualan Tahun 1 Rp2.000.000.000, tumbuh 0%.
- Normal:  Penjualan Tahun 1 Rp2.560.000.000, tumbuh 25%.
- Optimis: Penjualan Tahun 1 Rp2.640.000.000, tumbuh 50%.
- Semua arus kas kelipatan Rp1.000.000. NPV Normal > 0, Pesimis < 0, Optimis > 0.
- Payback Normal TEPAT akhir tahun ke-4 (kumulatif = investasi), Optimis TEPAT akhir
  tahun ke-3, Pesimis tidak kembali dalam 5 tahun. Investasi awal TIDAK bulat
  (Rp3.312.000.000) karena nilainya ditentukan oleh kebetulan kumulatif yang tepat
  itu; investasi bulat (mis. Rp3.000.000.000) membuat payback jadi pecahan tahun.
- Pertumbuhan 5%/10%/15% (contoh di brief) TIDAK BISA dipakai: 1,05^4 dan 1,10^4
  memecah kelipatan Rp1.000.000 pada Penjualan tahun ke-3 s.d. ke-5.
"""
import json
import os
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-04-office-quest.xlsx")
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
pct_fmt = "0%"

# ---------------- Desain (satu sumber kebenaran) ----------------
INVESTASI = 3_312_000_000
PINJAMAN = 1_500_000_000
MODAL_SENDIRI = INVESTASI - PINJAMAN
BUNGA_PCT = Fraction(12, 100)
TENOR = 5
CICILAN_POKOK = PINJAMAN // TENOR
DISKONTO = Fraction(10, 100)
HPP_PCT = Fraction(40, 100)
SEWA = 600_000_000
GAJI = 360_000_000
SKENARIO = {
    "pesimis": {"label": "Pesimis", "penjualan_tahun_1": 2_000_000_000, "pertumbuhan_persen": 0},
    "normal": {"label": "Normal", "penjualan_tahun_1": 2_560_000_000, "pertumbuhan_persen": 25},
    "optimis": {"label": "Optimis", "penjualan_tahun_1": 2_640_000_000, "pertumbuhan_persen": 50},
}
URUTAN = ["pesimis", "normal", "optimis"]


def hitung_skenario(p1, g_persen):
    """Hitung 5 tahun arus kas; semua nilai int (Rp)."""
    g = Fraction(g_persen, 100)
    out = []
    pen = Fraction(p1)
    saldo = PINJAMAN
    for t in range(1, 6):
        hpp = pen * HPP_PCT
        ako = pen - hpp - SEWA - GAJI
        bunga = Fraction(saldo) * BUNGA_PCT
        total_cicilan = bunga + CICILAN_POKOK
        arus = ako - total_cicilan
        out.append({
            "tahun": t,
            "penjualan": int(pen),
            "hpp": int(hpp),
            "arus_kas_operasi": int(ako),
            "bunga": int(bunga),
            "cicilan_pokok": CICILAN_POKOK,
            "total_cicilan": int(total_cicilan),
            "arus_setelah_cicilan": int(arus),
        })
        saldo -= CICILAN_POKOK
        pen = pen * (Fraction(1) + g)
    return out


def npv_exact(arus_list):
    s = Fraction(0)
    for t, a in enumerate(arus_list, 1):
        s += Fraction(a) / (Fraction(1) + DISKONTO) ** t
    return s - INVESTASI


def payback(arus_list):
    cum = 0
    for t, a in enumerate(arus_list, 1):
        cum += a
        if cum >= INVESTASI:
            return t
    return "Tidak kembali dalam 5 tahun"


HARAPAN = {}
for key in URUTAN:
    s = SKENARIO[key]
    rows = hitung_skenario(s["penjualan_tahun_1"], s["pertumbuhan_persen"])
    arus = [r["arus_setelah_cicilan"] for r in rows]
    HARAPAN[key] = {
        "penjualan_tahun_1": s["penjualan_tahun_1"],
        "pertumbuhan_persen": s["pertumbuhan_persen"],
        "tahun": rows,
        "total_arus_setelah_cicilan": sum(arus),
        "npv": int(round(npv_exact(arus))),
        "payback": payback(arus),
    }

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-04 Office Quest"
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
c = ws["A1"]; c.value = "X-04 — Kelayakan Investasi: Buka Sepuluh Outlet Sekaligus?"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-04"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Studi Kasus — Penilaian Investasi"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 80, termasuk keputusan yang sesuai dengan NPV hasil hitungan sendiri"),
    ("Perkiraan", "Rumus NPV boleh memakai fungsi NPV Excel; yang diuji pembangunan modelnya."),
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
c = ws.cell(row=r, column=1, value="Pemilik franchise minuman ditawari membuka 10 outlet sekaligus dengan pinjaman bank 5 tahun. Ia harus memutuskan dari angka, bukan dari semangat: apakah arus kas outlet-outlet itu cukup untuk membayar cicilan dan tetap untung?")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cAsumsi & Proyeksi\u201d. Asumsi sudah terisi: investasi awal Rp3.312.000.000 untuk 10 outlet, pinjaman bank Rp1.500.000.000 (bunga 12% per tahun, tenor 5 tahun), sewa Rp600.000.000 per tahun, gaji Rp360.000.000 per tahun, dan HPP 40% dari penjualan. Isi Penjualan tiap tahun per skenario (sel kuning kolom C): Tahun 1 dari asumsi, tahun berikutnya = tahun sebelumnya \u00d7 (1 + pertumbuhan skenario itu). Contoh Normal Tahun 2 (baris 33): =C32*(1+25%). Untuk Pesimis pertumbuhannya 0%, jadi Penjualan Tahun 2 sama dengan Tahun 1.",
    "2.  Isi HPP (kolom D) = 40% \u00d7 Penjualan \u2014 contoh: =C32*40%. Lalu isi Arus Kas Operasi (kolom G) = Penjualan \u2212 HPP \u2212 Sewa \u2212 Gaji \u2014 contoh: =C32-D32-E32-F32.",
    "3.  Isi Bunga Pinjaman (kolom H) = 12% \u00d7 saldo pinjaman AWAL tahun itu. PERHATIAN: bunga MENURUN tiap tahun karena saldo pinjaman berkurang sesudah cicilan pokok \u2014 jangan memakai bunga flat. Contoh Normal Tahun 1 (baris 32): =12%*($D$8-$D$12*(B32-1)) \u2014 $D$8 adalah Pinjaman bank dan $D$12 adalah Cicilan Pokok per tahun di tabel Asumsi. Isi Cicilan Pokok (kolom I) = Pinjaman \u00f7 5 tiap tahun \u2014 contoh: =$D$12. Lalu isi Total Cicilan (kolom J) = Bunga + Cicilan Pokok \u2014 contoh: =H32+I32.",
    "4.  Isi Arus Kas Setelah Cicilan (kolom K) = Arus Kas Operasi \u2212 Total Cicilan \u2014 contoh: =G32-J32.",
    "5.  Buka sheet \u201cPenilaian\u201d. Isi Total Arus Kas Setelah Cicilan 5 Tahun (kolom C) dengan SUM dari blok proyeksi \u2014 contoh Normal: =SUM('Asumsi & Proyeksi'!K32:K36). Isi NPV (kolom D) dengan =NPV(10%, arus Tahun 1\u20135) \u2212 Investasi Awal \u2014 contoh Normal: =NPV(10%,'Asumsi & Proyeksi'!K32:K36)-B6. Isi Payback Period (kolom E) dari arus kas kumulatif setelah cicilan: tahun ke berapa kumulatifnya menutup Investasi Awal \u2014 bila tidak kembali dalam 5 tahun, tulis \u201cTidak kembali dalam 5 tahun\u201d. Isi Status (kolom F) dengan IF \u2014 contoh: =IF(D6>0,\"Layak\",\"Tidak layak\").",
    "6.  Tulis Keputusan di bawah tabel Penilaian dari skenario NORMAL: NPV Normal > 0 berarti \u201cAmbil\u201d, NPV Normal \u2264 0 berarti \u201cTolak\u201d. Lalu tulis Alasan dengan menyebut NPV Normal dan payback-nya, serta NPV Pesimis dan Optimis sebagai pembanding.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    # ~132 karakter per baris pada lebar 6x22; tinggi 14 per baris.
    lines = max(1, -(-len(s) // 125))
    ws.row_dimensions[r].height = 15 * lines + 4
    r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah seluruh sel kuning \u2014 Penjualan, HPP, Arus Kas Operasi, Bunga Pinjaman, Cicilan Pokok, Total Cicilan, dan Arus Kas Setelah Cicilan per tahun per skenario; Total Arus Kas Setelah Cicilan, NPV, Payback Period, dan Status di sheet Penilaian; serta Keputusan dan Alasan. Keputusan harus sesuai dengan NPV Normal hasil hitungan sendiri (NPV Normal > 0 berarti \u201cAmbil\u201d). Bunga pinjaman harus menurun tiap tahun \u2014 bunga flat mengurangi skor. Satu sel salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Asumsi & Proyeksi ----------
ds = wb.create_sheet("Asumsi & Proyeksi")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:3"
widths = [14, 9, 17, 17, 17, 17, 19, 17, 17, 17, 19]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:K1")
c = ds["A1"]; c.value = "Asumsi & Proyeksi — Buka Sepuluh Outlet Sekaligus"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:K2")
c = ds["A2"]; c.value = "X-04  •  Kelayakan Investasi: Buka Sepuluh Outlet Sekaligus?  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:K3")
c = ds["A3"]; c.value = "Asumsi di bawah ini sudah terisi. Isi sel kuning pada blok proyeksi dengan rumus (lihat contoh di sheet Instruksi). Jangan mengetik angka manual."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

# --- Tabel Asumsi (baris 4-22): label digabung A:C, nilai di D, keterangan digabung E:K ---
ds.merge_cells("A4:K4")
c = ds["A4"]; c.value = "Asumsi"; c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center
ds.row_dimensions[4].height = 22
ds.merge_cells("A5:C5")
c = ds["A5"]; c.value = "Asumsi"; c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
c = ds["D5"]; c.value = "Nilai"; c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.merge_cells("E5:K5")
c = ds["E5"]; c.value = "Keterangan"; c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[5].height = 22

asumsi = [
    ("Jumlah outlet", 10, "0", "outlet, dibuka sekaligus"),
    ("Investasi awal (total)", INVESTASI, money_fmt, "untuk 10 outlet; dibayar di Tahun 0"),
    ("Pinjaman bank", PINJAMAN, money_fmt, "tenor 5 tahun, bunga 12% per tahun"),
    ("Modal sendiri", MODAL_SENDIRI, money_fmt, "Investasi awal \u2212 Pinjaman bank"),
    ("Suku bunga pinjaman", 0.12, pct_fmt, "per tahun, atas saldo pinjaman awal tahun"),
    ("Tenor pinjaman", 5, "0", "tahun; cicilan pokok sama tiap tahun"),
    ("Cicilan pokok per tahun", CICILAN_POKOK, money_fmt, "Pinjaman \u00f7 5"),
    ("Tingkat diskonto NPV", 0.10, pct_fmt, "per tahun"),
    ("HPP", 0.40, pct_fmt, "dari Penjualan, sama semua skenario"),
    ("Sewa per tahun", SEWA, money_fmt, "tetap, sama semua skenario"),
    ("Gaji per tahun", GAJI, money_fmt, "tetap, sama semua skenario"),
    ("Penjualan Tahun 1 \u2014 Pesimis", 2_000_000_000, money_fmt, "untuk 10 outlet"),
    ("Penjualan Tahun 1 \u2014 Normal", 2_560_000_000, money_fmt, "untuk 10 outlet"),
    ("Penjualan Tahun 1 \u2014 Optimis", 2_640_000_000, money_fmt, "untuk 10 outlet"),
    ("Pertumbuhan penjualan \u2014 Pesimis", 0.0, pct_fmt, "per tahun"),
    ("Pertumbuhan penjualan \u2014 Normal", 0.25, pct_fmt, "per tahun"),
    ("Pertumbuhan penjualan \u2014 Optimis", 0.50, pct_fmt, "per tahun"),
]
for idx, (label, nilai, fmt, ket) in enumerate(asumsi):
    rr = 6 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    a = ds.cell(row=rr, column=1, value=label); a.font = body_font; a.fill = fill; a.border = border
    a.alignment = Alignment(vertical="center")
    b = ds.cell(row=rr, column=4, value=nilai); b.font = body_font; b.fill = fill; b.border = border
    b.alignment = Alignment(horizontal="right", vertical="center"); b.number_format = fmt
    ds.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=11)
    d = ds.cell(row=rr, column=5, value=ket); d.font = body_font; d.fill = fill; d.border = border
    d.alignment = Alignment(vertical="center")
    ds.row_dimensions[rr].height = 16

# --- Blok proyeksi (baris 23-42) ---
ds.merge_cells("A23:K23")
c = ds["A23"]; c.value = "Proyeksi Arus Kas per Skenario"; c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center
ds.row_dimensions[23].height = 22
headers = ["Skenario", "Tahun", "Penjualan (Rp)", "HPP (Rp)", "Sewa (Rp)", "Gaji (Rp)",
           "Arus Kas Operasi (Rp)", "Bunga Pinjaman (Rp)", "Cicilan Pokok (Rp)",
           "Total Cicilan (Rp)", "Arus Kas Setelah Cicilan (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=24, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[24].height = 32

# Kolom jawaban kuning: C, D, G, H, I, J, K. Kolom terisi: A, B, E, F.
YELLOW_COLS = {3, 4, 7, 8, 9, 10, 11}
row = 25
blok_baris = {}
for key in URUTAN:
    s = SKENARIO[key]
    ds.merge_cells(start_row=row, start_column=1, end_row=row, end_column=11)
    rp = f"{s['penjualan_tahun_1']:,}".replace(",", ".")
    c = ds.cell(row=row, column=1,
               value=f"Skenario {s['label']} \u2014 Penjualan Tahun 1 Rp{rp}, "
                     f"tumbuh {s['pertumbuhan_persen']}% per tahun")
    c.font = Font(name="Calibri", size=11, bold=True, color=GREEN_DARK)
    c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center")
    ds.row_dimensions[row].height = 20
    row += 1
    first = row
    for t in range(1, 6):
        fill = PatternFill("solid", fgColor=CREAM) if t % 2 == 1 else PatternFill("solid", fgColor=WHITE)
        yfill = PatternFill("solid", fgColor=YELLOW)
        a = ds.cell(row=row, column=1, value=s["label"]); a.font = body_font; a.fill = fill; a.border = border
        a.alignment = Alignment(vertical="center")
        b = ds.cell(row=row, column=2, value=t); b.font = body_font; b.fill = fill; b.border = border
        b.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(3, 12):
            c = ds.cell(row=row, column=col, value=None)
            c.border = border
            c.number_format = money_fmt
            if col in YELLOW_COLS:
                c.fill = yfill
            else:
                c.fill = fill
                c.font = body_font
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.value = SEWA if col == 5 else GAJI
        ds.row_dimensions[row].height = 16
        row += 1
    blok_baris[key] = (first, row - 1)

ds.freeze_panes = "A25"
ds.auto_filter.ref = f"A24:K{row - 1}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Penilaian ----------
pn = wb.create_sheet("Penilaian")
pn.sheet_properties.pageSetUpPr.fitToPage = True
pn.page_setup.orientation = "landscape"; pn.page_setup.paperSize = pn.PAPERSIZE_A4
pn.page_setup.fitToWidth = 1; pn.page_setup.fitToHeight = 1
pn.print_title_rows = "1:3"
for col, w in zip("ABCDEF", [14, 20, 24, 20, 22, 16]):
    pn.column_dimensions[col].width = w

pn.merge_cells("A1:F1")
c = pn["A1"]; c.value = "Penilaian — NPV dan Payback Period"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
pn.row_dimensions[1].height = 30
pn.merge_cells("A2:F2")
c = pn["A2"]; c.value = "X-04  •  Kelayakan Investasi: Buka Sepuluh Outlet Sekaligus?  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
pn.row_dimensions[2].height = 18
pn.merge_cells("A3:F3")
c = pn["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Total Arus Kas Setelah Cicilan dijumlahkan dari blok proyeksi di sheet \u201cAsumsi & Proyeksi\u201d. NPV memakai fungsi NPV Excel. Payback ditulis sebagai angka tahun, atau \u201cTidak kembali dalam 5 tahun\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
pn.row_dimensions[3].height = 28

pen_headers = ["Skenario", "Investasi Awal (Rp)", "Total Arus Kas Setelah Cicilan 5 Tahun (Rp)",
               "NPV (Rp)", "Payback Period", "Status"]
for i, h in enumerate(pen_headers, 1):
    c = pn.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
pn.row_dimensions[4].height = 32

for idx, key in enumerate(URUTAN):
    rr = 5 + idx
    s = SKENARIO[key]
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    yfill = PatternFill("solid", fgColor=YELLOW)
    a = pn.cell(row=rr, column=1, value=s["label"]); a.font = body_font; a.fill = fill; a.border = border
    a.alignment = Alignment(vertical="center")
    b = pn.cell(row=rr, column=2, value=INVESTASI); b.font = body_font; b.fill = fill; b.border = border
    b.alignment = Alignment(horizontal="right", vertical="center"); b.number_format = money_fmt
    for col in (3, 4):
        c = pn.cell(row=rr, column=col, value=None); c.fill = yfill; c.border = border
        c.number_format = money_fmt
    for col in (5, 6):
        c = pn.cell(row=rr, column=col, value=None); c.fill = yfill; c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")
    pn.row_dimensions[rr].height = 16

# --- Blok Keputusan (baris 9-11) ---
pn.merge_cells("A9:F9")
c = pn["A9"]; c.value = "Keputusan"; c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center
pn.row_dimensions[9].height = 22
pn.merge_cells("A10:B10")
a = pn.cell(row=10, column=1, value="Keputusan"); a.font = label_font
a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center"); a.border = border
pn.merge_cells("C10:F10")
c = pn.cell(row=10, column=3, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.font = Font(name="Calibri", size=12, bold=True, color=BLACK)
c.alignment = Alignment(horizontal="center", vertical="center")
pn.row_dimensions[10].height = 20
pn.merge_cells("A11:B11")
a = pn.cell(row=11, column=1, value="Alasan"); a.font = label_font
a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="top"); a.border = border
pn.merge_cells("C11:F11")
c = pn.cell(row=11, column=3, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.font = body_font; c.alignment = wrap
pn.row_dimensions[11].height = 64

pn.freeze_panes = "A5"
pn.sheet_properties.pageSetUpPr.fitToPage = True

wb.save(OUT)
print("Saved:", OUT)
print("Blok proyeksi (baris):", blok_baris)
for key in URUTAN:
    h = HARAPAN[key]
    print(f"{key}: total_arus={h['total_arus_setelah_cicilan']:,} npv={h['npv']:,} payback={h['payback']}")

# ---------------- meta.json ----------------
def fmt_rp(n):
    # Selalu bentuk positif "RpX.XXX.XXX"; tanda +/- disampaikan kata "positif"/"negatif".
    return "Rp" + f"{abs(n):,}".replace(",", ".")

npv_n = HARAPAN["normal"]["npv"]
npv_p = HARAPAN["pesimis"]["npv"]
npv_o = HARAPAN["optimis"]["npv"]
alasan = (
    f"Ambil, karena NPV Normal positif {fmt_rp(npv_n)} dan investasi kembali pada tahun "
    f"ke-{HARAPAN['normal']['payback']}; sebagai pembanding, NPV Pesimis negatif "
    f"{fmt_rp(npv_p)} (tidak kembali dalam 5 tahun), sedangkan NPV Optimis positif "
    f"{fmt_rp(npv_o)} dengan payback tahun ke-{HARAPAN['optimis']['payback']}. "
    "Keputusan mengikuti skenario Normal."
)
meta = {
    "alasan_harapan": alasan,
    "format": "xlsx",
    "hadiah_koin": 15000,
    "keputusan": "Ambil",
    "kode_tantangan": "X-04",
    "penilaian_harapan": {
        key: {
            "npv": HARAPAN[key]["npv"],
            "payback": HARAPAN[key]["payback"],
            "total_arus_setelah_cicilan": HARAPAN[key]["total_arus_setelah_cicilan"],
        }
        for key in URUTAN
    },
    "sheets": ["Instruksi", "Asumsi & Proyeksi", "Penilaian"],
    "skenario_harapan": {
        key: {
            "penjualan_tahun_1": HARAPAN[key]["penjualan_tahun_1"],
            "pertumbuhan_persen": HARAPAN[key]["pertumbuhan_persen"],
            "tahun": HARAPAN[key]["tahun"],
        }
        for key in URUTAN
    },
    "skor_minimum": 80,
    "slug": "tantangan-ekstra-sulit-x-04-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-04",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-04 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print("Saved:", META)
