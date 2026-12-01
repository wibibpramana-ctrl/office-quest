#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-16 Office Quest (xlsx).

X-16 — Audit Persediaan WIP dan Harga Pokok Manufaktur (Pemberi Miko).
Pola batch M-02–M-04: palet Forest Cream, subjudul "Status: DRAFT", sheet
Instruksi + data + jawaban, sel jawaban kuning kosong, 0 rumus terisi.
Generator sekaligus menulis meta.json dari data yang sama (satu sumber
kebenaran), seperti pola M-09/M-13/U-11/X-05.

KESALAHAN YANG DITANAM (terdokumentasi di sini, JANGAN ditulis gamblang di
sheet Instruksi — pemain yang harus menemukannya dari angka):
Laporan bulan ini SALAH mengklasifikasi dua kelompok job:
- WIP Dilaporkan = WIP Benar + biaya 3 job "Selesai — Belum Terjual"
  + biaya 2 job "Selesai — Terjual" yang tertinggal di WIP.
- HPP Dilaporkan = biaya 3 job "Selesai — Terjual" lainnya saja
  (2 job terjual yang tertinggal di WIP tidak masuk HPP).
Dua job terjual yang tertinggal dipilih secara eksplisit: dua job dengan
total biaya TERBESAR di kelompok Terjual (Job 104 dan Job 102).
Akibatnya Selisih WIP > 0 (WIP dilaporkan terlalu besar) DAN Selisih HPP > 0
(HPP dilaporkan terlalu kecil, jadi laba dilaporkan terlihat LEBIH BAIK dari
kenyataannya — sesuai cerita draf).
"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-16-office-quest.xlsx")
META_OUT = os.path.join(BASE, "meta.json")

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

TARIF_OVERHEAD = 20000  # Rp per jam tenaga kerja
LABA_DILAPORKAN = 500000000

# (job, bahan langsung, TK langsung, jam TK, status)
JOBS = [
    ("Job 101", 8000000, 6000000, 25, "Selesai — Terjual"),
    ("Job 102", 12000000, 9000000, 40, "Selesai — Terjual"),
    ("Job 103", 5000000, 4000000, 20, "Selesai — Terjual"),
    ("Job 104", 15000000, 10000000, 50, "Selesai — Terjual"),
    ("Job 105", 7000000, 5000000, 30, "Selesai — Terjual"),
    ("Job 106", 10000000, 7000000, 35, "Selesai — Belum Terjual"),
    ("Job 107", 6000000, 4500000, 15, "Selesai — Belum Terjual"),
    ("Job 108", 9000000, 6000000, 45, "Selesai — Belum Terjual"),
    ("Job 109", 11000000, 8000000, 40, "Belum Selesai"),
    ("Job 110", 4000000, 3000000, 10, "Belum Selesai"),
    ("Job 111", 13000000, 9000000, 30, "Belum Selesai"),
    ("Job 112", 6500000, 5000000, 25, "Belum Selesai"),
]
# Dua job terjual dengan total biaya terbesar — yang "tertinggal" di WIP.
JOB_TERTINGGAL = ["Job 104", "Job 102"]

# ---------- Hitung jawaban harapan ----------
job_harapan = {}
for job, bahan, tk, jam, status in JOBS:
    overhead = TARIF_OVERHEAD * jam
    total = bahan + tk + overhead
    job_harapan["job_" + job.split()[1]] = {
        "job": job,
        "bahan_langsung": bahan,
        "tenaga_kerja_langsung": tk,
        "jam_tenaga_kerja": jam,
        "status": status,
        "overhead": overhead,
        "total_biaya": total,
    }

def total_kelompok(status):
    return sum(v["total_biaya"] for v in job_harapan.values() if v["status"] == status)

total_terjual = total_kelompok("Selesai — Terjual")
total_belum_terjual = total_kelompok("Selesai — Belum Terjual")
total_wip_benar = total_kelompok("Belum Selesai")
total_semua = total_terjual + total_belum_terjual + total_wip_benar
biaya_tertinggal = sum(job_harapan["job_" + j.split()[1]]["total_biaya"] for j in JOB_TERTINGGAL)
wip_dilaporkan = total_wip_benar + total_belum_terjual + biaya_tertinggal
hpp_dilaporkan = total_terjual - biaya_tertinggal
selisih_wip = wip_dilaporkan - total_wip_benar
selisih_hpp = total_terjual - hpp_dilaporkan
laba_benar = LABA_DILAPORKAN - selisih_hpp
penurunan_laba = LABA_DILAPORKAN - laba_benar

rekap_harapan = {
    "total_terjual": total_terjual,
    "total_belum_terjual": total_belum_terjual,
    "total_wip_benar": total_wip_benar,
    "total_semua_job": total_semua,
    "wip_dilaporkan": wip_dilaporkan,
    "selisih_wip": selisih_wip,
    "hpp_dilaporkan": hpp_dilaporkan,
    "hpp_benar": total_terjual,
    "selisih_hpp": selisih_hpp,
    "laba_dilaporkan": LABA_DILAPORKAN,
    "laba_benar": laba_benar,
    "penurunan_laba": penurunan_laba,
}

# ---------- Asersi rancangan (gagal keras bila angka melanggar syarat) ----------
assert len(JOBS) == 12, "harus 12 job"
assert sum(1 for v in job_harapan.values() if v["status"] == "Selesai — Terjual") == 5
assert sum(1 for v in job_harapan.values() if v["status"] == "Selesai — Belum Terjual") == 3
assert sum(1 for v in job_harapan.values() if v["status"] == "Belum Selesai") == 4
for v in job_harapan.values():
    assert v["bahan_langsung"] % 100000 == 0, f"bahan {v['job']} bukan kelipatan 100rb"
    assert v["tenaga_kerja_langsung"] % 100000 == 0, f"TK {v['job']} bukan kelipatan 100rb"
    assert v["jam_tenaga_kerja"] % 5 == 0, f"jam {v['job']} bukan kelipatan 5"
    assert v["total_biaya"] % 100000 == 0, f"total {v['job']} bukan kelipatan 100rb"
assert TARIF_OVERHEAD % 10000 == 0
# Dua job tertinggal harus benar-benar dua yang terbesar di kelompok Terjual.
terjual_sorted = sorted(
    (v for v in job_harapan.values() if v["status"] == "Selesai — Terjual"),
    key=lambda v: v["total_biaya"], reverse=True)
assert [v["job"] for v in terjual_sorted[:2]] == JOB_TERTINGGAL, "job tertinggal bukan dua terbesar"
assert selisih_wip > 0 and selisih_wip >= 10000000, f"selisih WIP {selisih_wip} terlalu kecil"
assert selisih_hpp > 0 and selisih_hpp >= 10000000, f"selisih HPP {selisih_hpp} terlalu kecil"
assert laba_benar > 0, "laba benar tidak positif"
assert len({total_terjual, total_belum_terjual, total_wip_benar}) == 3, "total kelompok ada yang sama"

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-16 Office Quest"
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
c = ws["A1"]; c.value = "X-16 — Audit Persediaan WIP dan Harga Pokok Manufaktur"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-16"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Miko"),
    ("Jenis", "Studi Kasus — Akuntansi Manufaktur"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 85"),
    ("Perkiraan", "Job yang belum selesai tidak boleh ikut menjadi HPP — kesalahan itulah yang ditanam di kasus ini."),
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
c = ws.cell(row=r, column=1, value="Pabrik tempat Miko bekerja memakai sistem job order: tiap pesanan dicatat di kartu biayanya sendiri. Di akhir bulan ada belasan pesanan yang belum selesai, dan nilai persediaan barang dalam proses (WIP) di laporan diduga terlalu besar — yang membuat laba bulan ini terlihat lebih baik dari kenyataannya. Miko minta kamu mengauditnya: hitung biaya tiap job, pisahkan yang selesai dan yang belum selesai, lalu buktikan berapa WIP dan HPP yang benar.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cAudit WIP\u201d. Hitung Overhead Dibebankan tiap job = Tarif Overhead \u00d7 Jam Tenaga Kerja — contoh Job 101 (baris 6): ='Kartu Biaya Job'!$B$5*D6. Lalu Total Biaya Job = Bahan Langsung + Tenaga Kerja Langsung + Overhead — contoh: =B6+C6+E6.",
    "2.  Pisahkan job menurut Status: \u201cSelesai \u2014 Terjual\u201d, \u201cSelesai \u2014 Belum Terjual\u201d, dan \u201cBelum Selesai\u201d. Periksa status tiap job di kolom G — jangan menebak dari besarnya biaya.",
    "3.  Hitung Total Biaya tiap kelompok dengan SUMIF atas kolom Status — contoh Total Biaya Job Selesai \u2014 Terjual: =SUMIF($G$6:$G$17,\"Selesai \u2014 Terjual\",$F$6:$F$17). Job yang Belum Selesai TIDAK BOLEH ikut menjadi HPP.",
    "4.  WIP Benar = Total Biaya job Belum Selesai. Bandingkan dengan WIP Dilaporkan (sudah terisi), lalu hitung Selisih WIP = WIP Dilaporkan \u2212 WIP Benar — contoh: =E25-E23.",
    "5.  HPP Benar = Total Biaya job Selesai \u2014 Terjual SAJA — contoh: =E21. Job selesai yang belum terjual masih persediaan barang jadi, bukan HPP. Bandingkan dengan HPP Dilaporkan (sudah terisi), lalu hitung Selisih HPP = HPP Benar \u2212 HPP Dilaporkan — contoh: =E28-E27.",
    "6.  Hitung Laba Benar = Laba Dilaporkan \u2212 Selisih HPP — contoh: =E30-E29 — dan Penurunan Laba = Laba Dilaporkan \u2212 Laba Benar — contoh: =E30-E31. Total Biaya Semua Job = SUM Total Biaya Job 12 job — contoh: =SUM(F6:F17). Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 85 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 42; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning — overhead dan total biaya tiap job, total tiap kelompok status, selisih WIP dan selisih HPP terhadap angka yang dilaporkan, serta laba benar dan penurunan laba. Satu sel salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Kartu Biaya Job ----------
ds = wb.create_sheet("Kartu Biaya Job")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:3"
widths = [14, 22, 26, 22, 28]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "Kartu Biaya Job — 12 Job (Job Order)"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "X-16  •  Audit Persediaan WIP dan Harga Pokok Manufaktur  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Semua angka di bawah ini sudah terisi — ini kartu biaya tiap job dan angka yang dilaporkan. Jangan mengubahnya; pakai untuk mengisi sheet \u201cAudit WIP\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

ds.merge_cells("A4:E4")
c = ds["A4"]; c.value = "Tarif Overhead"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
a = ds.cell(row=5, column=1, value="Tarif Overhead (Rp per jam tenaga kerja)"); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
b = ds.cell(row=5, column=2, value=TARIF_OVERHEAD); b.font = body_font; b.number_format = "#,##0"; b.border = border; b.alignment = Alignment(vertical="center")
ds.merge_cells("C5:E5")
cc = ds.cell(row=5, column=3, value="Dibebankan ke tiap job: Tarif \u00d7 Jam Tenaga Kerja."); cc.font = small_font; cc.alignment = Alignment(vertical="center")

ds.merge_cells("A7:E7")
c = ds["A7"]; c.value = "Kartu Biaya — 12 Job"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
headers = ["Job", "Bahan Langsung (Rp)", "Tenaga Kerja Langsung (Rp)", "Jam Tenaga Kerja (jam)", "Status"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=8, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[8].height = 22

for idx, (job, bahan, tk, jam, status) in enumerate(JOBS, 1):
    rr = 8 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    vals = [job, bahan, tk, jam, status]
    for col, v in enumerate(vals, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center")
        if col in (2, 3):
            c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

ds.merge_cells("A22:E22")
c = ds["A22"]; c.value = "Angka yang Dilaporkan (Laporan Bulan Ini)"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
for i, h in enumerate(["Uraian", "Nilai (Rp)", "Keterangan"], 1):
    c = ds.cell(row=23, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.merge_cells("C23:E23")
laporan = [
    ("WIP Dilaporkan (Rp)", wip_dilaporkan, "Menurut laporan bulan ini — diduga terlalu besar."),
    ("HPP Dilaporkan (Rp)", hpp_dilaporkan, "Menurut laporan bulan ini — diduga terlalu kecil."),
    ("Laba Dilaporkan (Rp)", LABA_DILAPORKAN, "Menurut laporan bulan ini."),
]
for idx, (uraian, nilai, ket) in enumerate(laporan, 1):
    rr = 23 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    a = ds.cell(row=rr, column=1, value=uraian); a.font = body_font; a.fill = fill; a.border = border
    b = ds.cell(row=rr, column=2, value=nilai); b.font = body_font; b.fill = fill; b.border = border; b.number_format = "#,##0"
    ds.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=5)
    cc = ds.cell(row=rr, column=3, value=ket); cc.font = small_font; cc.fill = fill; cc.border = border

ds.freeze_panes = "A9"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Audit WIP ----------
au = wb.create_sheet("Audit WIP")
au.sheet_properties.pageSetUpPr.fitToPage = True
au.page_setup.orientation = "landscape"; au.page_setup.paperSize = au.PAPERSIZE_A4
au.page_setup.fitToWidth = 1; au.page_setup.fitToHeight = 1
au.print_title_rows = "1:3"
widths = [14, 20, 24, 18, 22, 22, 26]
for i, w in enumerate(widths, 1):
    au.column_dimensions[get_column_letter(i)].width = w

au.merge_cells("A1:G1")
c = au["A1"]; c.value = "Audit WIP — Biaya per Job dan Rekap"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
au.row_dimensions[1].height = 30
au.merge_cells("A2:G2")
c = au["A2"]; c.value = "X-16  •  Audit Persediaan WIP dan Harga Pokok Manufaktur  •  Pemberi: Miko"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
au.row_dimensions[2].height = 18
au.merge_cells("A3:G3")
c = au["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Job yang Belum Selesai tidak boleh ikut menjadi HPP."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
au.row_dimensions[3].height = 16

au.merge_cells("A4:G4")
c = au["A4"]; c.value = "Blok 1 — Biaya per Job"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
headers = ["Job", "Bahan Langsung (Rp)", "Tenaga Kerja Langsung (Rp)", "Jam Tenaga Kerja (jam)", "Overhead Dibebankan (Rp)", "Total Biaya Job (Rp)", "Status"]
for i, h in enumerate(headers, 1):
    c = au.cell(row=5, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
au.row_dimensions[5].height = 30

yellow_fill = PatternFill("solid", fgColor=YELLOW)
for idx, (job, bahan, tk, jam, status) in enumerate(JOBS, 1):
    rr = 5 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in [(1, job), (2, bahan), (3, tk), (4, jam), (7, status)]:
        c = au.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center")
        if col in (2, 3):
            c.number_format = "#,##0"
    for col in (5, 6):
        c = au.cell(row=rr, column=col, value=None); c.font = body_font; c.fill = yellow_fill; c.border = border
        c.number_format = "#,##0"
    au.row_dimensions[rr].height = 16

au.merge_cells("A19:G19")
c = au["A19"]; c.value = "Blok 2 — Rekap"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
au.merge_cells("A20:D20")
c = au.cell(row=20, column=1, value="Uraian"); c.font = head_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
for col in (2, 3, 4):
    c = au.cell(row=20, column=col); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
c = au.cell(row=20, column=5, value="Nilai (Rp)"); c.font = head_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
au.merge_cells("F20:G20")
c = au.cell(row=20, column=6, value="Keterangan"); c.font = head_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
c = au.cell(row=20, column=7); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
au.row_dimensions[20].height = 22

# (uraian, nilai terisi atau None, keterangan)
rekap = [
    ("Total Biaya Job Selesai — Terjual (Rp)", None, "SUMIF Status \u201cSelesai \u2014 Terjual\u201d."),
    ("Total Biaya Job Selesai — Belum Terjual (Rp)", None, "SUMIF Status \u201cSelesai \u2014 Belum Terjual\u201d."),
    ("Total Biaya WIP — Belum Selesai (Rp) [WIP Benar]", None, "SUMIF Status \u201cBelum Selesai\u201d — ini WIP yang benar."),
    ("Total Biaya Semua Job (Rp)", None, "SUM Total Biaya Job 12 job."),
    ("WIP Dilaporkan (Rp)", wip_dilaporkan, "Menurut laporan bulan ini."),
    ("Selisih WIP (Rp) — HARUS > 0", None, "WIP Dilaporkan \u2212 WIP Benar."),
    ("HPP Dilaporkan (Rp)", hpp_dilaporkan, "Menurut laporan bulan ini."),
    ("HPP Benar (Rp)", None, "Total Biaya Job Selesai \u2014 Terjual saja."),
    ("Selisih HPP (Rp) — HARUS > 0", None, "HPP Benar \u2212 HPP Dilaporkan."),
    ("Laba Dilaporkan (Rp)", LABA_DILAPORKAN, "Menurut laporan bulan ini."),
    ("Laba Benar (Rp)", None, "Laba Dilaporkan \u2212 Selisih HPP."),
    ("Penurunan Laba (Rp)", None, "Laba Dilaporkan \u2212 Laba Benar."),
]
for idx, (uraian, nilai, ket) in enumerate(rekap, 1):
    rr = 20 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    au.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    a = au.cell(row=rr, column=1, value=uraian); a.font = body_font; a.fill = fill; a.border = border
    a.alignment = Alignment(vertical="center")
    for col in (2, 3, 4):
        c = au.cell(row=rr, column=col); c.fill = fill; c.border = border
    b = au.cell(row=rr, column=5, value=nilai); b.font = body_font; b.border = border; b.number_format = "#,##0"
    b.fill = yellow_fill if nilai is None else fill
    au.merge_cells(start_row=rr, start_column=6, end_row=rr, end_column=7)
    cc = au.cell(row=rr, column=6, value=ket); cc.font = small_font; cc.fill = fill; cc.border = border
    cc.alignment = Alignment(vertical="center")
    c = au.cell(row=rr, column=7); c.fill = fill; c.border = border
    au.row_dimensions[rr].height = 16

au.freeze_panes = "A6"
au.sheet_properties.pageSetUpPr.fitToPage = True

wb.save(OUT)
print("Saved:", OUT)

meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "job_harapan": job_harapan,
    "job_tertinggal": JOB_TERTINGGAL,
    "kode_tantangan": "X-16",
    "rekap_harapan": rekap_harapan,
    "sheets": ["Instruksi", "Kartu Biaya Job", "Audit WIP"],
    "skor_minimum": 85,
    "slug": "tantangan-ekstra-sulit-x-16-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-16",
    "tarif_overhead": TARIF_OVERHEAD,
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-16 Office Quest",
    "type": "spreadsheet",
}
with open(META_OUT, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print("Saved:", META_OUT)
print("WIP benar/dilaporkan:", total_wip_benar, "/", wip_dilaporkan, "selisih:", selisih_wip)
print("HPP benar/dilaporkan:", total_terjual, "/", hpp_dilaporkan, "selisih:", selisih_hpp)
print("Laba benar/dilaporkan:", laba_benar, "/", LABA_DILAPORKAN, "penurunan:", penurunan_laba)
