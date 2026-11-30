#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-02 Office Quest (xlsx).

Empat sheet: "Instruksi", "Gaji Pokok" (40 karyawan), "Jam Lembur"
(39 baris: 37 dari 40 karyawan + 2 nama ekstra, urutan diacak), dan
"Rekap Gaji" (40 baris, 6 kolom jawaban kuning + tabel acuan tarif di
kolom J:K + blok Catatan 2 nama ekstra + Total Gaji Se-Kantor).
Generator juga menulis meta.json dari data yang sama (satu sumber kebenaran).

Aturan desain:
- Tarif lembur: Staff 25.000, Senior 40.000, Supervisor 60.000,
  Manager 80.000 per jam.
- Jam lembur karyawan yang tercatat selalu 1-20 jam (tidak ada 0),
  jadi 0 di kolom Jam Lembur Rekap berarti nama tidak ditemukan.
- Tepat 3 karyawan tidak ada di Jam Lembur; tepat 2 nama di Jam
  Lembur tidak ada di Gaji Pokok. Semua Gaji Total berbeda.
"""
import json
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-02-office-quest.xlsx")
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

TARIF = {"Staff": 25000, "Senior": 40000, "Supervisor": 60000, "Manager": 80000}
RENTANG_GAJI = {
    "Staff": (4000000, 6000000),
    "Senior": (7000000, 9000000),
    "Supervisor": (10000000, 13000000),
    "Manager": (15000000, 20000000),
}

# ---------- 40 karyawan, dikelompokkan per jabatan ----------
karyawan = [
    ("Agus Setiawan", "Staff"), ("Ratna Dewi", "Staff"),
    ("Budi Santoso", "Staff"), ("Maya Kusuma", "Staff"),
    ("Rizal Ramadhan", "Staff"), ("Sinta Maharani", "Staff"),
    ("Dedi Kurniawan", "Staff"), ("Fitri Handayani", "Staff"),
    ("Andi Wijaya", "Staff"), ("Dewi Anggraini", "Staff"),
    ("Joko Susilo", "Staff"), ("Lina Marlina", "Staff"),
    ("Bambang Sutrisno", "Senior"), ("Citra Lestari", "Senior"),
    ("Eko Prasetyo", "Senior"), ("Fajar Nugroho", "Senior"),
    ("Hana Wijayanti", "Senior"), ("Indra Lesmana", "Senior"),
    ("Kartika Sari", "Senior"), ("Lukman Hakim", "Senior"),
    ("Nadia Putri", "Senior"), ("Putri Ayu Lestari", "Senior"),
    ("Rina Wijaya", "Senior"), ("Slamet Riyadi", "Senior"),
    ("Chandra Gunawan", "Supervisor"), ("Dian Puspita", "Supervisor"),
    ("Endang Sulistiani", "Supervisor"), ("Gita Permata", "Supervisor"),
    ("Hendra Saputra", "Supervisor"), ("Muhammad Rizky", "Supervisor"),
    ("Anisa Rahmawati", "Supervisor"), ("Yoga Pratama", "Supervisor"),
    ("Sari Handayani", "Manager"), ("Anton Wijaya", "Manager"),
    ("Dewi Lestari", "Manager"), ("Rudi Hartono", "Manager"),
    ("Sinta Wijaya", "Manager"), ("Agus Prasetyo", "Manager"),
    ("Lina Sari", "Manager"), ("Bambang Wijaya", "Manager"),
]
assert len(karyawan) == 40 and len({n for n, _ in karyawan}) == 40
from collections import Counter
hitung_jabatan = Counter(j for _, j in karyawan)
assert all(hitung_jabatan[j] >= 5 for j in TARIF), hitung_jabatan

# Tepat 3 karyawan tidak ada di Jam Lembur (tersebar 3 jabatan berbeda),
# tepat 2 nama di Jam Lembur tidak ada di Gaji Pokok.
TIDAK_DITEMUKAN = ["Maya Kusuma", "Kartika Sari", "Hendra Saputra"]
NAMA_EKSTRA = ["Tono Saputra", "Wulan Sari"]
assert all(n in {x for x, _ in karyawan} for n in TIDAK_DITEMUKAN)
assert not (set(NAMA_EKSTRA) & {x for x, _ in karyawan})


def bangun(seed):
    rng = random.Random(seed)
    gaji_pokok = {}
    for nama, jabatan in karyawan:
        lo, hi = RENTANG_GAJI[jabatan]
        gaji_pokok[nama] = rng.randrange(lo // 100000, hi // 100000 + 1) * 100000
    jam = {}
    for nama, _ in karyawan:
        if nama in TIDAK_DITEMUKAN:
            continue
        jam[nama] = rng.randint(1, 20)
    # Urutan Jam Lembur diacak + 2 nama ekstra disisip acak.
    baris_lembur = [(nama, jam[nama]) for nama, _ in karyawan if nama in jam]
    baris_lembur += [(nama, rng.randint(1, 20)) for nama in NAMA_EKSTRA]
    rng.shuffle(baris_lembur)
    gaji_harapan = []
    for nama, jabatan in karyawan:
        j = jam.get(nama, 0)
        tarif = TARIF[jabatan]
        upah = j * tarif
        total = gaji_pokok[nama] + upah
        status = "Lengkap" if nama in jam else "Data lembur tidak ditemukan"
        gaji_harapan.append({
            "nama": nama, "jabatan": jabatan,
            "gaji_pokok": gaji_pokok[nama], "jam_lembur": j,
            "tarif": tarif, "upah_lembur": upah,
            "gaji_total": total, "status": status,
        })
    total_gaji = sum(e["gaji_total"] for e in gaji_harapan)
    ok = len({e["gaji_total"] for e in gaji_harapan}) == 40
    return gaji_pokok, jam, baris_lembur, gaji_harapan, total_gaji, ok


gaji_pokok = jam = baris_lembur = gaji_harapan = total_gaji = None
seed_pakai = None
for seed in range(1, 501):
    gaji_pokok, jam, baris_lembur, gaji_harapan, total_gaji, ok = bangun(seed)
    if ok:
        seed_pakai = seed
        break
assert seed_pakai is not None, "tidak ada seed yang membuat semua Gaji Total berbeda"

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-02 Office Quest"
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
c = ws["A1"]; c.value = "U-02 — Rekonsiliasi Gaji dan Lembur Se-Kantor"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-02"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Absensi & HR / Keuangan & Anggaran"),
    ("Hadiah", "10.000 koin + EKS-08 Lencana Rekonsiliator Andal  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Pekerjaan lintas sheet dengan tarif berbeda per jabatan."),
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
c = ws.cell(row=r, column=1, value="Gaji bulan ini dihitung dari dua sumber: daftar gaji pokok dan daftar jam lembur. Keduanya harus cocok per orang sebelum dibayarkan. Bu Olla minta keduanya direkonsiliasi supaya tidak ada yang terlewat atau kelebihan bayar.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cRekap Gaji\u201d. Di sana ada 40 karyawan (Nama dan Jabatan sudah terisi, urutannya sama dengan sheet \u201cGaji Pokok\u201d). Enam kolom berikutnya masih kosong (sel kuning): Gaji Pokok, Jam Lembur, Tarif per Jam, Upah Lembur, Gaji Total, dan Status.",
    "2.  Isi Gaji Pokok tiap karyawan dengan VLOOKUP dari sheet \u201cGaji Pokok\u201d \u2014 contoh untuk baris pertama: =VLOOKUP(A5,'Gaji Pokok'!$A$5:$C$44,3,FALSE). Pakai FALSE supaya cocok persis. Isi Jam Lembur dengan VLOOKUP dari sheet \u201cJam Lembur\u201d \u2014 contoh: =IFERROR(VLOOKUP(A5,'Jam Lembur'!$A$5:$B$43,2,FALSE),0). Bila nama tidak ditemukan di Jam Lembur, isi 0: karyawan itu tetap dibayar gaji pokoknya, upah lemburnya 0.",
    "3.  Isi Tarif per Jam dengan VLOOKUP dari tabel acuan di kanan atas sheet Rekap (kolom J:K) berdasarkan Jabatan \u2014 contoh: =VLOOKUP($B5,$J$5:$K$8,2,FALSE). Tarifnya: Staff 25.000, Senior 40.000, Supervisor 60.000, Manager 80.000 per jam.",
    "4.  Isi Upah Lembur = Jam Lembur \u00d7 Tarif per Jam \u2014 contoh: =D5*E5; Gaji Total = Gaji Pokok + Upah Lembur \u2014 contoh: =C5+F5; dan Status \u2014 contoh: =IF(D5=0,\"Data lembur tidak ditemukan\",\"Lengkap\"). Jam lembur yang tercatat selalu minimal 1 jam, jadi 0 di kolom Jam Lembur berarti nama itu tidak ada di sheet Jam Lembur.",
    "5.  Di bawah tabel, tulis 2 nama yang ada di Jam Lembur tapi tidak ada di Gaji Pokok, lalu isi Total Gaji Se-Kantor dengan =SUM dari kolom Gaji Total \u2014 contoh: =SUM(G5:G44). Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus, hadiah 10.000 koin + EKS-08 Lencana Rekonsiliator Andal diberikan sekali.",
]
heights = [42, 60, 42, 56, 56]
for s, h in zip(steps, heights):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah Gaji Pokok, Jam Lembur, Tarif per Jam, Upah Lembur, Gaji Total, dan Status tiap karyawan (40 baris), 2 nama di Jam Lembur yang tidak ada di Gaji Pokok, dan Total Gaji Se-Kantor. Satu sel salah mengurangi skor. Karyawan yang jam lemburnya tidak ditemukan tetap dibayar gaji pokoknya \u2014 upah lemburnya 0, statusnya \u201cData lembur tidak ditemukan\u201d.")
c.font = small_font; c.alignment = wrap


def judul_sheet(sheet, judul, subjudul, catatan, n_col):
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1; sheet.page_setup.fitToHeight = 1
    sheet.print_title_rows = "1:4"
    last = get_column_letter(n_col)
    sheet.merge_cells(f"A1:{last}1")
    c = sheet["A1"]; c.value = judul; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
    sheet.row_dimensions[1].height = 30
    sheet.merge_cells(f"A2:{last}2")
    c = sheet["A2"]; c.value = subjudul
    c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    sheet.row_dimensions[2].height = 18
    sheet.merge_cells(f"A3:{last}3")
    c = sheet["A3"]; c.value = catatan
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
    sheet.row_dimensions[3].height = 16


def tulis_header(sheet, headers, row=4):
    for i, h in enumerate(headers, 1):
        c = sheet.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    sheet.row_dimensions[row].height = 22


# ---------- Sheet 2: Gaji Pokok (40 baris) ----------
gp = wb.create_sheet("Gaji Pokok")
gp.page_setup.orientation = "portrait"
judul_sheet(gp, "Gaji Pokok — November 2026",
            "U-02  •  Rekonsiliasi Gaji dan Lembur Se-Kantor  •  Pemberi: Bu Olla",
            "Daftar gaji pokok 40 karyawan. Tabel ini lengkap dan benar. Ambil dari sini dengan VLOOKUP berdasarkan Nama.",
            3)
for i, w in enumerate([26, 16, 20], 1):
    gp.column_dimensions[get_column_letter(i)].width = w
tulis_header(gp, ["Nama", "Jabatan", "Gaji Pokok (Rp)"])
for idx, (nama, jabatan) in enumerate(karyawan, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate((nama, jabatan, gaji_pokok[nama]), 1):
        c = gp.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col == 2 else "left")
        if col == 3:
            c.number_format = money_fmt
            c.alignment = Alignment(vertical="center", horizontal="right")
    gp.row_dimensions[rr].height = 16
gp.freeze_panes = "A5"
gp.auto_filter.ref = "A4:C44"

# ---------- Sheet 3: Jam Lembur (39 baris, urutan diacak) ----------
jl = wb.create_sheet("Jam Lembur")
jl.page_setup.orientation = "portrait"
judul_sheet(jl, "Jam Lembur — November 2026",
            "U-02  •  Rekonsiliasi Gaji dan Lembur Se-Kantor  •  Pemberi: Bu Olla",
            "Daftar jam lembur November 2026. Urutannya acak \u2014 pakai VLOOKUP berdasarkan Nama. Bila nama tidak ditemukan, tulis 0 di Rekap.",
            2)
for i, w in enumerate([26, 18], 1):
    jl.column_dimensions[get_column_letter(i)].width = w
tulis_header(jl, ["Nama", "Jam Lembur (jam)"])
for idx, (nama, j) in enumerate(baris_lembur, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = jl.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = jl.cell(row=rr, column=2, value=j); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = "0"
    c.alignment = Alignment(vertical="center", horizontal="center")
    jl.row_dimensions[rr].height = 16
jl.freeze_panes = "A5"
jl.auto_filter.ref = "A4:B43"

# ---------- Sheet 4: Rekap Gaji (40 baris + tabel acuan tarif J:K) ----------
rk = wb.create_sheet("Rekap Gaji")
rk.page_setup.orientation = "landscape"
judul_sheet(rk, "Rekap Gaji — November 2026",
            "U-02  •  Rekonsiliasi Gaji dan Lembur Se-Kantor  •  Pemberi: Bu Olla",
            "Isi sel kuning: Gaji Pokok dan Jam Lembur dengan VLOOKUP, Tarif dengan VLOOKUP dari tabel acuan (kolom J:K), lalu Upah, Gaji Total, dan Status.",
            8)
for i, w in enumerate([26, 14, 18, 16, 18, 18, 18, 30], 1):
    rk.column_dimensions[get_column_letter(i)].width = w
rk.column_dimensions["I"].width = 3
rk.column_dimensions["J"].width = 14
rk.column_dimensions["K"].width = 18
tulis_header(rk, ["Nama", "Jabatan", "Gaji Pokok (Rp)", "Jam Lembur (jam)",
                  "Tarif per Jam (Rp)", "Upah Lembur (Rp)", "Gaji Total (Rp)", "Status"])
for idx, (nama, jabatan) in enumerate(karyawan, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate((nama, jabatan), 1):
        c = rk.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col == 2 else "left")
    # 6 kolom jawaban: kosong + kuning.
    for col, fmt, align in (
        (3, money_fmt, "right"), (4, "0", "center"), (5, money_fmt, "right"),
        (6, money_fmt, "right"), (7, money_fmt, "right"), (8, None, "left"),
    ):
        c = rk.cell(row=rr, column=col)
        c.value = None
        c.fill = PatternFill("solid", fgColor=YELLOW)
        c.border = border
        if fmt:
            c.number_format = fmt
        c.alignment = Alignment(vertical="center", horizontal=align)
    rk.row_dimensions[rr].height = 16
rk.freeze_panes = "A5"
rk.auto_filter.ref = "A4:H44"

# Tabel acuan tarif di kanan atas (J1:K8), sejajar dengan judul + header tabel.
rk.merge_cells("J1:K1")
c = rk["J1"]; c.value = "Tarif Lembur per Jabatan"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
rk.merge_cells("J2:K2")
c = rk["J2"]; c.value = "Acuan VLOOKUP \u2014 berdasarkan Jabatan"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
rk.merge_cells("J3:K3")
c = rk["J3"]; c.value = "Pakai VLOOKUP dari kolom B Rekap."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
for i, h in enumerate(["Jabatan", "Tarif per Jam (Rp)"], 10):
    c = rk.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
for idx, jabatan in enumerate(["Staff", "Senior", "Supervisor", "Manager"], 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = rk.cell(row=rr, column=10, value=jabatan); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = rk.cell(row=rr, column=11, value=TARIF[jabatan]); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt
    c.alignment = Alignment(vertical="center", horizontal="right")
    rk.row_dimensions[rr].height = 16

# ---------- Blok Catatan (2 nama ekstra) + Total Gaji Se-Kantor ----------
rk.merge_cells("A45:H45")  # baris pemisah kosong
rk.merge_cells("A46:H46")
c = rk.cell(row=46, column=1, value="Catatan \u2014 Nama di Jam Lembur yang tidak ada di Gaji Pokok")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
c.alignment = Alignment(vertical="center")
rk.row_dimensions[46].height = 20
for rr, label in (
    (47, "Nama yang tidak ada di Gaji Pokok (1)"),
    (48, "Nama yang tidak ada di Gaji Pokok (2)"),
):
    rk.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    a = rk.cell(row=rr, column=1, value=label); a.font = label_font
    a.fill = PatternFill("solid", fgColor=CREAM2); a.border = border
    a.alignment = Alignment(vertical="center")
    for col in range(2, 4):
        cc = rk.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    rk.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=8)
    c = rk.cell(row=rr, column=4)
    c.value = None
    c.fill = PatternFill("solid", fgColor=YELLOW)
    c.border = border
    for col in range(5, 9):
        cc = rk.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=YELLOW); cc.border = border
    c.alignment = Alignment(vertical="center")
    rk.row_dimensions[rr].height = 18
rk.merge_cells("A49:C49")
a = rk.cell(row=49, column=1, value="Total Gaji Se-Kantor"); a.font = label_font
a.fill = PatternFill("solid", fgColor=CREAM2); a.border = border
a.alignment = Alignment(vertical="center")
for col in range(2, 4):
    cc = rk.cell(row=49, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
rk.merge_cells("D49:H49")
c = rk.cell(row=49, column=4)
c.value = None
c.fill = PatternFill("solid", fgColor=YELLOW)
c.border = border
for col in range(5, 9):
    cc = rk.cell(row=49, column=col); cc.fill = PatternFill("solid", fgColor=YELLOW); cc.border = border
c.number_format = money_fmt
c.alignment = Alignment(vertical="center", horizontal="right")
rk.row_dimensions[49].height = 18
rk.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "gaji_harapan": gaji_harapan,
    "hadiah_item_eksklusif": "EKS-08 Lencana Rekonsiliator Andal",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-02",
    "nama_ekstra_jam_lembur": NAMA_EKSTRA,
    "nama_tidak_ditemukan": TIDAK_DITEMUKAN,
    "sheets": ["Instruksi", "Gaji Pokok", "Jam Lembur", "Rekap Gaji"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-02-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-02",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-02 Office Quest",
    "total_gaji": total_gaji,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Seed: {seed_pakai}; karyawan: {len(karyawan)}, baris lembur: {len(baris_lembur)}")
print(f"Tidak ditemukan di Jam Lembur: {TIDAK_DITEMUKAN}")
print(f"Ekstra di Jam Lembur: {NAMA_EKSTRA}")
print(f"Total gaji se-kantor: {total_gaji}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
