#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-25 Office Quest (xlsx).

Tiga sheet: "Instruksi", "Transaksi Bengkel" (60 baris transaksi November
2026, kolom Hari Kerja sudah terisi 1/0, kolom Gaji kosong + kuning), dan
"Tarif Mekanik" (4 mekanik). Generator juga menulis meta.json dari data yang
sama (satu sumber kebenaran).
"""
import datetime
import json
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-25-office-quest.xlsx")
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
date_fmt = "dd/mm/yyyy"

# ---------- Tarif Mekanik: 4 mekanik, tarif berbeda, kelipatan 50.000 ----------
mekanik = [
    ("Budi Hartono", 200000),
    ("Agus Santoso", 250000),
    ("Dedi Prasetyo", 300000),
    ("Joko Purnomo", 350000),
]
tarif = {nama: t for nama, t in mekanik}

KET_JASA = [
    "Ganti oli", "Servis ringan", "Tune up", "Ganti kampas rem",
    "Servis CVT", "Ganti ban", "Servis besar", "Cek kelistrikan",
    "Ganti aki", "Tambal ban", "Servis shockbreaker", "Ganti rantai",
]
KET_SPAREPART = [
    "Busi NGK", "Oli Mesin 1L", "Kampas Rem", "Ban Dalam",
    "Aki 12V", "Rantai Motor", "Filter Udara", "Lampu Depan",
    "Kabel Gas", "Bearing Roda", "Knalpot", "Spion",
]

# ---------- Bangun 60 baris transaksi (36 Jasa, 24 Sparepart) ----------
# Tanggal: 2 transaksi per hari, 1-30 November 2026, urutan diacak.
# Tiap mekanik tepat 9 baris Jasa. Cari seed yang membuat ketiga total
# (Jasa, Sparepart, Gaji) semuanya berbeda dan laba positif.
def bangun(seed):
    rng = random.Random(seed)
    tanggal = [datetime.date(2026, 11, d) for d in range(1, 31) for _ in range(2)]
    rng.shuffle(tanggal)
    jenis = ["Jasa"] * 36 + ["Sparepart"] * 24
    rng.shuffle(jenis)
    # Mekanik untuk baris Jasa: tiap mekanik tepat 9 baris, urutan diacak.
    daftar_mekanik = [nama for nama, _ in mekanik] * 9
    rng.shuffle(daftar_mekanik)
    it_mekanik = iter(daftar_mekanik)
    rows = []
    for i in range(60):
        j = jenis[i]
        if j == "Jasa":
            ket = rng.choice(KET_JASA)
            mek = next(it_mekanik)
            hari = 1
            jumlah = rng.randrange(5, 201) * 10000  # 50.000-2.000.000
        else:
            ket = rng.choice(KET_SPAREPART)
            mek = None
            hari = 0
            jumlah = rng.randrange(5, 201) * 10000
        rows.append({
            "no": i + 1,
            "tanggal": tanggal[i],
            "jenis": j,
            "keterangan": ket,
            "mekanik": mek,
            "jumlah": jumlah,
            "hari_kerja": hari,
        })
    total_jasa = sum(r["jumlah"] for r in rows if r["jenis"] == "Jasa")
    total_sparepart = sum(r["jumlah"] for r in rows if r["jenis"] == "Sparepart")
    total_gaji = sum(tarif[r["mekanik"]] * r["hari_kerja"] for r in rows if r["jenis"] == "Jasa")
    laba = total_jasa + total_sparepart - total_gaji
    ok = (
        len({total_jasa, total_sparepart, total_gaji}) == 3
        and laba > 0
    )
    return rows, total_jasa, total_sparepart, total_gaji, laba, ok

rows = total_jasa = total_sparepart = total_gaji = laba = None
seed_pakai = None
for seed in range(25, 125):
    rows, total_jasa, total_sparepart, total_gaji, laba, ok = bangun(seed)
    if ok:
        seed_pakai = seed
        break
assert seed_pakai is not None, "tidak ada seed yang memenuhi syarat"
gaji_harapan = [
    {"no": r["no"], "gaji": tarif[r["mekanik"]] * r["hari_kerja"] if r["jenis"] == "Jasa" else 0}
    for r in rows
]

wb = Workbook()
wb.properties.title = "Tantangan Sedang S-25 Office Quest"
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
c = ws["A1"]; c.value = "S-25 — Laporan Bulanan Bengkel Motor"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-25"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Rekap & Laporan"),
    ("Hadiah", "2.500 koin + EKS-07 Rompi Rajut Cream  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "Penutup tingkat Sedang: dua sheet, dua jenis pendapatan, satu laba."),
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
c = ws.cell(row=r, column=1, value="Bengkel motor langganan mobil kantor membuat laporan bulanannya sendiri: jasa servis, penjualan sparepart, dan gaji mekanik masih tercampur. Pak Bima minta ketiganya dipisah supaya kelihatan laba bengkel bulan November ini.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cTransaksi Bengkel\u201d. Di sana ada 60 baris transaksi bulan November 2026 (Tanggal, Jenis, Keterangan, Mekanik, Jumlah). Kolom Hari Kerja sudah terisi: 1 untuk tiap baris Jasa (satu baris jasa = satu hari kerja mekanik itu) dan 0 untuk baris Sparepart. Kolom Gaji masih kosong (sel kuning).",
    "2.  Isi kolom Gaji tiap baris Jasa dengan VLOOKUP tarif mekanik dari sheet \u201cTarif Mekanik\u201d dikali Hari Kerja — contoh untuk baris pertama: =VLOOKUP(D5,'Tarif Mekanik'!$A$5:$B$8,2,FALSE)*F5. Pakai FALSE supaya cocok persis. Untuk baris Sparepart, biarkan kolom Gaji kosong — sparepart tidak dikerjakan mekanik, jadi tidak ada gaji.",
    "3.  Isi blok Rekap di bawah tabel: Total Pendapatan Jasa dengan SUMIF dari kolom Jenis — contoh: =SUMIF(B5:B64,\"Jasa\",E5:E64); Total Pendapatan Sparepart dengan SUMIF yang sama untuk \u201cSparepart\u201d; Total Gaji Mekanik dengan =SUM dari kolom Gaji — contoh: =SUM(G5:G64).",
    "4.  Isi Laba Bulanan = Total Pendapatan Jasa + Total Pendapatan Sparepart \u2212 Total Gaji Mekanik — contoh: =G67+G68-G69.",
    "5.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin + EKS-07 Rompi Rajut Cream diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 42; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah Gaji tiap baris Jasa (harus sama dengan tarif mekanik itu \u00d7 1 hari kerja), Total Pendapatan Jasa, Total Pendapatan Sparepart, Total Gaji Mekanik, dan Laba Bulanan. Satu gaji salah atau satu total salah mengurangi skor. Gaji hanya ada untuk baris Jasa — baris Sparepart memang tidak ada gajinya.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Transaksi Bengkel ----------
tr = wb.create_sheet("Transaksi Bengkel")
tr.sheet_properties.pageSetUpPr.fitToPage = True
tr.page_setup.orientation = "landscape"; tr.page_setup.paperSize = tr.PAPERSIZE_A4
tr.page_setup.fitToWidth = 1; tr.page_setup.fitToHeight = 1
tr.print_title_rows = "1:4"
widths = [14, 12, 30, 18, 18, 12, 18]
for i, w in enumerate(widths, 1):
    tr.column_dimensions[get_column_letter(i)].width = w

tr.merge_cells("A1:G1")
c = tr["A1"]; c.value = "Transaksi Bengkel — November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
tr.row_dimensions[1].height = 30
tr.merge_cells("A2:G2")
c = tr["A2"]; c.value = "S-25  •  Laporan Bulanan Bengkel Motor  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
tr.row_dimensions[2].height = 18
tr.merge_cells("A3:G3")
c = tr["A3"]; c.value = "Isi sel kuning: Gaji tiap baris Jasa dengan VLOOKUP tarif mekanik \u00d7 Hari Kerja (baris Sparepart dibiarkan kosong), lalu isi blok Rekap di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
tr.row_dimensions[3].height = 16

headers = ["Tanggal", "Jenis", "Keterangan", "Mekanik", "Jumlah (Rp)", "Hari Kerja", "Gaji (Rp)"]
for i, h in enumerate(headers, 1):
    c = tr.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
tr.row_dimensions[4].height = 22

first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    vals = [row["tanggal"], row["jenis"], row["keterangan"], row["mekanik"], row["jumlah"], row["hari_kerja"]]
    for col, v in enumerate(vals, 1):
        c = tr.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col in (1, 2, 4, 6) else "left")
        if col == 1:
            c.number_format = date_fmt
        if col == 5:
            c.number_format = money_fmt
            c.alignment = Alignment(vertical="center", horizontal="right")
    # Kolom jawaban Gaji: kosong + kuning, format angka ribuan.
    c = tr.cell(row=rr, column=7)
    c.value = None
    c.fill = PatternFill("solid", fgColor=YELLOW)
    c.border = border
    c.number_format = money_fmt
    c.alignment = Alignment(vertical="center", horizontal="right")
    tr.row_dimensions[rr].height = 16

tr.freeze_panes = "A5"
tr.auto_filter.ref = f"A4:G{last}"

# ---------- Blok Rekap ----------
tr.merge_cells(start_row=65, start_column=1, end_row=65, end_column=7)  # baris pemisah kosong
tr.merge_cells(start_row=66, start_column=1, end_row=66, end_column=7)
c = tr.cell(row=66, column=1, value="Rekap — Laba Bengkel Bulan November")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
c.alignment = Alignment(vertical="center")
tr.row_dimensions[66].height = 20
rekap = [
    (67, "Total Pendapatan Jasa"),
    (68, "Total Pendapatan Sparepart"),
    (69, "Total Gaji Mekanik"),
    (70, "Laba Bulanan"),
]
for rr, label in rekap:
    tr.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
    a = tr.cell(row=rr, column=1, value=label); a.font = label_font
    a.fill = PatternFill("solid", fgColor=CREAM2); a.border = border
    a.alignment = Alignment(vertical="center")
    for col in range(2, 7):
        cc = tr.cell(row=rr, column=col); cc.fill = PatternFill("solid", fgColor=CREAM2); cc.border = border
    c = tr.cell(row=rr, column=7)
    c.value = None
    c.fill = PatternFill("solid", fgColor=YELLOW)
    c.border = border
    c.number_format = money_fmt
    c.alignment = Alignment(vertical="center", horizontal="right")
    tr.row_dimensions[rr].height = 18
tr.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Sheet 3: Tarif Mekanik ----------
tm = wb.create_sheet("Tarif Mekanik")
tm.sheet_properties.pageSetUpPr.fitToPage = True
tm.page_setup.orientation = "portrait"; tm.page_setup.paperSize = tm.PAPERSIZE_A4
tm.page_setup.fitToWidth = 1; tm.page_setup.fitToHeight = 1
tm.print_title_rows = "1:4"
for i, w in enumerate([22, 24], 1):
    tm.column_dimensions[get_column_letter(i)].width = w

tm.merge_cells("A1:B1")
c = tm["A1"]; c.value = "Tarif Mekanik — per Hari Kerja"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
tm.row_dimensions[1].height = 30
tm.merge_cells("A2:B2")
c = tm["A2"]; c.value = "S-25  •  Tarif 4 mekanik  •  Sumber: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
tm.row_dimensions[2].height = 18
tm.merge_cells("A3:B3")
c = tm["A3"]; c.value = "Tabel ini lengkap dan benar. Ambil tarif dari sini dengan VLOOKUP berdasarkan Mekanik."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
tm.row_dimensions[3].height = 16

for i, h in enumerate(["Mekanik", "Tarif per Hari (Rp)"], 1):
    c = tm.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
tm.row_dimensions[4].height = 22

for idx, (nama, t) in enumerate(mekanik, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = tm.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = tm.cell(row=rr, column=2, value=t); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt
    c.alignment = Alignment(vertical="center", horizontal="right")
    tm.row_dimensions[rr].height = 16

tm.freeze_panes = "A5"
tm.auto_filter.ref = "A4:B8"
tm.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "gaji_harapan": gaji_harapan,
    "hadiah_item_eksklusif": "EKS-07 Rompi Rajut Cream",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-25",
    "laba_bulanan": laba,
    "sheets": ["Instruksi", "Transaksi Bengkel", "Tarif Mekanik"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-25-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-25",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-25 Office Quest",
    "total_gaji": total_gaji,
    "total_jasa": total_jasa,
    "total_sparepart": total_sparepart,
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Seed: {seed_pakai}; rows: {len(rows)} transaksi, baris {first}..{last}")
print(f"Jasa: {sum(1 for r in rows if r['jenis']=='Jasa')} baris, total {total_jasa}")
print(f"Sparepart: {sum(1 for r in rows if r['jenis']=='Sparepart')} baris, total {total_sparepart}")
print(f"Total gaji: {total_gaji}; laba: {laba}")
wb.save(OUT)
print("Saved:", OUT)
print("Saved:", META)
