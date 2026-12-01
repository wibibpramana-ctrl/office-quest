#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-22 Office Quest (xlsx).

Pola batch M-02–M-04 (palet Forest Cream, subjudul "Status: DRAFT",
Instruksi 7 baris info + Cerita + Yang dikerjakan + catatan penilaian).
Generator ini sekaligus menulis meta.json (satu sumber kebenaran).

Desain (draf katalog X-22):
- 3 bentuk usaha x 3 tahun (2026-2028). Laba naik 800 jt -> 1.200 jt -> 1.800 jt;
  omzet naik 4.000 jt -> 5.000 jt -> 6.000 jt.
- Perorangan: PPh progresif Pasal 17 atas (Laba - PTKP Rp54.000.000).
  CV/PT: PPh Badan 22% flat atas Laba.
- UMKM Final 0,5% x Omzet hanya bila Omzet <= Rp4.800.000.000 DAN masih dalam
  batas waktu: Perorangan sudah memakai sejak 2021 (7 tahun) -> s.d. 2027;
  CV jam baru mulai 2026 (4 tahun) -> 2026-2029; PT jam baru mulai 2026
  (3 tahun) -> 2026-2028. Praktiknya omzet 2027-2028 sudah > 4,8 M sehingga
  UMKM Final hanya tersedia 2026 untuk ketiga bentuk usaha.
- Biaya kepatuhan: Perorangan 2 jt, CV 8 jt, PT 15 jt per tahun.
- Hasil: 2026 Perorangan termurah (22 jt), 2027 CV (272 jt), 2028 CV (404 jt);
  rekomendasi berubah di 2027.
- Kolom Keterangan UMKM (G) adalah SEL JAWABAN teks ("Tersedia" /
  "Tidak Tersedia") — keputusan ketersediaan adalah inti jebakan kasus ini,
  jadi ikut dinilai. Total sel jawaban: 45 (Blok 1) + 9 (Blok 2) + 1 = 55,
  bukan 46 seperti hitungan brief (brief tidak menghitung kolom Keterangan).
"""
import json
import os
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-22-office-quest.xlsx")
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

PTKP = 54_000_000
LAYERS = [(60_000_000, 5), (250_000_000, 15), (500_000_000, 25),
          (5_000_000_000, 30), (None, 35)]  # (batas atas lapis, tarif %)
OMZET_MAKS_UMKM = 4_800_000_000
TAHUN = [(2026, 800_000_000, 4_000_000_000, "Tahun ini"),
         (2027, 1_200_000_000, 5_000_000_000, "Proyeksi"),
         (2028, 1_800_000_000, 6_000_000_000, "Proyeksi")]
BENTUK = [("Perorangan", 2_000_000), ("CV", 8_000_000), ("PT", 15_000_000)]


def pajak_progresif(laba):
    """PPh progresif Pasal 17 atas (laba - PTKP), lapis demi lapis."""
    pkp = laba - PTKP
    pajak = Fraction(0)
    bawah = 0
    for batas, persen in LAYERS:
        kena = (pkp - bawah) if batas is None else (min(pkp, batas) - bawah)
        if kena > 0:
            pajak += kena * Fraction(persen, 100)
        if batas is not None:
            bawah = batas
        if pkp <= bawah:
            break
    assert pajak.denominator == 1, "pajak progresif harus bilangan bulat"
    return int(pajak)


def umkm_tersedia(bentuk, tahun, omzet):
    """UMKM Final 0,5% hanya bila omzet <= 4,8 M DAN masih dalam batas waktu."""
    if omzet > OMZET_MAKS_UMKM:
        return False
    if bentuk == "Perorangan":
        return tahun <= 2027  # memakai sejak 2021, 7 tahun
    if bentuk == "CV":
        return 2026 <= tahun <= 2029  # jam baru mulai 2026, 4 tahun
    return 2026 <= tahun <= 2028  # PT: jam baru mulai 2026, 3 tahun


# ---------- Hitung jawaban harapan ----------
bentuk_harapan = []
total_per_tahun = {}
for bentuk, kepatuhan in BENTUK:
    for tahun, laba, omzet, _ket in TAHUN:
        if bentuk == "Perorangan":
            pajak_pf = pajak_progresif(laba)
        else:
            pajak_pf = int(Fraction(laba) * Fraction(22, 100))
        tersedia = umkm_tersedia(bentuk, tahun, omzet)
        pajak_umkm = int(Fraction(omzet) * Fraction(1, 200)) if tersedia else 0
        pajak_dipilih = min(pajak_pf, pajak_umkm) if tersedia else pajak_pf
        total = pajak_dipilih + kepatuhan
        bentuk_harapan.append({
            "bentuk": bentuk, "tahun": tahun, "laba": laba, "omzet": omzet,
            "pajak_progresif_atau_flat": pajak_pf,
            "pajak_umkm": pajak_umkm,
            "umkm_tersedia": tersedia,
            "keterangan_umkm": "Tersedia" if tersedia else "Tidak Tersedia",
            "pajak_dipilih": pajak_dipilih,
            "biaya_kepatuhan": kepatuhan,
            "total_beban": total,
        })
        total_per_tahun.setdefault(tahun, {})[bentuk] = total

rekomendasi = {}
rekap_harapan = []
for tahun, _laba, _omzet, _ket in TAHUN:
    tot = total_per_tahun[tahun]
    assert len(set(tot.values())) == 3, f"total beban {tahun} ada yang seri"
    termurah = min(tot, key=tot.get)
    rekomendasi[tahun] = termurah
    rekap_harapan.append({
        "tahun": tahun,
        "bentuk_termurah": termurah,
        "total_beban_termurah": tot[termurah],
        "selisih_dengan_termahal": max(tot.values()) - min(tot.values()),
    })
assert rekomendasi == {2026: "Perorangan", 2027: "CV", 2028: "CV"}, rekomendasi
tahun_berubah = 2027
assert rekomendasi[2027] != rekomendasi[2026] and rekomendasi[2028] == rekomendasi[2027]

meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-22",
    "sheets": ["Instruksi", "Data Usaha", "Perbandingan Bentuk Usaha"],
    "skor_minimum": 80,
    "slug": "tantangan-ekstra-sulit-x-22-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-22",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-22 Office Quest",
    "type": "spreadsheet",
    "bentuk_harapan": bentuk_harapan,
    "rekap_harapan": rekap_harapan,
    "tahun_berubah": tahun_berubah,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-22 Office Quest"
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
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=n_col)
    c = ws["A3"]; c.value = "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk menghitung."
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[3].height = 16


def judul_blok(ws, baris, teks, n_col):
    ws.merge_cells(start_row=baris, start_column=1, end_row=baris, end_column=n_col)
    c = ws.cell(row=baris, column=1, value=teks)
    c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[baris].height = 22


def header_row(ws, baris, headers, widths=None):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=baris, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[baris].height = 30


def sel_kuning(ws, baris, kolom):
    c = ws.cell(row=baris, column=kolom)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.font = body_font; c.alignment = Alignment(vertical="center")
    return c


def sel_isi(ws, baris, kolom, nilai, angka=True):
    c = ws.cell(row=baris, column=kolom, value=nilai)
    c.font = body_font; c.border = border; c.alignment = Alignment(vertical="center")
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
c = ws["A1"]; c.value = "X-22 — Perencanaan Bentuk Usaha: PT, CV, atau Perorangan?"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-22"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Studi Kasus — Perencanaan Pajak & Bisnis"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80, termasuk rekomendasi yang sesuai hitungan sendiri"),
    ("Perkiraan", "Jawabannya sengaja tidak sama untuk semua tingkat laba — di situlah nilai kasusnya."),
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
c = ws.cell(row=r, column=1, value="Pengusaha yang dibantu Bu Olla labanya terus naik: Rp800.000.000 tahun ini, diproyeksi Rp1.200.000.000 tahun depan dan Rp1.800.000.000 dua tahun lagi. Ia bertanya: tetap perorangan, menjadi CV, atau mendirikan PT — mana yang total pajak dan biaya kepatuhannya paling ringan, sekarang dan dua tahun lagi?")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Data Usaha”. Di sana ada laba dan omzet 2026–2028, aturan pajak lengkap (progresif, flat 22%, UMKM Final 0,5% beserta batas omzet dan batas waktunya), dan biaya kepatuhan tiap bentuk usaha.",
    "2.  Isi Pajak Progresif / Flat (kolom E) di sheet “Perbandingan Bentuk Usaha”: Perorangan hitung lapis demi lapis atas (Laba − PTKP Rp54.000.000) — contoh 2026 (baris 6): =5%*60000000+15%*190000000+25%*250000000+30%*(C6-54000000-500000000). CV/PT = 22% × Laba — contoh CV 2026 (baris 9): =22%*C9.",
    "3.  Isi Pajak UMKM Final (kolom F) = 0,5% × Omzet — contoh 2026: =0.5%*D6 — HANYA bila tersedia (Omzet ≤ Rp4.800.000.000 DAN masih dalam batas waktu). Bila tidak tersedia, tulis 0 dan isi kolom Keterangan (G) dengan “Tidak Tersedia”; bila tersedia isi “Tersedia”. Catatan: pada 2028 masa berlaku UMKM Final Perorangan juga habis (7 tahun sejak 2021) — tapi omzet 2028 sudah di atas Rp4.800.000.000, jadi UMKM Final sudah tidak tersedia sejak 2027 untuk semua bentuk usaha.",
    "4.  Isi Pajak yang Dipilih (kolom H) = yang LEBIH RENDAH antara Pajak Progresif/Flat dan Pajak UMKM Final yang tersedia — contoh bila tersedia: =MIN(E6,F6). Bila UMKM tidak tersedia, Pajak yang Dipilih = Pajak Progresif/Flat — contoh: =E7.",
    "5.  Isi Total Beban (kolom J) = Pajak yang Dipilih + Biaya Kepatuhan — contoh: =H6+I6.",
    "6.  Isi Blok Rekomendasi: Bentuk Termurah tiap tahun adalah yang Total Beban-nya terendah; Total Beban Termurah = MIN Total Beban 3 bentuk tahun itu — contoh 2026: =MIN(J6,J9,J12); Selisih dengan Bentuk Termahal = MAX − MIN — contoh: =MAX(J6,J9,J12)-MIN(J6,J9,J12). Lalu isi Tahun Rekomendasi Berubah — tahun ketika bentuk termurah berganti dari tahun sebelumnya.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 15.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 52; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning — pajak progresif/flat, pajak UMKM Final beserta keterangannya, pajak yang dipilih, dan total beban tiap bentuk tiap tahun (9 × 5), bentuk termurah, total beban termurah, dan selisih tiap tahun (3 × 3), serta tahun rekomendasi berubah. Rekomendasi harus konsisten dengan total beban hitungan sendiri.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Usaha ----------
ds = wb.create_sheet("Data Usaha")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:3"
for col, w in zip("ABCD", [44, 22, 22, 44]):
    ds.column_dimensions[col].width = w

judul_sheet(ds, "Data Usaha — Laba, Omzet, dan Aturan Pajak", "X-22  •  Perencanaan Bentuk Usaha  •  Pemberi: Bu Olla", 4)

judul_blok(ds, 5, "Tabel 1 — Laba dan Omzet Usaha", 4)
header_row(ds, 6, ["Tahun", "Laba Usaha (Rp)", "Omzet (Rp)", "Keterangan"])
for i, (tahun, laba, omzet, ket) in enumerate(TAHUN):
    rr = 7 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate((tahun, laba, omzet, ket), 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center")
    ds.row_dimensions[rr].height = 18

judul_blok(ds, 11, "Tabel 2 — Aturan Pajak (dibaca dulu — inilah brief-nya)", 4)
aturan = [
    "Perorangan — PPh progresif Pasal 17 atas Penghasilan Kena Pajak (Laba − PTKP Rp54.000.000): 5% s.d. Rp60.000.000; 15% Rp60.000.000–Rp250.000.000; 25% Rp250.000.000–Rp500.000.000; 30% Rp500.000.000–Rp5.000.000.000; 35% di atas Rp5.000.000.000.",
    "CV — PPh Badan 22% flat atas Laba (tanpa PTKP).",
    "PT — PPh Badan 22% flat atas Laba (tanpa PTKP).",
    "UMKM Final — 0,5% × Omzet, HANYA bila Omzet ≤ Rp4.800.000.000. Pajak yang Dipilih = yang LEBIH RENDAH antara Pajak Progresif/Flat dan Pajak UMKM Final yang tersedia.",
    "Batas waktu UMKM Final — Perorangan sudah memakai sejak 2021 (7 tahun) → tersedia s.d. 2027; 2028 TIDAK tersedia lagi. Bila pindah ke CV, jam baru mulai 2026 (4 tahun) → tersedia 2026–2029. Bila pindah ke PT, jam baru mulai 2026 (3 tahun) → tersedia 2026–2028.",
    "Catatan 2028 — masa berlaku UMKM Final Perorangan juga habis di 2028, tapi omzet 2028 sudah di atas Rp4.800.000.000, jadi UMKM Final sudah tidak tersedia sejak 2027 untuk semua bentuk usaha.",
]
for i, teks in enumerate(aturan):
    rr = 12 + i
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    c = ds.cell(row=rr, column=1, value=teks); c.font = body_font; c.alignment = wrap
    c.border = border
    ds.row_dimensions[rr].height = 30

judul_blok(ds, 19, "Tabel 3 — Biaya Kepatuhan Tahunan", 4)
header_row(ds, 20, ["Bentuk Usaha", "Biaya Kepatuhan per Tahun (Rp)", "Keterangan", ""])
ds.merge_cells("C20:D20")
ket_kepatuhan = {
    "Perorangan": "Termasuk pembukuan sederhana.",
    "CV": "Termasuk laporan keuangan + SPT Badan.",
    "PT": "Termasuk laporan keuangan + SPT Badan + RUPS.",
}
for i, (bentuk, biaya) in enumerate(BENTUK):
    rr = 21 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in enumerate((bentuk, biaya), 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center")
    ds.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
    c = ds.cell(row=rr, column=3, value=ket_kepatuhan[bentuk]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ds.row_dimensions[rr].height = 18

ds.freeze_panes = "A4"

# ---------- Sheet 3: Perbandingan Bentuk Usaha ----------
pb = wb.create_sheet("Perbandingan Bentuk Usaha")
pb.sheet_properties.pageSetUpPr.fitToPage = True
pb.page_setup.orientation = "landscape"; pb.page_setup.paperSize = pb.PAPERSIZE_A4
pb.page_setup.fitToWidth = 1; pb.page_setup.fitToHeight = 1
pb.print_title_rows = "1:5"
widths = {"A": 16, "B": 10, "C": 18, "D": 18, "E": 20, "F": 18, "G": 16, "H": 20, "I": 18, "J": 20}
for col, w in widths.items():
    pb.column_dimensions[col].width = w

judul_sheet(pb, "Perbandingan Bentuk Usaha — PT, CV, atau Perorangan?",
            "X-22  •  Perencanaan Bentuk Usaha  •  Pemberi: Bu Olla", 10)

judul_blok(pb, 4, "Blok 1 — Perhitungan Pajak dan Total Beban", 10)
header_row(pb, 5, ["Bentuk Usaha", "Tahun", "Laba (Rp)", "Omzet (Rp)",
                   "Pajak Progresif / Flat (Rp)", "Pajak UMKM Final (Rp)",
                   "Keterangan UMKM", "Pajak yang Dipilih (Rp)",
                   "Biaya Kepatuhan (Rp)", "Total Beban (Rp)"])
baris_data = {}
rr = 6
for bentuk, kepatuhan in BENTUK:
    for tahun, laba, omzet, _ket in TAHUN:
        baris_data[(bentuk, tahun)] = rr
        fill = PatternFill("solid", fgColor=CREAM) if (rr % 2 == 0) else PatternFill("solid", fgColor=WHITE)
        sel_isi(pb, rr, 1, bentuk).fill = fill
        sel_isi(pb, rr, 2, tahun).fill = fill
        sel_isi(pb, rr, 3, laba).fill = fill
        sel_isi(pb, rr, 4, omzet).fill = fill
        for col in (5, 6, 7, 8, 10):
            sel_kuning(pb, rr, col)
        sel_isi(pb, rr, 9, kepatuhan).fill = fill
        pb.row_dimensions[rr].height = 18
        rr += 1

judul_blok(pb, 16, "Blok 2 — Rekomendasi", 10)
header_row(pb, 17, ["Tahun", "Bentuk Termurah", "Total Beban Termurah (Rp)",
                    "Selisih dengan Bentuk Termahal (Rp)"])
for i, (tahun, _laba, _omzet, _ket) in enumerate(TAHUN):
    rr = 18 + i
    fill = PatternFill("solid", fgColor=CREAM) if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    sel_isi(pb, rr, 1, tahun).fill = fill
    for col in (2, 3, 4):
        sel_kuning(pb, rr, col)
    pb.row_dimensions[rr].height = 18

rr = 22
pb.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
c = pb.cell(row=rr, column=1, value="Tahun Rekomendasi Berubah")
c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center")
sel_kuning(pb, rr, 4)
pb.row_dimensions[rr].height = 18

pb.freeze_panes = "A6"

wb.save(OUT)
print("Saved:", OUT)
print("Rekomendasi:", rekomendasi, "| Tahun berubah:", tahun_berubah)
