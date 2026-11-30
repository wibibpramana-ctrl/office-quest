#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-18 Office Quest (xlsx)."""
import datetime
import json
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-18-office-quest.xlsx")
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

# ---------- Jadwal: 9 karyawan x 30 hari (1-30 November 2026) ----------
KARYAWAN = [
    "Rudi Hartono", "Sinta Wijaya", "Agus Prasetyo", "Lina Marlina",
    "Dedi Saputra", "Ratna Sari", "Hana Wijayanti", "Fitri Rahmawati",
    "Bambang Wijaya",
]
# Target shift malam per karyawan — semua berbeda; terbanyak unggul 2 dari kedua.
TARGET_MALAM = [10, 8, 7, 6, 5, 4, 3, 2, 1]
# Hari tidak bekerja per karyawan (indeks 0 = 1 November), 4 hari tiap orang.
# Disusun supaya jumlah shift libur (yang dikerjakan di hari libur) bervariasi:
# Rudi/Sinta/Bambang 0 hari libur yang tidak dikerjakan, Agus/Ratna/Hana 1,
# Lina/Dedi/Fitri 2.
LIBUR_KERJA = [
    {3, 11, 19, 27},
    {1, 12, 20, 25},
    {5, 13, 23, 28},
    {0, 16, 24, 28},
    {7, 15, 21, 26},
    {9, 17, 25, 29},
    {2, 10, 18, 28},
    {4, 14, 21, 27},
    {6, 13, 19, 24},
]

# Hari libur: semua hari Minggu + 10 November 2026 (Hari Pahlawan).
TANGGAL = [datetime.date(2026, 11, d) for d in range(1, 31)]
HARI_LIBUR = {i for i, t in enumerate(TANGGAL) if t.weekday() == 6} | {9}
assert HARI_LIBUR == {0, 7, 9, 14, 21, 28}, HARI_LIBUR  # 1, 8, 10, 15, 22, 29 Nov
assert all(len(s) == 4 and all(0 <= d < 30 for d in s) for s in LIBUR_KERJA)


def bangun_jadwal(seed):
    """Susun shift[e][d]; 'Libur' = tidak bekerja hari itu.

    Satu shift Malam dijamin ada tiap hari (minimarket buka 24 jam): tiap hari
    mendapat satu malam dasar untuk karyawan yang masih butuh malam, lalu
    sisanya ditambah sampai target tiap karyawan tercapai.
    """
    rng = random.Random(seed)
    shift = [["Libur" if d in LIBUR_KERJA[e] else None for d in range(30)]
             for e in range(9)]
    perlu = TARGET_MALAM[:]
    for d in range(30):
        cand = [e for e in range(9) if shift[e][d] is None and perlu[e] > 0]
        assert cand, f"hari {d + 1}: tidak ada karyawan yang bisa shift malam"
        e = max(cand, key=lambda x: (perlu[x], -x))
        shift[e][d] = "Malam"
        perlu[e] -= 1
    for e in range(9):
        kerja = [d for d in range(30) if shift[e][d] is None]
        assert len(kerja) >= perlu[e], f"{KARYAWAN[e]}: sisa hari kerja kurang"
        for d in rng.sample(kerja, perlu[e]):
            shift[e][d] = "Malam"
        perlu[e] = 0
    for e in range(9):
        sisa = [d for d in range(30) if shift[e][d] is None]
        rng.shuffle(sisa)
        for i, d in enumerate(sisa):
            shift[e][d] = "Pagi" if i < len(sisa) // 2 else "Siang"
    return shift


def periksa_jadwal(shift):
    """Semua tuntutan draf harus terpenuhi; False bila ada yang gagal."""
    for e in range(9):
        baris = shift[e]
        assert len(baris) == 30
        assert baris.count("Libur") == 4, KARYAWAN[e]
        assert set(baris) <= {"Pagi", "Siang", "Malam", "Libur"}
    malam = [shift[e].count("Malam") for e in range(9)]
    assert malam == TARGET_MALAM, malam
    assert len(set(malam)) == 9, malam
    urut = sorted(malam, reverse=True)
    assert urut[0] - urut[1] >= 2, malam
    for d in range(30):
        hari_ini = {shift[e][d] for e in range(9)}
        if not {"Pagi", "Siang", "Malam"} <= hari_ini:
            return False
    return True


SHIFT = None
SEED_DIPAKAI = None
for seed in range(18, 60):
    calon = bangun_jadwal(seed)
    if periksa_jadwal(calon):
        SHIFT = calon
        SEED_DIPAKAI = seed
        break
assert SHIFT is not None, "tidak ada seed yang memenuhi cakupan harian"

# Hitung rekap dari jadwal yang sudah jadi.
rekap = []
for e, nama in enumerate(KARYAWAN):
    baris = SHIFT[e]
    libur_dikerjakan = sum(
        1 for d in HARI_LIBUR if baris[d] != "Libur")
    rekap.append({
        "nama": nama,
        "shift_pagi": baris.count("Pagi"),
        "shift_siang": baris.count("Siang"),
        "shift_malam": baris.count("Malam"),
        "shift_libur": libur_dikerjakan,
    })
    assert (rekap[-1]["shift_pagi"] + rekap[-1]["shift_siang"]
            + rekap[-1]["shift_malam"] + baris.count("Libur")) == 30
malam_urut = sorted(rekap, key=lambda r: r["shift_malam"], reverse=True)
TERBANYAK = {"nama": malam_urut[0]["nama"], "jumlah": malam_urut[0]["shift_malam"]}
TERSEDIKIT = {"nama": malam_urut[-1]["nama"], "jumlah": malam_urut[-1]["shift_malam"]}
assert TERBANYAK["jumlah"] - malam_urut[1]["shift_malam"] >= 2

wb = Workbook()
wb.properties.title = "Tantangan Sedang S-18 Office Quest"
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
c = ws["A1"]; c.value = "S-18 — Jadwal Shift Minimarket Tiga Shift"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-18"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Absensi & HR"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 70"),
    ("Perkiraan", "COUNTIFS banyak kriteria dalam konteks jadwal nyata."),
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
c = ws.cell(row=r, column=1, value="Sebuah minimarket buka 24 jam dengan 3 shift dan 9 karyawan. Manajernya dituduh tidak adil membagi shift malam dan hari libur. Bu Olla minta jadwal sebulan ini direkap — berapa shift pagi, siang, malam, dan shift di hari libur tiap karyawan — lalu ditandai siapa yang shift malamnya terbanyak dan tersedikit.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet \u201cJadwal Minimarket\u201d. Di sana ada jadwal sebulan (1\u201330 November 2026) untuk 9 karyawan \u2014 270 baris (Nama, Tanggal, Shift \u201cPagi\u201d/\u201cSiang\u201d/\u201cMalam\u201d/\u201cLibur\u201d, Libur? \u201cYa\u201d/\u201cTidak\u201d) \u2014 plus blok \u201cRekap\u201d di bawah tabel yang masih kosong. \u201cLibur\u201d di kolom Shift berarti karyawan itu tidak bekerja hari itu. Kolom \u201cLibur?\u201d berisi \u201cYa\u201d bila tanggalnya hari libur (hari Minggu atau 10 November 2026, Hari Pahlawan) DAN karyawan itu bekerja hari itu; bila ia tidak bekerja, isinya \u201cTidak\u201d.", 56),
    ("2.  Di blok \u201cRekap\u201d, isi tiap kolom dengan rumus COUNTIFS untuk karyawan itu \u2014 contoh Shift Pagi untuk baris pertama Rekap (nama di A278): =COUNTIFS($A$5:$A$274,$A278,$C$5:$C$274,\"Pagi\"). Kolom Shift Siang dan Shift Malam polanya sama, tinggal ganti kata \u201cPagi\u201d menjadi \u201cSiang\u201d atau \u201cMalam\u201d.", 56),
    ("3.  Kolom Shift Libur menghitung hari libur yang DIKERJAKAN karyawan itu \u2014 rumusnya memakai dua kriteria sekaligus: shiftnya bukan \u201cLibur\u201d DAN kolom Libur? berisi \u201cYa\u201d \u2014 contoh: =COUNTIFS($A$5:$A$274,$A278,$C$5:$C$274,\"<>Libur\",$D$5:$D$274,\"Ya\"). Tanpa kriteria \u201c<>Libur\u201d, hari libur yang tidak dikerjakan ikut terhitung.", 56),
    ("4.  Di bawah Rekap, tulis nama karyawan dengan shift malam TERBANYAK dan nama karyawan dengan shift malam TERSEDIKIT (sebagai teks, bukan rumus) di sel kuning.", 28),
    ("5.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.", 28),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok Rekap \u2014 tiap jumlah harus sama dengan hitungan COUNTIFS untuk karyawan itu (Shift Pagi, Shift Siang, Shift Malam, dan Shift Libur); serta dua nama di bawah Rekap \u2014 karyawan dengan shift malam terbanyak dan tersedikit harus tepat. Satu baris salah mengurangi skor; syarat lulus skor \u2265 70.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Jadwal Minimarket ----------
ds = wb.create_sheet("Jadwal Minimarket")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
widths = [24, 14, 12, 12, 14]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:E1")
c = ds["A1"]; c.value = "Jadwal Shift Minimarket — November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:E2")
c = ds["A2"]; c.value = "S-18  •  Jadwal Shift Minimarket Tiga Shift  •  Pemberi: Bu Olla"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:E3")
c = ds["A3"]; c.value = "Isi blok \u201cRekap\u201d di bawah tabel dengan COUNTIFS per karyawan; \u201cLibur\u201d di kolom Shift berarti tidak bekerja hari itu."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Tanggal", "Shift", "Libur?"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

FIRST = 5
row = FIRST
for e, nama in enumerate(KARYAWAN):
    for d, tgl in enumerate(TANGGAL):
        s = SHIFT[e][d]
        libur = "Ya" if (d in HARI_LIBUR and s != "Libur") else "Tidak"
        fill = PatternFill("solid", fgColor=CREAM) if (row % 2 == 1) else PatternFill("solid", fgColor=WHITE)
        c = ds.cell(row=row, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center")
        c = ds.cell(row=row, column=2, value=tgl); c.font = body_font; c.fill = fill; c.border = border
        c.number_format = "dd/mm/yyyy"; c.alignment = Alignment(vertical="center", horizontal="center")
        c = ds.cell(row=row, column=3, value=s); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center")
        c = ds.cell(row=row, column=4, value=libur); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center")
        ds.row_dimensions[row].height = 16
        row += 1
LAST = row - 1  # 274
assert LAST == 274 and row - FIRST == 270

# Blok Rekap: baris 275 kosong pemisah, heading 276, header 277, jawaban 278-286.
ds.merge_cells(start_row=276, start_column=1, end_row=276, end_column=5)
c = ds.cell(row=276, column=1, value="Rekap — Shift per Karyawan")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[276].height = 20
for col, h in enumerate(["Nama", "Shift Pagi", "Shift Siang", "Shift Malam", "Shift Libur"], 1):
    c = ds.cell(row=277, column=col, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[277].height = 22

REKAP_FIRST = 278
for j, rkp in enumerate(rekap):
    rr = REKAP_FIRST + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=rkp["nama"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    # Sel jawaban: kosong, kuning — diisi pemain dengan COUNTIFS.
    for col in (2, 3, 4, 5):
        c = ds.cell(row=rr, column=col, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        c.number_format = "0"; c.alignment = Alignment(vertical="center", horizontal="center")
    ds.row_dimensions[rr].height = 16

# Penanda shift malam: heading 287, jawaban nama 288-289 (teks, sel kuning di E).
ds.merge_cells(start_row=287, start_column=1, end_row=287, end_column=5)
c = ds.cell(row=287, column=1, value="Penanda — Shift Malam Terbanyak dan Tersedikit")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[287].height = 20
for rr, label in ((288, "Karyawan Shift Malam Terbanyak"),
                  (289, "Karyawan Shift Malam Tersedikit")):
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    c = ds.cell(row=rr, column=1, value=label); c.font = body_font; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 5):
        cc = ds.cell(row=rr, column=col); cc.border = border
    c = ds.cell(row=rr, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.alignment = Alignment(vertical="center")
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:D{LAST}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "hari_libur": [TANGGAL[d].isoformat() for d in sorted(HARI_LIBUR)],
    "karyawan_shift_malam_terbanyak": TERBANYAK,
    "karyawan_shift_malam_tersedikit": TERSEDIKIT,
    "kode_tantangan": "S-18",
    "rekap_harapan": rekap,
    "sheets": ["Instruksi", "Jadwal Minimarket"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-18-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-18",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-18 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, indent=2)
    f.write("\n")

print(f"Seed jadwal: {SEED_DIPAKAI}; 270 baris jadwal, baris {FIRST}..{LAST}; Rekap baris {REKAP_FIRST}..{REKAP_FIRST + 8}; penanda baris 288-289")
print("Shift malam per karyawan:", [(r['nama'], r['shift_malam']) for r in rekap])
print("Shift libur per karyawan:", [(r['nama'], r['shift_libur']) for r in rekap])
print("Terbanyak:", TERBANYAK, "| Tersedikit:", TERSEDIKIT)
wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
