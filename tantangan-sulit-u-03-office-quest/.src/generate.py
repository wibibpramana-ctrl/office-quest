#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-03 Office Quest (xlsx).

Pola + palet Forest Cream sama seperti M-02/M-03/M-04. Generator ini juga
menulis meta.json dari data yang sama (satu sumber kebenaran, pola
M-09/M-13/M-14/S-05); verifikasi jawaban tetap dihitung ulang dari file
.xlsx secara independen (lihat laporan verifikasi).

Pilihan satuan Serapan: pemain menulis rumus =C5/B5 (desimal) dan sel
sudah diformat persen ("0%"), jadi 0,65 tampil sebagai 65%. Jawaban harapan
di meta.json memakai satuan yang sama (desimal: 0.65, 0.8, 1.0, 1.15).
Status memakai IF bertingkat =IF(E5>1,"Lewat",IF(E5>0.8,"Waspada","Aman")):
tepat 80% masih "Aman", tepat 100% masih "Waspada" — kedua jebakan batas
ada di data (Tahap 2 = 80%, Tahap 3 = 100%).
"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-03-office-quest.xlsx")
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

# (tahap, anggaran, persen_bulat) — realisasi = anggaran * persen // 100.
# Anggaran kelipatan 1.000.000 supaya realisasi selalu bulat dan persennya
# bulat. Tahap 2 tepat 80% (Aman), Tahap 3 tepat 100% (Waspada),
# Tahap 4 115% (Lewat, sisa negatif).
DATA = [
    ("Tahap 1 — Perencanaan", 80_000_000, 65),
    ("Tahap 2 — Pengadaan", 120_000_000, 80),
    ("Tahap 3 — Pelaksanaan", 200_000_000, 100),
    ("Tahap 4 — Penutupan", 50_000_000, 115),
]

rows = []
for tahap, anggaran, persen in DATA:
    realisasi = anggaran * persen // 100
    assert anggaran * persen % 100 == 0, (tahap, anggaran, persen)
    assert anggaran % 1_000_000 == 0 and 50_000_000 <= anggaran <= 200_000_000, (tahap, anggaran)
    sisa = anggaran - realisasi
    serapan = persen / 100
    if serapan > 1:
        status = "Lewat"
    elif serapan > 0.8:
        status = "Waspada"
    else:
        status = "Aman"
    rows.append({
        "tahap": tahap, "anggaran": anggaran, "realisasi": realisasi,
        "sisa": sisa, "serapan": serapan, "status": status,
    })
assert len({r["anggaran"] for r in rows}) == 4, "anggaran harus semua berbeda"
assert [r["status"] for r in rows] == ["Aman", "Aman", "Waspada", "Lewat"]
assert [r["serapan"] for r in rows] == [0.65, 0.8, 1.0, 1.15]
assert rows[3]["sisa"] < 0, "tahap Lewat harus sisa negatif"
sisa_keseluruhan = sum(r["sisa"] for r in rows)
assert sisa_keseluruhan == 44_500_000, sisa_keseluruhan

wb = Workbook()
wb.properties.title = "Tantangan Sulit U-03 Office Quest"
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
c = ws["A1"]; c.value = "U-03 — Anggaran Proyek Bertahap"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-03"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Keuangan & Anggaran"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Satu tabel proyek, tiga lapis hitungan."),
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
c = ws.cell(row=r, column=1, value="Proyek besar kantor berjalan dalam 4 tahap, tiap tahap punya anggaran dan realisasi sendiri. Pak Bima ingin tahu tahap mana yang bocor sebelum proyek selesai.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cAnggaran Proyek\u201d. Di sana ada 4 tahap dengan Anggaran dan Realisasi.",
    "2.  Di kolom \u201cSisa (Rp)\u201d (sel kuning), isi tiap baris dengan Anggaran dikurangi Realisasi \u2014 contoh untuk baris 5: =B5-C5. Sisa boleh minus: minus berarti realisasi sudah melebihi anggaran tahap itu.",
    "3.  Di kolom \u201cSerapan\u201d (sel kuning), isi tiap baris dengan Realisasi dibagi Anggaran \u2014 contoh untuk baris 5: =C5/B5. Selnya sudah diformat persen, jadi 0,65 tampil sebagai 65%.",
    "4.  Di kolom \u201cStatus\u201d (sel kuning), isi tiap baris dengan IF bertingkat \u2014 contoh untuk baris 5: =IF(E5>1,\"Lewat\",IF(E5>0.8,\"Waspada\",\"Aman\")). Serapan di atas 100% berarti \u201cLewat\u201d; di atas 80% sampai 100% berarti \u201cWaspada\u201d; 80% ke bawah berarti \u201cAman\u201d.",
    "5.  Perhatian jebakan batasnya: tahap yang serapannya TEPAT 80% statusnya \u201cAman\u201d \u2014 karena \u201cWaspada\u201d hanya untuk yang di atas 80%. Tahap yang serapannya TEPAT 100% statusnya \u201cWaspada\u201d \u2014 karena \u201cLewat\u201d hanya untuk yang di atas 100%.",
    "6.  Di blok \u201cRekap\u201d di bawah tabel, isi \u201cSisa Dana Keseluruhan Proyek\u201d (sel kuning) dengan =SUM dari kolom Sisa \u2014 contoh: =SUM(D5:D8). Sisa keseluruhan adalah jumlah sisa keempat tahap; satu tahap yang bocor tidak berarti proyek kehabisan dana.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Sisa, Serapan, dan Status tiap tahap serta Sisa Dana Keseluruhan \u2014 Sisa harus sama dengan Anggaran dikurangi Realisasi; Serapan harus sama dengan Realisasi dibagi Anggaran; Status \u201cAman\u201d hanya bila serapan 80% ke bawah, \u201cWaspada\u201d bila di atas 80% sampai 100%, \u201cLewat\u201d bila di atas 100%; Sisa Dana Keseluruhan harus sama dengan jumlah Sisa keempat tahap.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Anggaran Proyek ----------
ds = wb.create_sheet("Anggaran Proyek")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [34, 20, 20, 20, 12, 16]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:F1")
c = ds["A1"]; c.value = "Anggaran Proyek — 4 Tahap"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:F2")
c = ds["A2"]; c.value = "U-03  •  Anggaran Proyek Bertahap  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:F3")
c = ds["A3"]; c.value = "Isi kolom Sisa, Serapan, dan Status (kuning). Sisa boleh minus; tepat 80% tetap \u201cAman\u201d, tepat 100% tetap \u201cWaspada\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Tahap", "Anggaran (Rp)", "Realisasi (Rp)", "Sisa (Rp)", "Serapan", "Status"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=row["tahap"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    for col, v in ((2, row["anggaran"]), (3, row["realisasi"])):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    # Kolom jawaban: kosong, kuning — diisi pemain.
    c = ds.cell(row=rr, column=4, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "#,##0"
    c = ds.cell(row=rr, column=5, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = "0%"
    c = ds.cell(row=rr, column=6, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    ds.row_dimensions[rr].height = 16

# Blok Rekap di bawah tabel (baris 9 pemisah, heading baris 10, jawaban baris 11).
ds.merge_cells("A10:F10")
c = ds["A10"]; c.value = "Rekap — Sisa Dana Keseluruhan Proyek"; c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
c.alignment = Alignment(vertical="center")
ds.row_dimensions[10].height = 22
ds.merge_cells("A11:E11")
c = ds.cell(row=11, column=1, value="Sisa Dana Keseluruhan Proyek"); c.font = label_font
c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center"); c.border = border
c = ds.cell(row=11, column=6, value=None); c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
c.number_format = "#,##0"
ds.row_dimensions[11].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:F{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-03",
    "sheets": ["Instruksi", "Anggaran Proyek"],
    "skor_minimum": 70,
    "slug": "tantangan-sulit-u-03-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-03",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-03 Office Quest",
    "type": "spreadsheet",
    "tahap_harapan": rows,
    "sisa_dana_keseluruhan": sisa_keseluruhan,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, separators=(",", ":"))

print(f"Rows: {len(rows)} tahap, baris {first}..{last}")
for row in rows:
    print(f"  {row['tahap']}: {row['anggaran']:,} -> {row['realisasi']:,} | sisa {row['sisa']:+,} | serapan {row['serapan']:.0%} | {row['status']}")
print(f"Sisa dana keseluruhan: {sisa_keseluruhan:,}")
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
