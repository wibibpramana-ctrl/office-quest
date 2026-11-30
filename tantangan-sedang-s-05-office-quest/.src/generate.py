#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-05 Office Quest (xlsx).

Pola + palet Forest Cream sama seperti M-02/M-03/M-04. Generator ini juga
menulis meta.json dari data yang sama (satu sumber kebenaran, pola
M-09/M-13/M-14); verifikasi jawaban tetap dihitung ulang dari file .xlsx
secara independen (lihat laporan verifikasi).

Pilihan satuan % Realisasi: pemain menulis rumus =C5/B5 (desimal) dan sel
sudah diformat persen ("0%"), jadi 0,87 tampil sebagai 87%. Jawaban harapan
di meta.json memakai satuan yang sama (desimal: 0.87, 1.12, 1.0, ...).
Status memakai =IF(E5>1,"Lewat Anggaran","Aman") karena 1 = 100%.
"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-05-office-quest.xlsx")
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

# (divisi, anggaran, persen_bulat) — realisasi = anggaran * persen // 100.
# Anggaran kelipatan 1.000.000 supaya realisasi selalu kelipatan 10.000
# dan persennya bulat. Tiga divisi lewat anggaran, satu tepat 100% (SDM).
DATA = [
    ("Operasional", 20_000_000, 87),
    ("Marketing", 15_000_000, 112),
    ("SDM", 10_000_000, 100),
    ("IT", 25_000_000, 96),
    ("Produksi", 50_000_000, 104),
    ("Keuangan", 8_000_000, 75),
    ("Logistik", 12_000_000, 125),
    ("Umum", 5_000_000, 92),
]

rows = []
for divisi, anggaran, persen in DATA:
    realisasi = anggaran * persen // 100
    assert anggaran * persen % 100 == 0, (divisi, anggaran, persen)
    assert realisasi % 10_000 == 0, (divisi, realisasi)
    selisih = realisasi - anggaran
    persen_desimal = persen / 100
    status = "Lewat Anggaran" if persen_desimal > 1 else "Aman"
    rows.append({
        "divisi": divisi, "anggaran": anggaran, "realisasi": realisasi,
        "selisih": selisih, "persen_realisasi": persen_desimal,
        "status": status,
    })
assert sum(1 for r in rows if r["status"] == "Lewat Anggaran") == 3
assert sum(1 for r in rows if r["realisasi"] == r["anggaran"]) == 1

wb = Workbook()
wb.properties.title = "Tantangan Sedang S-05 Office Quest"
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
c = ws["A1"]; c.value = "S-05 — Anggaran vs Realisasi"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-05"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Keuangan & Anggaran"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Gabungan selisih, persen, dan penandaan."),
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
c = ws.cell(row=r, column=1, value="Tiap divisi punya anggaran dan realisasi pengeluaran. Pak Bima ingin tahu divisi mana yang melewati anggaran.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cAnggaran\u201d. Di sana ada 8 divisi dengan Anggaran dan Realisasi pengeluaran.",
    "2.  Di kolom \u201cSelisih\u201d (sel kuning), isi tiap baris dengan Realisasi dikurangi Anggaran \u2014 contoh untuk baris 5: =C5-B5. Selisih boleh minus: minus berarti divisi itu masih di bawah anggaran.",
    "3.  Di kolom \u201c% Realisasi\u201d (sel kuning), isi tiap baris dengan Realisasi dibagi Anggaran \u2014 contoh untuk baris 5: =C5/B5. Selnya sudah diformat persen, jadi 0,87 tampil sebagai 87%.",
    "4.  Di kolom \u201cStatus\u201d (sel kuning), isi tiap baris dengan IF \u2014 contoh untuk baris 5: =IF(E5>1,\"Lewat Anggaran\",\"Aman\"). Nilai di atas 1 (100%) berarti lewat anggaran.",
    "5.  Perhatian: divisi yang Realisasinya PERSIS sama dengan Anggarannya (100%) statusnya \u201cAman\u201d \u2014 \u201cdi atas 100%\u201d berarti lebih dari 100%, bukan sama dengan.",
    "6.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah kolom Selisih, % Realisasi, dan Status \u2014 selisih harus sama dengan Realisasi dikurangi Anggaran; % Realisasi harus sama dengan Realisasi dibagi Anggaran; Status \u201cLewat Anggaran\u201d hanya bila % di atas 100% (di atas 1), divisi yang tepat 100% tetap \u201cAman\u201d.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Anggaran ----------
ds = wb.create_sheet("Anggaran")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [22, 18, 18, 18, 14, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:F1")
c = ds["A1"]; c.value = "Anggaran vs Realisasi — 8 Divisi"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:F2")
c = ds["A2"]; c.value = "S-05  •  Anggaran vs Realisasi  •  Pemberi: Pak Bima"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:F3")
c = ds["A3"]; c.value = "Isi kolom Selisih, % Realisasi, dan Status (kuning). Selisih boleh minus; 100% tepat tetap \u201cAman\u201d."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Divisi", "Anggaran (Rp)", "Realisasi (Rp)", "Selisih (Rp)", "% Realisasi", "Status"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(rows)
for idx, row in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=row["divisi"]); c.font = body_font; c.fill = fill; c.border = border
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

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:F{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-05",
    "sheets": ["Instruksi", "Anggaran"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-05-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-05",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-05 Office Quest",
    "type": "spreadsheet",
    "divisi_harapan": rows,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, sort_keys=True, separators=(",", ":"))

print(f"Rows: {len(rows)} divisi, baris {first}..{last}")
for row in rows:
    print(f"  {row['divisi']}: {row['anggaran']:,} -> {row['realisasi']:,} | selisih {row['selisih']:+,} | {row['persen_realisasi']:.0%} | {row['status']}")
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
