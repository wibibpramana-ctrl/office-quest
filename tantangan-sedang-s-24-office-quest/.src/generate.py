#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-24 Office Quest (xlsx)."""
import json
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sedang-s-24-office-quest.xlsx")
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

rng = random.Random(24)

# ---------- Desain data ----------
# Tarif sasaran ongkir per kg (Rp/kg, bilangan bulat) per wilayah — inilah
# jawaban harapan. Semua berbeda; termahal (Medan 14.000) unggul 2.000 dari
# peringkat kedua (Jakarta 12.000). Cara membangunnya: total berat tiap
# wilayah dipaksa bilangan bulat, lalu total ongkir = tarif x total berat
# (kelipatan 1.000), dan ongkir tiap pengiriman dibuat dari tarif wilayah
# +/- selisih acak lalu diperbaiki supaya jumlahnya tepat sama dengan target.
WILAYAH = {
    "Jakarta": {"jumlah": 28, "tarif": 12000},
    "Bandung": {"jumlah": 26, "tarif": 9000},
    "Surabaya": {"jumlah": 26, "tarif": 10000},
    "Medan": {"jumlah": 25, "tarif": 14000},
    "Makassar": {"jumlah": 25, "tarif": 7000},
}
DELTA = [-2000, -1500, -1000, -500, 0, 500, 1000, 1500, 2000]

rows = []  # (wilayah, berat_kg, ongkir_rp)
for wilayah, cfg in WILAYAH.items():
    n = cfg["jumlah"]
    R = cfg["tarif"]
    # Berat: kelipatan 0,5 kg, 1-15 kg.
    berat = [rng.randint(2, 30) / 2 for _ in range(n)]
    # Total berat harus bilangan bulat supaya tarif x total berat kelipatan 1.000.
    if sum(berat) % 1 != 0:
        for i, b in enumerate(berat):
            if b < 15:
                berat[i] = b + 0.5
                break
        else:
            for i, b in enumerate(berat):
                if b > 1:
                    berat[i] = b - 0.5
                    break
    W = sum(berat)
    assert W == int(W), f"total berat {wilayah} bukan bilangan bulat: {W}"
    W = int(W)
    T = R * W
    # Ongkir awal: tarif wilayah +/- selisih acak, dibulatkan ke ribuan,
    # dijaga dalam 10.000-150.000.
    ongkir = []
    for w in berat:
        rate = R + rng.choice(DELTA)
        o = round(rate * w / 1000) * 1000
        o = max(10000, min(150000, o))
        ongkir.append(o)
    # Perbaikan: geser ongkir per 1.000 sampai jumlahnya tepat T.
    sisa = T - sum(ongkir)
    i = 0
    guard = 0
    while sisa != 0:
        guard += 1
        assert guard < 100000, f"perbaikan ongkir {wilayah} tidak konvergen"
        if sisa > 0:
            if ongkir[i] < 150000:
                ongkir[i] += 1000
                sisa -= 1000
        else:
            if ongkir[i] > 10000:
                ongkir[i] -= 1000
                sisa += 1000
        i = (i + 1) % n
    assert sum(ongkir) == T, f"total ongkir {wilayah} {sum(ongkir)} != target {T}"
    assert all(10000 <= o <= 150000 and o % 1000 == 0 for o in ongkir)
    for w, o in zip(berat, ongkir):
        rows.append((wilayah, w, o))

rng.shuffle(rows)
assert len(rows) == 130

# Total harapan dihitung dari data akhir (satu sumber kebenaran, pola S-09).
tot_ongkir = {}
tot_berat = {}
for w, b, o in rows:
    tot_ongkir[w] = tot_ongkir.get(w, 0) + o
    tot_berat[w] = tot_berat.get(w, 0) + b
per_kg = {}
for w in tot_ongkir:
    assert tot_berat[w] == int(tot_berat[w])
    assert tot_ongkir[w] % int(tot_berat[w]) == 0, f"ongkir/kg {w} tidak bulat"
    per_kg[w] = tot_ongkir[w] // int(tot_berat[w])
# Tarif sasaran harus tercapai persis dari data.
for w, cfg in WILAYAH.items():
    assert per_kg[w] == cfg["tarif"], f"ongkir/kg {w} {per_kg[w]} != {cfg['tarif']}"
assert len(set(per_kg.values())) == 5, "ongkir per kg ada yang seri"
nilai_urut = sorted(per_kg.values(), reverse=True)
assert nilai_urut[0] - nilai_urut[1] >= 1000, "termahal tidak unggul >= 1.000"
wilayah_urut = sorted(WILAYAH)  # abjad, netral — urutan Rekap
wilayah_termahal = max(per_kg, key=per_kg.get)
wilayah_termurah = min(per_kg, key=per_kg.get)

wb = Workbook()
wb.properties.title = "Tantangan Sedang S-24 Office Quest"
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
c = ws["A1"]; c.value = "S-24 — Biaya Ongkir per Wilayah"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-24"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Jio"),
    ("Jenis", "Logistik"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 70"),
    ("Perkiraan", "Rata-rata tertimbang \u2014 bukan rata-rata dari rata-rata."),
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
c = ws.cell(row=r, column=1, value="Biaya ongkir ternyata memakan margin. Jio diminta membuktikan wilayah mana yang ongkir rata-ratanya paling mahal per kilogram \u2014 dihitung dari total ongkir dibagi total berat, bukan dari rata-rata tiap pengiriman.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet \u201cPengiriman\u201d. Di sana ada 130 baris pengiriman bulan November 2026 (baris 5 sampai baris 134), dengan kolom No Resi, Wilayah, Berat (kg), dan Ongkir (Rp). Lima wilayah tercampur acak.",
    "2.  Di bawah tabel ada blok \u201cRekap\u201d. Isi sel kuning \u201cTotal Ongkir\u201d untuk tiap wilayah dengan rumus SUMIF \u2014 contoh untuk wilayah pertama: =SUMIF($B$5:$B$134;$A138;$D$5:$D$134). Isi \u201cTotal Berat\u201d dengan SUMIF yang sama pada kolom Berat \u2014 contoh: =SUMIF($B$5:$B$134;$A138;$C$5:$C$134). Salin polanya ke wilayah lain, ganti nama wilayahnya saja.",
    "3.  Isi \u201cOngkir per Kg\u201d dengan pembagian Total Ongkir \u00f7 Total Berat \u2014 contoh untuk wilayah pertama: =B138/C138. Ini rata-rata TERTIMBANG: total dibagi total. JANGAN menghitung rata-rata dari ongkir per kg tiap pengiriman \u2014 hasilnya berbeda.",
    "4.  Isi baris \u201cWilayah Termahal per Kg\u201d dan \u201cWilayah Termurah per Kg\u201d dengan MENULIS nama wilayahnya sebagai teks, bukan rumus. Jangan mengetik angka manual di sel kuning Total Ongkir, Total Berat, dan Ongkir per Kg: angka ketikan tidak membuktikan rumusnya, dan bila datanya berubah angkanya tidak ikut berubah. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 70 = lulus, hadiah 2.500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah blok Rekap \u2014 tiap Total Ongkir dan Total Berat harus sama dengan jumlah kolom Ongkir (Rp) dan Berat (kg) untuk wilayah itu dan ditulis sebagai rumus SUMIF (bukan angka ketikan), tiap Ongkir per Kg harus sama dengan Total Ongkir \u00f7 Total Berat wilayah itu, dan Wilayah Termahal serta Termurah harus nama wilayah dengan ongkir per kg tertinggi dan terendah. Satu baris salah mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Pengiriman ----------
ds = wb.create_sheet("Pengiriman")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [12, 16, 14, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "Pengiriman — November 2026"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "S-24  •  Biaya Ongkir per Wilayah  •  Pemberi: Jio"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Jangan mengubah data pengiriman. Jawaban diisi pada sel kuning di blok Rekap di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["No Resi", "Wilayah", "Berat (kg)", "Ongkir (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(rows)
for idx, (wilayah, berat, ongkir) in enumerate(rows, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=f"RESI-{idx:03d}"); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=2, value=wilayah); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="left")
    c = ds.cell(row=rr, column=3, value=berat); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "0.0"
    c = ds.cell(row=rr, column=4, value=ongkir); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center"); c.number_format = "#,##0"
    ds.row_dimensions[rr].height = 16

# ---------- Blok Rekap (di bawah tabel) ----------
# Baris 135 kosong pemisah, heading 136, header 137, jawaban 138-142,
# jawaban teks 143 (termahal) dan 144 (termurah).
rekap_head_row = last + 2  # 136
ds.merge_cells(start_row=rekap_head_row, start_column=1, end_row=rekap_head_row, end_column=4)
c = ds.cell(row=rekap_head_row, column=1, value="Rekap — Ongkir per Wilayah")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[rekap_head_row].height = 20

rekap_header_row = rekap_head_row + 1  # 137
for i, h in enumerate(["Wilayah", "Total Ongkir (Rp)", "Total Berat (kg)", "Ongkir per Kg (Rp)"], 1):
    c = ds.cell(row=rekap_header_row, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[rekap_header_row].height = 22

rekap_first = rekap_header_row + 1  # 138
for j, wilayah in enumerate(wilayah_urut):
    rr = rekap_first + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=wilayah); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col, fmt in ((2, "#,##0"), (3, "0.0"), (4, "#,##0")):
        b = ds.cell(row=rr, column=col, value=None)
        b.fill = PatternFill("solid", fgColor=YELLOW); b.border = border
        b.number_format = fmt
    ds.row_dimensions[rr].height = 18

# Dua baris jawaban teks (pola S-06: label digabung, jawaban kuning).
for k, label in enumerate(["Wilayah Termahal per Kg", "Wilayah Termurah per Kg"]):
    rr = rekap_first + 5 + k  # 143, 144
    fill = PatternFill("solid", fgColor=CREAM)
    ds.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    a = ds.cell(row=rr, column=1, value=label); a.font = label_font; a.fill = fill; a.border = border
    a.alignment = Alignment(vertical="center")
    for col in (2, 3):
        cc = ds.cell(row=rr, column=col); cc.fill = fill; cc.border = border
    b = ds.cell(row=rr, column=4, value=None); b.fill = PatternFill("solid", fgColor=YELLOW); b.border = border
    ds.row_dimensions[rr].height = 18

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:D{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "kode_tantangan": "S-24",
    "ongkir_per_kg_harapan": [
        {"ongkir_per_kg": per_kg[w], "wilayah": w} for w in wilayah_urut
    ],
    "sheets": ["Instruksi", "Pengiriman"],
    "skor_minimum": 70,
    "slug": "tantangan-sedang-s-24-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-24",
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-24 Office Quest",
    "total_berat_harapan": [
        {"total": int(tot_berat[w]), "wilayah": w} for w in wilayah_urut
    ],
    "total_ongkir_harapan": [
        {"total": tot_ongkir[w], "wilayah": w} for w in wilayah_urut
    ],
    "type": "spreadsheet",
    "wilayah_termahal": wilayah_termahal,
    "wilayah_termurah": wilayah_termurah,
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(rows)} pengiriman, baris {first}..{last}; Rekap baris {rekap_first}..{rekap_first + 4}, teks {rekap_first + 5}..{rekap_first + 6}")
for w in wilayah_urut:
    print(f"  {w}: total ongkir {tot_ongkir[w]}, total berat {int(tot_berat[w])} kg, ongkir/kg {per_kg[w]}")
print("Wilayah termahal:", wilayah_termahal, per_kg[wilayah_termahal])
print("Wilayah termurah:", wilayah_termurah, per_kg[wilayah_termurah])
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
