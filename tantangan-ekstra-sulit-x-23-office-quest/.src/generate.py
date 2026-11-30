#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-23 Office Quest (xlsx).

Investigasi Mark-Up Proyek Konstruksi — pasangan investigasi X-01, tapi di
dunia proyek konstruksi. Pola batch M-02/M-03/M-04 (palet Forest Cream,
subjudul "Status: DRAFT", 0 rumus terisi; pemain menulis rumusnya sendiri).
Generator sekaligus menulis meta.json (satu sumber kebenaran, dari data yang
sama).

ATURAN KONSTRUKSI (didokumentasikan supaya pemeriksa bisa membangun ulang):
- 150 item pekerjaan, 5 kelompok x 30: Struktur (STR), Arsitektur (ARS),
  M&E (ME), Finishing (FIN), Eksterior (EXT). Kode item = PREFIX-NN, jadi
  kelompok terbaca dari kodenya; tabel Data tidak punya kolom Kelompok.
- Semua harga kelipatan Rp20.000 dan semua volume bilangan bulat.
- Harga Satuan Dibayar = Harga Satuan RAB (harga kontrak).
- Volume RAB = Volume Opname untuk semua item kecuali Fiktif (di sana
  Volume RAB = Volume Dibayar: direncanakan dan dibayar, tapi tidak ada
  di lapangan).
- TEMUAN YANG DITANAM (46 dari 150 item; sisanya 104 BERSIH):
  * Mark-Up Harga (20): Harga RAB 10-30% di atas Harga Pasar (rotasi
    10/15/20/25/30%), Volume Dibayar = Volume Opname.
  * Volume Digembungkan (15): Volume Dibayar = Opname + delta, delta =
    max(1, round(Opname x q)), q rotasi 10/15/20%; Harga RAB = Harga Pasar.
  * Fiktif (5): Volume Dibayar > 0, Volume Opname = 0; Harga RAB =
    Harga Pasar.
  * Keduanya (6): Mark-Up Harga DAN Volume Digembungkan sekaligus.
  * Bersih (104): Harga RAB = Harga Pasar DAN Volume Dibayar = Opname.
- RUMUS KELEBIHAN BAYAR PER ITEM:
  * Fiktif (Opname = 0): Kelebihan = Jumlah Dibayar
    (= Volume Dibayar x Harga Dibayar).
  * Selain itu: Kelebihan = Efek Harga + Efek Volume, dengan
    Efek Harga  = (Harga Dibayar - Harga Pasar) x Volume Dibayar,
    Efek Volume = (Volume Dibayar - Volume Opname) x Harga Pasar.
  * Bukti: Efek Harga + Efek Volume
    = Jumlah Dibayar - Volume Opname x Harga Pasar (jumlah yang
    seharusnya dibayar). Rumus umum ini juga benar untuk Fiktif
    (Opname = 0 -> hasilnya = Jumlah Dibayar), tapi contoh rumus di
    Instruksi memakai IF supaya logikanya eksplisit.
- Jumlah Dibayar per item = Volume Dibayar x Harga RAB (Harga Dibayar
  = Harga RAB). Di Blok Per Item sheet Investigasi, Jumlah Dibayar adalah
  SEL JAWABAN (kuning) — pemain menghitungnya; contohnya =F7*C7.
- Rekap: per kategori Jumlah Item (COUNTIF), Total Kelebihan Bayar
  (SUMIF atas kolom Kelebihan Bayar), Total Dibayar (SUMIF atas kolom
  Jumlah Dibayar); lalu Total Keseluruhan (SUM) dan Kelebihan Bayar %
  = Total Kelebihan / Total Dibayar (disimpan di meta dibulatkan 4
  desimal, pola X-14/X-20).
- Asersi di bawah gagal keras bila syarat desain dilanggar.
"""
import json
import os
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-23-office-quest.xlsx")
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
money_fmt = "#,##0"
pct_fmt = "0.00%"
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left_mid = Alignment(horizontal="left", vertical="center", wrap_text=True)
right_mid = Alignment(horizontal="right", vertical="center")

# ---------------- Data item: (uraian, satuan, volume_opname, harga_pasar) ----
# Semua harga kelipatan Rp20.000; semua volume bilangan bulat.
STR = [
    ("Galian tanah pondasi", "m3", 120, 80000),
    ("Urugan tanah kembali", "m3", 80, 60000),
    ("Pasangan batu kali pondasi", "m3", 60, 900000),
    ("Beton K-225 footplat", "m3", 45, 1200000),
    ("Beton K-300 kolom", "m3", 60, 1400000),
    ("Beton K-300 balok", "m3", 75, 1400000),
    ("Beton K-250 pelat lantai", "m3", 90, 1300000),
    ("Beton K-225 sloof", "m3", 40, 1200000),
    ("Pembesian ulir D13", "kg", 12500, 20000),
    ("Pembesian polos D10", "kg", 8200, 20000),
    ("Pembesian wiremesh M8", "m2", 600, 120000),
    ("Bekisting kolom", "m2", 480, 180000),
    ("Bekisting balok", "m2", 520, 180000),
    ("Bekisting pelat", "m2", 750, 160000),
    ("Lantai kerja / lean concrete", "m3", 25, 900000),
    ("Tiang pancang beton", "m'", 240, 400000),
    ("Pile cap beton", "m3", 35, 1300000),
    ("Bore pile dia 40 cm", "m'", 180, 600000),
    ("Waterproofing membran", "m2", 300, 200000),
    ("Cor dak beton", "m3", 55, 1300000),
    ("Tangga beton", "m3", 12, 1400000),
    ("Kolom praktis 15x15", "m'", 320, 120000),
    ("Ring balok", "m'", 280, 120000),
    ("Plat injakan tangga", "m2", 40, 400000),
    ("Dinding penahan tanah", "m3", 48, 1100000),
    ("Pasir urug bawah pondasi", "m3", 70, 200000),
    ("Batu pecah 2/3", "m3", 65, 400000),
    ("Cor beton readymix K-350", "m3", 110, 1500000),
    ("Grouting kolom", "m3", 8, 800000),
    ("Pasangan batu bata pondasi", "m3", 55, 800000),
]
ARS = [
    ("Dinding bata merah 1/2 bata", "m2", 850, 120000),
    ("Dinding bata ringan (hebel)", "m2", 720, 140000),
    ("Plesteran dinding", "m2", 1500, 60000),
    ("Acian dinding", "m2", 1500, 40000),
    ("Cat dinding interior", "m2", 1200, 40000),
    ("Cat dinding eksterior", "m2", 600, 60000),
    ("Keramik lantai 40x40", "m2", 380, 160000),
    ("Keramik lantai 60x60", "m2", 420, 200000),
    ("Granit lantai 60x60", "m2", 260, 400000),
    ("Plafon gypsum", "m2", 640, 120000),
    ("Plafon PVC", "m2", 180, 100000),
    ("Rangka plafon hollow", "m2", 640, 80000),
    ("Pintu panel kayu", "unit", 24, 1200000),
    ("Pintu aluminium", "unit", 12, 1800000),
    ("Jendela aluminium", "unit", 36, 1000000),
    ("Kusen aluminium", "m'", 240, 200000),
    ("Kaca jendela 5 mm", "m2", 90, 200000),
    ("Atap genteng keramik", "m2", 320, 200000),
    ("Rangka atap baja ringan", "m2", 320, 180000),
    ("Talang air PVC", "m'", 60, 80000),
    ("Lisplang kayu", "m'", 48, 100000),
    ("Kanopi polycarbonate", "m2", 36, 400000),
    ("Partisi gypsum", "m2", 120, 160000),
    ("Wastafel + instalasi", "unit", 8, 1200000),
    ("Closet duduk", "unit", 8, 1600000),
    ("Keran air", "unit", 20, 200000),
    ("Floor drain", "unit", 16, 120000),
    ("Wallpaper dinding", "m2", 150, 100000),
    ("Lantai vinyl", "m2", 200, 180000),
    ("Pintu geser kaca", "unit", 6, 2400000),
]
ME = [
    ("Instalasi titik lampu", "titik", 120, 200000),
    ("Instalasi stop kontak", "titik", 80, 200000),
    ("Kabel NYM 3x2,5 mm", "m'", 600, 40000),
    ("Kabel NYM 3x1,5 mm", "m'", 800, 40000),
    ("MCB 10A", "unit", 24, 120000),
    ("MCB 16A", "unit", 18, 120000),
    ("Panel listrik utama", "unit", 2, 4000000),
    ("Saklar tunggal", "unit", 60, 80000),
    ("Saklar ganda", "unit", 40, 100000),
    ("Lampu LED downlight", "unit", 90, 200000),
    ("Lampu LED panel", "unit", 30, 300000),
    ("Pipa air bersih PVC 3/4\"", "m'", 240, 60000),
    ("Pipa air kotor PVC 4\"", "m'", 180, 100000),
    ("Pipa PPR 1\"", "m'", 120, 120000),
    ("Pompa air jet pump", "unit", 2, 2400000),
    ("Tandon air 1000 L", "unit", 2, 1800000),
    ("AC split 1 PK", "unit", 10, 3600000),
    ("AC split 2 PK", "unit", 4, 5000000),
    ("Pipa AC + drain", "m'", 90, 120000),
    ("Exhaust fan", "unit", 8, 400000),
    ("Instalasi CCTV", "titik", 16, 300000),
    ("Kamera CCTV dome", "unit", 12, 1000000),
    ("DVR 8 channel", "unit", 2, 2400000),
    ("Instalasi interkom", "titik", 10, 400000),
    ("Grounding rod", "unit", 6, 300000),
    ("Penangkal petir", "unit", 2, 2000000),
    ("Septic tank bio", "unit", 2, 3000000),
    ("Sumur resapan", "unit", 3, 1400000),
    ("Fire alarm detector", "unit", 20, 400000),
    ("Instalasi hydrant", "titik", 6, 600000),
]
FIN = [
    ("Pengecatan kusen kayu", "m2", 120, 60000),
    ("Vernis pintu kayu", "m2", 90, 80000),
    ("Lantai parket", "m2", 150, 400000),
    ("Keramik dinding kamar mandi", "m2", 110, 200000),
    ("Kitchen set atas", "m'", 12, 1800000),
    ("Kitchen set bawah", "m'", 12, 2000000),
    ("Meja dapur granit", "m'", 12, 1000000),
    ("Backsplash keramik dapur", "m2", 18, 200000),
    ("Cermin kamar mandi", "unit", 8, 400000),
    ("Shower set", "unit", 8, 600000),
    ("Gantungan handuk", "unit", 12, 120000),
    ("Rak handuk", "unit", 8, 200000),
    ("Handle pintu", "unit", 36, 100000),
    ("Engsel pintu", "unit", 72, 40000),
    ("Kunci pintu", "unit", 36, 200000),
    ("Grendel jendela", "unit", 36, 60000),
    ("Teralis jendela", "m2", 60, 300000),
    ("Kanopi besi hollow", "m2", 24, 400000),
    ("Pagar besi", "m2", 80, 400000),
    ("Pintu gerbang besi", "unit", 2, 3000000),
    ("Roster ventilasi", "m2", 24, 160000),
    ("Skirting lantai", "m'", 320, 40000),
    ("List plafon", "m'", 280, 40000),
    ("Ornamen gypsum", "m2", 40, 200000),
    ("Cat duco pintu", "m2", 90, 100000),
    ("Pelapis HPL meja", "m2", 30, 300000),
    ("Meja kerja kayu", "unit", 10, 1200000),
    ("Lemari pakaian built-in", "m'", 24, 1600000),
    ("Gorden + rel", "m2", 80, 120000),
    ("Karpet lantai", "m2", 120, 200000),
]
EXT = [
    ("Paving block K-300", "m2", 400, 120000),
    ("Kanstin beton", "m'", 180, 100000),
    ("Saluran drainase U-ditch", "m'", 120, 300000),
    ("Tutup U-ditch", "m'", 120, 120000),
    ("Bak kontrol", "unit", 10, 600000),
    ("Lampu taman", "unit", 16, 400000),
    ("Tiang lampu jalan", "unit", 6, 1200000),
    ("Pagar keliling bata", "m'", 160, 200000),
    ("Pintu pagar utama", "unit", 2, 3600000),
    ("Carport beton", "m2", 60, 400000),
    ("Taman rumput", "m2", 200, 60000),
    ("Tanaman hias", "unit", 40, 100000),
    ("Pot tanaman", "unit", 24, 120000),
    ("Kolam ikan kecil", "m2", 12, 800000),
    ("Jalan beton cor", "m2", 150, 300000),
    ("Marka jalan", "m'", 80, 40000),
    ("Rambu lalu lintas", "unit", 8, 300000),
    ("Tangga eksterior", "m'", 24, 200000),
    ("Ramp disabilitas", "m2", 20, 400000),
    ("Gazebo kayu", "unit", 2, 4000000),
    ("Bangku taman", "unit", 8, 600000),
    ("Tempat sampah taman", "unit", 10, 200000),
    ("Pipa drainase 6\"", "m'", 90, 120000),
    ("Sumur bor", "m'", 40, 400000),
    ("Menara air", "unit", 1, 5000000),
    ("Cat pagar", "m2", 200, 40000),
    ("Plester pagar", "m2", 200, 60000),
    ("Lampu sorot", "unit", 12, 300000),
    ("CCTV luar ruangan", "unit", 6, 1200000),
    ("Papan nama proyek", "unit", 2, 800000),
]

GROUPS = [("STR", STR), ("ARS", ARS), ("ME", ME), ("FIN", FIN), ("EXT", EXT)]

# Temuan yang ditanam, per kode item.
MARKUP = ["STR-04", "STR-09", "STR-18", "STR-28", "ARS-03", "ARS-08", "ARS-12",
          "ARS-18", "ARS-25", "ME-03", "ME-07", "ME-10", "ME-17", "ME-22",
          "FIN-03", "FIN-07", "FIN-13", "FIN-17", "EXT-03", "EXT-07"]
VOLUME = ["STR-06", "STR-14", "STR-22", "ARS-07", "ARS-14", "ARS-24", "ME-05",
          "ME-14", "ME-20", "ME-29", "FIN-04", "FIN-11", "FIN-22", "EXT-05",
          "EXT-23"]
FIKTIF = ["STR-11", "ARS-11", "ME-12", "FIN-18", "EXT-22"]
KEDUANYA = ["STR-03", "ARS-01", "ARS-30", "ME-25", "FIN-09", "EXT-27"]
P_MARKUP = [Fraction(10, 100), Fraction(15, 100), Fraction(20, 100),
            Fraction(25, 100), Fraction(30, 100)]
Q_VOLUME = [Fraction(10, 100), Fraction(15, 100), Fraction(20, 100)]

KATEGORI = ["Mark-Up Harga", "Volume Digembungkan", "Fiktif", "Keduanya", "Tidak Ada"]

# ---------------- Bangun 150 item ----------------
items = []
for prefix, daftar in GROUPS:
    for i, (uraian, satuan, volume, harga_pasar) in enumerate(daftar, 1):
        kode = f"{prefix}-{i:02d}"
        items.append({"kode": kode, "uraian": uraian, "satuan": satuan,
                      "volume": volume, "harga_pasar": harga_pasar})

assert len(items) == 150, f"jumlah item {len(items)} != 150"
assert len({it["kode"] for it in items}) == 150, "kode item duplikat"
assert all(it["harga_pasar"] % 20000 == 0 for it in items), "harga pasar bukan kelipatan 20.000"
assert not (set(MARKUP) & set(VOLUME) & set(FIKTIF) & set(KEDUANYA)), "kode temuan tumpang tindih"
assert len(set(MARKUP) | set(VOLUME) | set(FIKTIF) | set(KEDUANYA)) == len(MARKUP) + len(VOLUME) + len(FIKTIF) + len(KEDUANYA), "kode temuan tumpang tindih"
assert len(MARKUP) == 20 and len(VOLUME) == 15 and len(FIKTIF) == 5 and len(KEDUANYA) == 6, "jumlah temuan berubah"

for it in items:
    kode = it["kode"]
    pasar = Fraction(it["harga_pasar"])
    vol = it["volume"]
    if kode in FIKTIF:
        it["kategori"] = "Fiktif"
        it["volume_opname"] = 0
        it["volume_dibayar"] = vol
        it["volume_rab"] = vol
        it["harga_rab"] = it["harga_pasar"]
    elif kode in KEDUANYA:
        p = P_MARKUP[KEDUANYA.index(kode) % len(P_MARKUP)]
        q = Q_VOLUME[KEDUANYA.index(kode) % len(Q_VOLUME)]
        it["kategori"] = "Keduanya"
        it["volume_opname"] = vol
        it["volume_dibayar"] = vol + max(1, round(vol * q))
        it["volume_rab"] = vol
        it["harga_rab"] = int(pasar * (1 + p))
    elif kode in MARKUP:
        p = P_MARKUP[MARKUP.index(kode) % len(P_MARKUP)]
        it["kategori"] = "Mark-Up Harga"
        it["volume_opname"] = vol
        it["volume_dibayar"] = vol
        it["volume_rab"] = vol
        it["harga_rab"] = int(pasar * (1 + p))
    elif kode in VOLUME:
        q = Q_VOLUME[VOLUME.index(kode) % len(Q_VOLUME)]
        it["kategori"] = "Volume Digembungkan"
        it["volume_opname"] = vol
        it["volume_dibayar"] = vol + max(1, round(vol * q))
        it["volume_rab"] = vol
        it["harga_rab"] = it["harga_pasar"]
    else:
        it["kategori"] = "Tidak Ada"
        it["volume_opname"] = vol
        it["volume_dibayar"] = vol
        it["volume_rab"] = vol
        it["harga_rab"] = it["harga_pasar"]
    it["harga_dibayar"] = it["harga_rab"]
    it["selisih_harga"] = it["harga_rab"] - it["harga_pasar"]
    it["selisih_volume"] = it["volume_dibayar"] - it["volume_opname"]
    it["jumlah_dibayar"] = it["volume_dibayar"] * it["harga_dibayar"]
    if it["kategori"] == "Fiktif":
        it["kelebihan_bayar"] = it["jumlah_dibayar"]
    else:
        efek_harga = (it["harga_dibayar"] - it["harga_pasar"]) * it["volume_dibayar"]
        efek_volume = (it["volume_dibayar"] - it["volume_opname"]) * it["harga_pasar"]
        it["kelebihan_bayar"] = efek_harga + efek_volume
        # Bukti: efek harga + efek volume = jumlah dibayar - opname x harga pasar.
        assert it["kelebihan_bayar"] == it["jumlah_dibayar"] - it["volume_opname"] * it["harga_pasar"], \
            f"bukti kelebihan gagal di {kode}"

# ---------------- Asersi desain ----------------
from collections import Counter
hitung_kategori = Counter(it["kategori"] for it in items)
assert hitung_kategori["Fiktif"] == 5, hitung_kategori
assert hitung_kategori["Mark-Up Harga"] == 20, hitung_kategori
assert hitung_kategori["Volume Digembungkan"] == 15, hitung_kategori
assert hitung_kategori["Keduanya"] == 6, hitung_kategori
assert hitung_kategori["Tidak Ada"] == 104, hitung_kategori
assert all(it["kelebihan_bayar"] >= 0 for it in items), "ada kelebihan bayar negatif"
assert all(it["kelebihan_bayar"] == 0 for it in items if it["kategori"] == "Tidak Ada"), "item bersih kelebihan != 0"
assert all(it["harga_rab"] % 1000 == 0 for it in items), "harga RAB bukan kelipatan 1.000"

total_dibayar = sum(it["jumlah_dibayar"] for it in items)
total_kelebihan = sum(it["kelebihan_bayar"] for it in items)
rekap = []
for kat in KATEGORI:
    grup = [it for it in items if it["kategori"] == kat]
    rekap.append({"kategori": kat, "jumlah_item": len(grup),
                  "kelebihan_bayar": sum(it["kelebihan_bayar"] for it in grup),
                  "total_dibayar": sum(it["jumlah_dibayar"] for it in grup)})
assert sum(r["kelebihan_bayar"] for r in rekap) == total_kelebihan, "total per kategori != total kelebihan"
assert sum(r["total_dibayar"] for r in rekap) == total_dibayar, "total per kategori != total dibayar"
assert sum(r["jumlah_item"] for r in rekap) == 150, "jumlah item rekap != 150"
persen_kelebihan = round(float(Fraction(total_kelebihan, total_dibayar)), 4)

# ---------------- Workbook ----------------
wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-23 Office Quest"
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


def section(ws, row, teks, n_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_col)
    c = ws.cell(row=row, column=1, value=teks)
    c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
    c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 22


def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 30


def kuning(ws, row, col, fmt=None):
    c = ws.cell(row=row, column=col)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    if fmt:
        c.number_format = fmt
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
c = ws["A1"]; c.value = "X-23 — Investigasi Mark-Up Proyek Konstruksi"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-23"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Dito"),
    ("Jenis", "Studi Kasus — Audit Proyek"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 90"),
    ("Perkiraan", "Pasangan investigasi X-01, tapi di dunia proyek konstruksi."),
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
c = ws.cell(row=r, column=1, value="Pemilik proyek mencurigai kontraktor menaikkan harga material dan menggelembungkan volume pekerjaan. RAB, realisasi pembayaran, dan opname lapangan sudah ada — tapi ketiganya tidak pernah dibandingkan baris per baris. Dito minta ketiganya dibandingkan: 150 item pekerjaan, satu per satu.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet “Data Proyek”. Di sana ada 150 item pekerjaan (5 kelompok: Struktur, Arsitektur, M&E, Finishing, Eksterior) dengan Volume RAB, Harga Satuan RAB, Volume Dibayar, Harga Satuan Dibayar, Volume Opname, dan Harga Pasar. Harga Satuan Dibayar = Harga Satuan RAB (harga kontrak).", 28),
    ("2.  Isi Blok 1 di sheet “Investigasi Mark-Up”: Selisih Harga = Harga RAB − Harga Pasar — contoh baris 7: =C7-D7; Selisih Volume = Volume Dibayar − Volume Opname — contoh: =F7-G7.", 44),
    ("3.  Tentukan Kategori Temuan tiap item: Opname = 0 tapi Dibayar > 0 → “Fiktif”; Selisih Harga > 0 dan Selisih Volume = 0 → “Mark-Up Harga”; Selisih Volume > 0 dan Selisih Harga = 0 → “Volume Digembungkan”; keduanya > 0 → “Keduanya”; keduanya = 0 → “Tidak Ada” — contoh (baris 7): =IF(G7=0,\"Fiktif\",IF(AND(E7>0,H7>0),\"Keduanya\",IF(E7>0,\"Mark-Up Harga\",IF(H7>0,\"Volume Digembungkan\",\"Tidak Ada\")))).", 44),
    ("4.  Hitung Kelebihan Bayar tiap item: Fiktif = seluruh Jumlah Dibayar; yang lain = (Harga Dibayar − Harga Pasar) × Volume Dibayar + (Volume Dibayar − Volume Opname) × Harga Pasar — contoh (baris 7): =IF(G7=0,K7,(C7-D7)*F7+(F7-G7)*D7). Jumlah Dibayar = Volume Dibayar × Harga RAB — contoh: =F7*C7. Bukti: (Harga Dibayar − Harga Pasar) × Volume Dibayar + (Volume Dibayar − Volume Opname) × Harga Pasar = Jumlah Dibayar − Volume Opname × Harga Pasar.", 44),
    ("5.  Isi Blok 2 — Rekap: Jumlah Item per kategori = COUNTIF atas kolom Kategori — contoh Mark-Up Harga (baris 160): =COUNTIF($I$7:$I$156,$A160); Total Kelebihan Bayar = SUMIF atas kolom Kelebihan Bayar — contoh: =SUMIF($I$7:$I$156,$A160,$J$7:$J$156); Total Dibayar = SUMIF atas kolom Jumlah Dibayar — contoh: =SUMIF($I$7:$I$156,$A160,$K$7:$K$156).", 44),
    ("6.  Hitung Total Keseluruhan (SUM atas 5 kategori) dan Kelebihan Bayar % dari Total Dibayar — contoh: =C165/D165 — dan buktikan total per kategori = total keseluruhan.", 44),
    ("7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 90 = lulus, hadiah 15.000 koin diberikan sekali.", 28),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning — selisih harga dan volume, kategori temuan, kelebihan bayar dan jumlah dibayar tiap item (150 × 5), serta rekap per kategori dan total. Item bersih harus 0 kelebihan bayar dan berkategori “Tidak Ada”.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Proyek ----------
ds = wb.create_sheet("Data Proyek")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:2"
for col, w in zip("ABCDEFGHI", [12, 42, 10, 13, 20, 14, 20, 14, 18]):
    ds.column_dimensions[col].width = w

judul_sheet(ds, "Data Proyek — RAB, Pembayaran, dan Opname Lapangan",
            "X-23  •  Investigasi Mark-Up Proyek Konstruksi  •  Pemberi: Dito", 9)
ds.merge_cells("A3:I3")
c = ds["A3"]; c.value = "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk mengisi sheet “Investigasi Mark-Up”. Harga Satuan Dibayar = Harga Satuan RAB (harga kontrak). Kode item diawali kelompoknya: STR = Struktur, ARS = Arsitektur, ME = M&E, FIN = Finishing, EXT = Eksterior."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

section(ds, 5, "Tabel — RAB, Pembayaran, dan Opname (150 item)", 9)
header_row(ds, 6, ["Kode Item", "Uraian Pekerjaan", "Satuan", "Volume RAB",
                    "Harga Satuan RAB (Rp)", "Volume Dibayar", "Harga Satuan Dibayar (Rp)",
                    "Volume Opname", "Harga Pasar (Rp)"])
for idx, it in enumerate(items):
    rr = 7 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    vals = [it["kode"], it["uraian"], it["satuan"], it["volume_rab"], it["harga_rab"],
            it["volume_dibayar"], it["harga_dibayar"], it["volume_opname"], it["harga_pasar"]]
    for col, v in enumerate(vals, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        if col in (5, 7, 9):
            c.number_format = money_fmt; c.alignment = right_mid
        elif col in (4, 6, 8):
            c.alignment = right_mid
        else:
            c.alignment = left_mid
    ds.row_dimensions[rr].height = 16

ds.merge_cells("A158:I158")
c = ds["A158"]; c.value = "Catatan: Harga Satuan Dibayar = Harga Satuan RAB (harga kontrak). Volume RAB = volume rencana; Volume Opname = volume yang benar-benar ada di lapangan menurut opname. Selisih harga dan volume yang positif selalu merugikan pemilik proyek."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[158].height = 28
ds.freeze_panes = "A7"
ds.auto_filter.ref = "A6:I156"

# ---------- Sheet 3: Investigasi Mark-Up ----------
iv = wb.create_sheet("Investigasi Mark-Up")
iv.sheet_properties.pageSetUpPr.fitToPage = True
iv.page_setup.orientation = "landscape"; iv.page_setup.paperSize = iv.PAPERSIZE_A4
iv.page_setup.fitToWidth = 1; iv.page_setup.fitToHeight = 0
iv.print_title_rows = "1:2"
widths = [12, 42, 19, 18, 18, 15, 15, 16, 21, 20, 20]
for i, w in enumerate(widths, 1):
    iv.column_dimensions[get_column_letter(i)].width = w

judul_sheet(iv, "Investigasi Mark-Up — Per Item dan Rekap",
            "X-23  •  Investigasi Mark-Up Proyek Konstruksi  •  Pemberi: Dito", 11)
iv.merge_cells("A3:K3")
c = iv["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Item bersih harus 0 kelebihan bayar dan berkategori “Tidak Ada”. Total per kategori di Blok 2 harus sama dengan total keseluruhan."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
iv.row_dimensions[3].height = 28

section(iv, 5, "Blok 1 — Per Item (150 item, urutan sama dengan Data Proyek)", 11)
header_row(iv, 6, ["Kode", "Uraian", "Harga RAB (Rp)", "Harga Pasar (Rp)", "Selisih Harga (Rp)",
                    "Volume Dibayar", "Volume Opname", "Selisih Volume", "Kategori Temuan",
                    "Kelebihan Bayar (Rp)", "Jumlah Dibayar (Rp)"])
for idx, it in enumerate(items):
    rr = 7 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    for col, v in ((1, it["kode"]), (2, it["uraian"]), (3, it["harga_rab"]),
                   (4, it["harga_pasar"]), (6, it["volume_dibayar"]), (7, it["volume_opname"])):
        c = iv.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        if col in (3, 4):
            c.number_format = money_fmt; c.alignment = right_mid
        elif col in (6, 7):
            c.alignment = right_mid
        else:
            c.alignment = left_mid
    # Sel jawaban (kuning kosong): E Selisih Harga, H Selisih Volume, I Kategori, J Kelebihan, K Jumlah Dibayar
    kuning(iv, rr, 5, money_fmt)
    kuning(iv, rr, 8)
    kuning(iv, rr, 9)
    kuning(iv, rr, 10, money_fmt)
    kuning(iv, rr, 11, money_fmt)
    iv.row_dimensions[rr].height = 16

iv.freeze_panes = "A7"
iv.auto_filter.ref = "A6:K156"

section(iv, 158, "Blok 2 — Rekap per Kategori", 11)
header_row(iv, 159, ["Kategori", "Jumlah Item", "Total Kelebihan Bayar (Rp)", "Total Dibayar (Rp)"])
iv.merge_cells("E159:K159")
c = iv.cell(row=159, column=5, value="Rekap dihitung dari Blok 1 (COUNTIF / SUMIF).")
c.font = head_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
for col in range(6, 12):
    c = iv.cell(row=159, column=col); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
for i, r_ in enumerate(rekap):
    rr = 160 + i
    a = iv.cell(row=rr, column=1, value=r_["kategori"]); a.font = label_font; a.border = border; a.alignment = left_mid
    kuning(iv, rr, 2)
    kuning(iv, rr, 3, money_fmt)
    kuning(iv, rr, 4, money_fmt)
    for col in range(5, 12):
        c = iv.cell(row=rr, column=col); c.border = border
    iv.row_dimensions[rr].height = 18
# Satu blok catatan gabungan E160:K164 (bukan sel kosong per baris — sel
# kosong "" hilang saat file disimpan lalu dibaca ulang).
iv.merge_cells("E160:K164")
e = iv.cell(row=160, column=5, value="Kelebihan bayar per kategori = SUMIF atas kolom J Blok 1; Total Dibayar = SUMIF atas kolom K Blok 1.")
e.font = body_font; e.alignment = Alignment(vertical="center", wrap_text=True)
# Baris TOTAL (165)
a = iv.cell(row=165, column=1, value="TOTAL KESELURUHAN"); a.font = Font(name="Calibri", size=11, bold=True, color=GREEN_DARK)
a.fill = PatternFill("solid", fgColor=CREAM2); a.border = border; a.alignment = left_mid
kuning(iv, 165, 2)
kuning(iv, 165, 3, money_fmt)
kuning(iv, 165, 4, money_fmt)
iv.merge_cells("E165:K165")
e = iv.cell(row=165, column=5, value="Total = jumlah 5 kategori di atas.")
e.font = body_font; e.border = border; e.alignment = left_mid
for col in range(6, 12):
    c = iv.cell(row=165, column=col); c.border = border
iv.row_dimensions[165].height = 18
# Baris % (166)
iv.merge_cells("A166:B166")
a = iv.cell(row=166, column=1, value="Kelebihan Bayar % dari Total Dibayar"); a.font = label_font
a.fill = PatternFill("solid", fgColor=CREAM2); a.border = border; a.alignment = left_mid
c = iv.cell(row=166, column=2); c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
kuning(iv, 166, 3, pct_fmt)
iv.merge_cells("D166:K166")
d = iv.cell(row=166, column=4, value="Persentase = Total Kelebihan Bayar ÷ Total Dibayar.")
d.font = body_font; d.border = border; d.alignment = left_mid
for col in range(5, 12):
    c = iv.cell(row=166, column=col); c.border = border
iv.row_dimensions[166].height = 18

wb.save(OUT)
print(f"Saved: {OUT}")
print(f"Item: 150; total dibayar Rp{total_dibayar:,}; total kelebihan Rp{total_kelebihan:,} ({persen_kelebihan*100:.2f}%)")
for r_ in rekap:
    print(f"  {r_['kategori']}: {r_['jumlah_item']} item, kelebihan Rp{r_['kelebihan_bayar']:,}, dibayar Rp{r_['total_dibayar']:,}")

# ---------------- meta.json ----------------
item_harapan = [{"kode": it["kode"], "uraian": it["uraian"],
                 "selisih_harga": it["selisih_harga"], "selisih_volume": it["selisih_volume"],
                 "kategori": it["kategori"], "kelebihan_bayar": it["kelebihan_bayar"],
                 "jumlah_dibayar": it["jumlah_dibayar"]} for it in items]
meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "item_harapan": item_harapan,
    "kode_tantangan": "X-23",
    "rekap_harapan": {"kategori": rekap, "persen_kelebihan": persen_kelebihan,
                      "total_dibayar": total_dibayar, "total_item": 150,
                      "total_kelebihan": total_kelebihan},
    "sheets": ["Instruksi", "Data Proyek", "Investigasi Mark-Up"],
    "skor_minimum": 90,
    "slug": "tantangan-ekstra-sulit-x-23-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-23",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-23 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print(f"Saved: {META}")
