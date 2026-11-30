#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-17 Office Quest (xlsx).

Dua sheet: "Instruksi" dan "Shrinkage" (200 SKU supermarket, 5 kategori).
Generator juga menulis meta.json dari data yang sama (satu sumber kebenaran).

Rancangan data (asersi di bawah gagal keras bila dilanggar):
- 5 kategori x 40 SKU = 200 SKU, dikelompokkan per kategori.
- Shrinkage (unit) = Stok Sistem - Stok Fisik - Barang Rusak Tercatat (>= 0).
- Shrinkage (Rp) = Shrinkage (unit) x Harga Satuan.
- % Shrinkage tiap kategori PERSEN BULAT: Makanan Kering 1%, Minuman 2%
  (jebakan batas: tepat 2% -> "Wajar"), Perawatan Diri 3%, Rumah Tangga 4%,
  Makanan Segar 5%. Minimal 2 "Investigasi" dan minimal 2 "Wajar".
- Total Shrinkage tiap kategori BERBEDA.
- Minimal 10 SKU dengan Shrinkage tepat 0; minimal 20 SKU dengan
  Barang Rusak Tercatat > 0.
- Konstruksi kontribusi: tiap kategori punya 20 SKU "rugi" yang
  kontribusinya (kelipatan Rp10.000) dijumlahkan tepat menjadi target;
  20 SKU lainnya Shrinkage = 0.
"""
import json
import math
import os
import random
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-sulit-u-17-office-quest.xlsx")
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

# ---------- Rencana kategori ----------
# (kategori, penjualan_kategori, persen_target)
RENCANA = [
    ("Makanan Kering", 120_000_000, Fraction(1, 100)),
    ("Minuman", 150_000_000, Fraction(2, 100)),
    ("Perawatan Diri", 90_000_000, Fraction(3, 100)),
    ("Rumah Tangga", 80_000_000, Fraction(4, 100)),
    ("Makanan Segar", 100_000_000, Fraction(5, 100)),
]

# 20 pasangan nama per kategori (2 varian tiap produk dasar) = 40 nama.
NAMA = {
    "Makanan Kering": [
        ("Beras 5 kg", "Beras 10 kg"),
        ("Mie Instan Ayam", "Mie Instan Soto"),
        ("Gula Pasir 1 kg", "Gula Pasir 2 kg"),
        ("Tepung Terigu 1 kg", "Tepung Terigu 500 g"),
        ("Minyak Goreng 1 L", "Minyak Goreng 2 L"),
        ("Kecap Manis 275 ml", "Kecap Manis 620 ml"),
        ("Saus Sambal 340 ml", "Saus Sambal 650 ml"),
        ("Biskuit Cokelat", "Biskuit Keju"),
        ("Sereal Cokelat 250 g", "Sereal Madu 250 g"),
        ("Susu Bubuk Cokelat", "Susu Bubuk Vanila"),
        ("Kopi Bubuk 250 g", "Kopi Bubuk 500 g"),
        ("Teh Celup Melati", "Teh Celup Hijau"),
        ("Garam Dapur 500 g", "Garam Dapur 1 kg"),
        ("Mentega 200 g", "Mentega 500 g"),
        ("Cokelat Batang 100 g", "Cokelat Batang 250 g"),
        ("Kerupuk Singkong", "Kerupuk Udang"),
        ("Snack Kentang Original", "Snack Kentang BBQ"),
        ("Roti Tawar Putih", "Roti Tawar Gandum"),
        ("Selai Stroberi", "Selai Cokelat"),
        ("Madu Murni 250 ml", "Madu Murni 500 ml"),
    ],
    "Minuman": [
        ("Air Mineral 600 ml", "Air Mineral 1,5 L"),
        ("Teh Botol Melati", "Teh Botol Lemon"),
        ("Kopi Kaleng", "Kopi Botol"),
        ("Jus Jeruk 1 L", "Jus Apel 1 L"),
        ("Susu UHT Cokelat 1 L", "Susu UHT Full Cream 1 L"),
        ("Soda Cola 330 ml", "Soda Lemon 330 ml"),
        ("Minuman Isotonik 500 ml", "Minuman Isotonik 1 L"),
        ("Yogurt Drink Stroberi", "Yogurt Drink Mangga"),
        ("Susu Kedelai 1 L", "Susu Almond 1 L"),
        ("Air Kelapa 330 ml", "Air Kelapa 1 L"),
        ("Es Teh Manis Botol", "Es Kopi Susu Botol"),
        ("Minuman Cokelat 250 ml", "Minuman Cokelat 1 L"),
        ("Sirup Jeruk 650 ml", "Sirup Melon 650 ml"),
        ("Sari Buah Mangga", "Sari Buah Jambu"),
        ("Minuman Energi 250 ml", "Minuman Energi 500 ml"),
        ("Teh Hijau Botol", "Teh Oolong Botol"),
        ("Kopi Hitam Botol", "Kopi Susu Gula Aren"),
        ("Jus Tomat 1 L", "Jus Wortel 1 L"),
        ("Air Soda Tawar", "Air Soda Rasa"),
        ("Minuman Herbal Jahe", "Minuman Herbal Kunyit"),
    ],
    "Perawatan Diri": [
        ("Sabun Mandi Batang", "Sabun Mandi Cair"),
        ("Sampo Anti Ketombe", "Sampo Pelembap"),
        ("Pasta Gigi Mint", "Pasta Gigi Herbal"),
        ("Sikat Gigi Lembut", "Sikat Gigi Medium"),
        ("Deodoran Roll-on", "Deodoran Spray"),
        ("Pelembap Wajah", "Pelembap Badan"),
        ("Sunscreen SPF 30", "Sunscreen SPF 50"),
        ("Sabun Cuci Muka", "Toner Wajah"),
        ("Tisu Wajah", "Kapas Wajah"),
        ("Handuk Kecil", "Handuk Mandi"),
        ("Pisau Cukur", "Krim Cukur"),
        ("Parfum Pria", "Parfum Wanita"),
        ("Lip Balm", "Lipstik"),
        ("Bedak Tabur", "Bedak Padat"),
        ("Vitamin C Serum", "Serum Wajah"),
        ("Masker Wajah", "Scrub Wajah"),
        ("Minyak Rambut", "Pomade"),
        ("Cat Kuku Merah", "Cat Kuku Pink"),
        ("Obat Kumur", "Benang Gigi"),
        ("Krim Tangan", "Krim Kaki"),
    ],
    "Rumah Tangga": [
        ("Sabun Cuci Piring", "Sabun Cuci Baju"),
        ("Deterjen Bubuk", "Deterjen Cair"),
        ("Pewangi Pakaian", "Pelembut Pakaian"),
        ("Pembersih Lantai", "Pembersih Kaca"),
        ("Spons Cuci Piring", "Sikat Lantai"),
        ("Kantong Sampah Kecil", "Kantong Sampah Besar"),
        ("Tisu Gulung", "Tisu Dapur"),
        ("Lampu LED 5 W", "Lampu LED 10 W"),
        ("Baterai AA", "Baterai AAA"),
        ("Lilin Aromaterapi", "Pengharum Ruangan"),
        ("Sarung Tangan Karet", "Masker Debu"),
        ("Ember Plastik", "Gayung Mandi"),
        ("Sapu Lantai", "Pengki"),
        ("Kain Pel", "Kain Lap"),
        ("Semprotan Nyamuk", "Obat Nyamuk Bakar"),
        ("Perekat Serbaguna", "Selotip"),
        ("Kertas HVS", "Amplop Cokelat"),
        ("Pulpen Hitam", "Pulpen Biru"),
        ("Korek Api", "Lilin Batang"),
        ("Stoples Kaca", "Wadah Plastik"),
    ],
    "Makanan Segar": [
        ("Telur Ayam 1 kg", "Telur Ayam 500 g"),
        ("Ayam Utuh", "Ayam Potong"),
        ("Daging Sapi 500 g", "Daging Sapi 1 kg"),
        ("Ikan Lele", "Ikan Nila"),
        ("Udang Segar 500 g", "Udang Segar 1 kg"),
        ("Susu Segar 1 L", "Susu Segar 500 ml"),
        ("Keju Cheddar", "Keju Mozzarella"),
        ("Yogurt Plain", "Yogurt Stroberi"),
        ("Tahu Putih", "Tempe"),
        ("Sayur Bayam", "Sayur Kangkung"),
        ("Wortel 1 kg", "Kentang 1 kg"),
        ("Tomat 1 kg", "Cabai Merah 250 g"),
        ("Bawang Merah 500 g", "Bawang Putih 500 g"),
        ("Apel Fuji", "Apel Malang"),
        ("Pisang Cavendish", "Pisang Raja"),
        ("Jeruk Manis", "Jeruk Bali"),
        ("Mangga Harum Manis", "Mangga Gedong"),
        ("Anggur Merah", "Anggur Hijau"),
        ("Semangka", "Melon"),
        ("Roti Segar", "Kue Basah"),
    ],
}

# Rentang harga satuan (kelipatan 500) untuk SKU tanpa shrinkage.
HARGA_RANGE = {
    "Makanan Kering": (5_000, 50_000),
    "Minuman": (3_000, 25_000),
    "Perawatan Diri": (5_000, 60_000),
    "Rumah Tangga": (3_000, 40_000),
    "Makanan Segar": (5_000, 60_000),
}

RNG = random.Random(1717)
SKU_PER_KAT = 40
LOSS_PER_KAT = 20


def komposisi(total_unit, n, rng, maks=50):
    """Bagi total_unit (satuan Rp10.000) menjadi n bagian positif, tiap <= maks."""
    bobot = [rng.randint(1, 10) for _ in range(n)]
    total_bobot = sum(bobot)
    parts = [max(1, (total_unit * w) // total_bobot) for w in bobot]
    selisih = total_unit - sum(parts)
    i = 0
    while selisih > 0:
        if parts[i % n] < maks:
            parts[i % n] += 1
            selisih -= 1
        i += 1
        assert i < 100_000, "komposisi gagal mencapai total"
    while selisih < 0:
        if parts[i % n] > 1:
            parts[i % n] -= 1
            selisih += 1
        i += 1
        assert i < 100_000, "komposisi gagal mencapai total"
    assert sum(parts) == total_unit and all(1 <= p <= maks for p in parts)
    return parts


def pilih_harga(kontribusi, rng):
    """Pilih (unit_hilang, harga_satuan) sehingga unit*harga = kontribusi,
    harga kelipatan 500 dalam 2.500..60.000."""
    opsi = []
    for u in (2, 4, 5, 10, 20):
        if kontribusi % u == 0:
            h = kontribusi // u
            if 2_500 <= h <= 60_000 and h % 500 == 0:
                opsi.append((u, h))
    assert opsi, f"tidak ada harga valid untuk kontribusi {kontribusi}"
    return rng.choice(opsi)


# ---------- Bangun data 200 SKU ----------
sku_data = []  # dict per SKU, urutan = urutan baris
for kategori, penjualan, persen in RENCANA:
    target = int(penjualan * persen)  # total shrinkage Rp harapan
    assert target % 10_000 == 0, (kategori, target)
    total_unit = target // 10_000
    nama_list = [n for pasang in NAMA[kategori] for n in pasang]
    assert len(nama_list) == SKU_PER_KAT and len(set(nama_list)) == SKU_PER_KAT
    idx_rugi = set(RNG.sample(range(SKU_PER_KAT), LOSS_PER_KAT))
    parts = komposisi(total_unit, LOSS_PER_KAT, RNG)
    it_rugi = iter(parts)
    for j, nama in enumerate(nama_list):
        if j in idx_rugi:
            kontribusi = next(it_rugi) * 10_000
            shrink_unit, harga = pilih_harga(kontribusi, RNG)
        else:
            shrink_unit = 0
            lo, hi = HARGA_RANGE[kategori]
            harga = RNG.randrange(lo, hi + 1, 500)
        rusak = RNG.randint(1, 6) if RNG.random() < 0.5 else 0
        fisik = RNG.randint(30, 200)
        sistem = fisik + rusak + shrink_unit
        assert harga % 500 == 0
        assert sistem >= fisik and rusak <= sistem - fisik
        sku_data.append({
            "kode_sku": f"SKU-{len(sku_data) + 1:03d}",
            "nama_barang": nama,
            "kategori": kategori,
            "harga_satuan": harga,
            "stok_sistem": sistem,
            "stok_fisik": fisik,
            "barang_rusak": rusak,
            "shrinkage_unit": shrink_unit,
            "shrinkage_rp": shrink_unit * harga,
        })

# ---------- Asersi rancangan ----------
assert len(sku_data) == 200
assert len({s["kode_sku"] for s in sku_data}) == 200
assert len({s["nama_barang"] for s in sku_data}) == 200
assert sum(1 for s in sku_data if s["shrinkage_unit"] == 0) >= 10
assert sum(1 for s in sku_data if s["barang_rusak"] > 0) >= 20
rekap_harapan = []
for kategori, penjualan, persen in RENCANA:
    total = sum(s["shrinkage_rp"] for s in sku_data if s["kategori"] == kategori)
    assert total == int(penjualan * persen), (kategori, total, penjualan * persen)
    status = "Investigasi" if persen > Fraction(2, 100) else "Wajar"
    rekap_harapan.append({
        "kategori": kategori,
        "penjualan_kategori": penjualan,
        "total_shrinkage_rp": total,
        "persen_shrinkage": float(persen),
        "status": status,
    })
totals = [r["total_shrinkage_rp"] for r in rekap_harapan]
assert len(set(totals)) == 5, totals
assert sum(1 for r in rekap_harapan if r["status"] == "Investigasi") >= 2
assert sum(1 for r in rekap_harapan if r["status"] == "Wajar") >= 2
assert sum(1 for r in rekap_harapan if r["persen_shrinkage"] == 0.02) == 1
total_penjualan = sum(r["penjualan_kategori"] for r in rekap_harapan)
total_shrinkage = sum(totals)

sku_harapan = [dict(s) for s in sku_data]

# ---------- Workbook ----------
wb = Workbook()
wb.properties.title = "Tantangan Sulit U-17 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, karakter_per_baris=120, tinggi_baris=15):
    return max(tinggi_baris, math.ceil(len(teks) / karakter_per_baris) * tinggi_baris)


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
c = ws["A1"]; c.value = "U-17 — Audit Stok dan Shrinkage Supermarket"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-17"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Dito"),
    ("Jenis", "Audit — studi kasus supermarket"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Barang rusak yang tercatat tidak boleh ikut dihitung sebagai kehilangan."),
]
r = 4
for label, val in info:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    a = ws.cell(row=r, column=1, value=label); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    b = ws.cell(row=r, column=3, value=val); b.font = body_font; b.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 18
    r += 1

r += 1  # baris 11 kosong
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Cerita"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
cerita = ("Supermarket tempat Dito bekerja kehilangan barang tanpa terjual — ada yang rusak, kedaluwarsa, "
          "atau hilang begitu saja. Manajemen ingin tahu kategori mana yang tingkat kehilangannya paling "
          "tidak wajar, supaya tahu ke mana tim audit harus turun dulu. Dito minta 200 SKU dihitung satu "
          "per satu: berapa unit yang hilang, berapa rupiah nilainya, dan berapa persen dari penjualan "
          "tiap kategori.")
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=cerita); c.font = body_font; c.alignment = wrap
h = tinggi_teks(cerita)
ws.row_dimensions[r].height = math.ceil(h / 2); ws.row_dimensions[r + 1].height = math.ceil(h / 2)
r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet \u201cShrinkage\u201d. Di sana ada 200 baris SKU (Kode SKU, Nama Barang, Kategori, "
     "Harga Satuan, Stok Sistem, Stok Fisik, Barang Rusak Tercatat) plus blok \u201cRekap per Kategori\u201d "
     "di bawah tabel.", 42),
    ("2.  Isi Shrinkage (unit) tiap SKU = Stok Sistem \u2212 Stok Fisik \u2212 Barang Rusak Tercatat \u2014 "
     "contoh untuk baris 5: =E5-F5-G5. PERHATIAN: barang rusak yang tercatat BUKAN kehilangan, jadi harus "
     "dikurangkan; bila Stok Sistem = Stok Fisik + Barang Rusak, Shrinkage = 0.", 56),
    ("3.  Isi Shrinkage (Rp) = Shrinkage (unit) \u00d7 Harga Satuan \u2014 contoh: =H5*D5.", 28),
    ("4.  Isi blok Rekap: Total Shrinkage tiap kategori dengan SUMIF dari kolom Shrinkage (Rp) \u2014 "
     "contoh untuk baris pertama Rekap (kategori di A208): =SUMIF($C$5:$C$204,$A208,$I$5:$I$204). "
     "Lalu isi % Shrinkage = Total Shrinkage \u00f7 Penjualan Kategori \u2014 contoh: =C208/B208 "
     "(format sel sudah persen). Isi juga baris Total di bawah Rekap: Total Penjualan dengan "
     "=SUM(B208:B212) dan Total Shrinkage dengan =SUM(C208:C212).", 70),
    ("5.  Isi Status dengan IF \u2014 contoh: =IF(D208>2%,\"Investigasi\",\"Wajar\"). "
     "PERHATIAN: kategori dengan % Shrinkage TEPAT 2% TIDAK ditandai \u201cInvestigasi\u201d \u2014 "
     "hanya yang DI ATAS 2% yang \u201cInvestigasi\u201d.", 56),
    ("6.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 80 = lulus, "
     "hadiah 10.000 koin diberikan sekali.", 28),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
catatan = ("Catatan penilaian: yang diperiksa adalah Shrinkage (unit) dan Shrinkage (Rp) tiap SKU "
           "(200 baris), Total Shrinkage, % Shrinkage, dan Status tiap kategori di blok Rekap, serta "
           "baris Total. Shrinkage (unit) harus sama dengan Stok Sistem \u2212 Stok Fisik \u2212 "
           "Barang Rusak Tercatat (barang rusak yang tercatat bukan kehilangan); Status "
           "\u201cInvestigasi\u201d hanya bila % Shrinkage di atas 2% (tepat 2% = \u201cWajar\u201d). "
           "Satu baris salah mengurangi skor; syarat lulus skor \u2265 80.")
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value=catatan); c.font = small_font; c.alignment = wrap
h = tinggi_teks(catatan)
ws.row_dimensions[r].height = math.ceil(h / 2); ws.row_dimensions[r + 1].height = math.ceil(h / 2)

# ---------- Sheet 2: Shrinkage ----------
ds = wb.create_sheet("Shrinkage")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
widths = [18, 30, 17, 16, 13, 13, 18, 15, 16]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:I1")
c = ds["A1"]; c.value = "Shrinkage — Audit Stok Supermarket"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:I2")
c = ds["A2"]; c.value = "U-17  •  Audit Stok dan Shrinkage Supermarket  •  Pemberi: Dito"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:I3")
c = ds["A3"]; c.value = "Isi kolom \u201cShrinkage (unit)\u201d dan \u201cShrinkage (Rp)\u201d (kuning). Barang rusak yang tercatat bukan kehilangan \u2014 kurangkan dari Stok Sistem."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Kode SKU", "Nama Barang", "Kategori", "Harga Satuan (Rp)", "Stok Sistem",
           "Stok Fisik", "Barang Rusak Tercatat", "Shrinkage (unit)", "Shrinkage (Rp)"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 30

FIRST = 5
LAST = FIRST + len(sku_data) - 1  # 204
for idx, s in enumerate(sku_data, 1):
    rr = FIRST + idx - 1
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    vals = [s["kode_sku"], s["nama_barang"], s["kategori"], s["harga_satuan"],
            s["stok_sistem"], s["stok_fisik"], s["barang_rusak"]]
    for col, v in enumerate(vals, 1):
        c = ds.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col in (1, 3, 5, 6, 7) else "left")
        if col == 4:
            c.number_format = money_fmt
            c.alignment = Alignment(vertical="center", horizontal="right")
    # Kolom jawaban: kosong, kuning — diisi pemain.
    for col, fmt in [(8, "#,##0"), (9, money_fmt)]:
        c = ds.cell(row=rr, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        c.number_format = fmt
        c.alignment = Alignment(vertical="center", horizontal="right")
    ds.row_dimensions[rr].height = 16

# ---------- Blok Rekap per Kategori ----------
# Baris 205 kosong pemisah, heading 206, header 207, jawaban 208-212, Total 213.
REKAP_FIRST = 208
ds.merge_cells(start_row=206, start_column=1, end_row=206, end_column=9)
c = ds.cell(row=206, column=1, value="Rekap per Kategori")
c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
ds.row_dimensions[206].height = 20

rekap_headers = ["Kategori", "Penjualan Kategori (Rp)", "Total Shrinkage (Rp)", "% Shrinkage", "Status"]
for col, h in enumerate(rekap_headers, 1):
    c = ds.cell(row=207, column=col, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[207].height = 22

for j, rek in enumerate(rekap_harapan):
    rr = REKAP_FIRST + j
    fill = PatternFill("solid", fgColor=CREAM) if j % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=rek["kategori"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ds.cell(row=rr, column=2, value=rek["penjualan_kategori"]); c.font = body_font; c.fill = fill; c.border = border
    c.number_format = money_fmt; c.alignment = Alignment(vertical="center", horizontal="right")
    # Sel jawaban: kosong, kuning — diisi pemain.
    for col, fmt in [(3, money_fmt), (4, "0%"), (5, None)]:
        c = ds.cell(row=rr, column=col, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        if fmt:
            c.number_format = fmt
        c.alignment = Alignment(vertical="center", horizontal="right" if col in (3, 4) else "center")
    ds.row_dimensions[rr].height = 16

# Baris Total: label + 2 sel jawaban kuning (Total Penjualan, Total Shrinkage).
rr = REKAP_FIRST + 5  # 213
c = ds.cell(row=rr, column=1, value="Total"); c.font = label_font; c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
c.alignment = Alignment(vertical="center")
for col, fmt in [(2, money_fmt), (3, money_fmt)]:
    c = ds.cell(row=rr, column=col, value=None)
    c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
    c.number_format = fmt; c.alignment = Alignment(vertical="center", horizontal="right")
for col in (4, 5):
    c = ds.cell(row=rr, column=col, value=None)
    c.fill = PatternFill("solid", fgColor=CREAM2); c.border = border
ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:I{LAST}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json (satu sumber kebenaran, dari data yang sama) ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "kode_tantangan": "U-17",
    "rekap_harapan": rekap_harapan,
    "sheets": ["Instruksi", "Shrinkage"],
    "skor_minimum": 80,
    "sku_harapan": sku_harapan,
    "slug": "tantangan-sulit-u-17-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-17",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-17 Office Quest",
    "total_harapan": {
        "total_penjualan": total_penjualan,
        "total_shrinkage_rp": total_shrinkage,
    },
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
    f.write("\n")

print(f"Rows: {len(sku_data)} SKU, baris {FIRST}..{LAST}; Rekap baris {REKAP_FIRST}..{REKAP_FIRST + 5}")
print("Rekap:", [(r["kategori"], r["total_shrinkage_rp"], r["persen_shrinkage"], r["status"]) for r in rekap_harapan])
print(f"Total penjualan {total_penjualan}, total shrinkage {total_shrinkage}")
print("SKU shrinkage 0:", sum(1 for s in sku_data if s["shrinkage_unit"] == 0),
      "| SKU rusak > 0:", sum(1 for s in sku_data if s["barang_rusak"] > 0))
wb.save(OUT)
print("Saved:", OUT)
print("Saved meta:", META)
