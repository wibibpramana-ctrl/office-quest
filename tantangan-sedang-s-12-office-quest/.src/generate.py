#!/usr/bin/env python3
"""Generator: Tantangan Sedang S-12 Office Quest (xlsx).

Data pelanggan kotor (gabungan dua file): baris ganda, tanggal dengan format
campur (nilai tanggal asli / teks dd/mm/yyyy / teks yyyy-mm-dd), dan spasi
berlebih di nama. Pemain merapikan DI TEMPAT; yang dinilai tabel akhirnya.
Tidak ada sel kuning di file ini.
"""
import datetime
import json
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "tantangan-sedang-s-12-office-quest.xlsx")
OUT = os.path.abspath(OUT)
META = os.path.join(os.path.dirname(OUT), "meta.json")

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

KOTA = ["Jakarta", "Bandung", "Surabaya", "Medan", "Makassar"]
DEPAN = [
    "Agus", "Andi", "Anisa", "Bambang", "Bella", "Budi", "Chandra", "Citra",
    "Dedi", "Dewi", "Dian", "Eko", "Endang", "Fajar", "Fitri", "Gita",
    "Hana", "Hendra", "Indra", "Joko", "Kartika", "Lukman", "Maya", "Nadia",
    "Putri", "Ratna", "Rina", "Rizal", "Sari", "Sinta", "Slamet", "Yoga",
    "Lina", "Rudi", "Tono", "Bima", "Dina", "Farhan", "Gilang", "Intan",
    "Kirana", "Made", "Tania", "Umar", "Vina", "Wahyu", "Yuni", "Zaki",
    "Ahmad", "Cahya", "Dimas", "Eka", "Irfan", "Jaka", "Laras", "Mega",
    "Nanda", "Bagus", "Ratih", "Sinta",
]
BELAKANG = [
    "Setiawan", "Pratama", "Rahmawati", "Sutrisno", "Kusuma", "Santoso",
    "Gunawan", "Lestari", "Kurniawan", "Anggraini", "Puspita", "Saputra",
    "Nugroho", "Handayani", "Permata", "Wijayanti", "Hakim", "Maharani",
    "Ramadhan", "Marlina", "Firmansyah", "Wibowo", "Hidayat", "Nugraha",
    "Pangestu", "Utama", "Rahman", "Hasan", "Prasetyo", "Wijaya", "Susilo",
    "Hartono", "Wati", "Sari",
]
TENGAH = ["Ayu", "Putri", "Dewi", "Sari", "Cahya", "Nugraha"]


def rapikan(nama):
    """Setara TRIM Excel: buang spasi awal/akhir, rapatkan spasi ganda."""
    return " ".join(nama.split())


def kotori(nama, pola):
    """Beri spasi berlebih pada nama bersih. Pola 0-3."""
    kata = nama.split(" ")
    if pola == 0:      # spasi ganda di tengah
        return kata[0] + "  " + " ".join(kata[1:])
    if pola == 1:      # spasi di awal
        return " " + nama
    if pola == 2:      # spasi di akhir
        return nama + " "
    return " " + kata[0] + "  " + " ".join(kata[1:]) + " "  # kombinasi


rng = random.Random(12)

# ---------- 70 pelanggan unik ----------
def buat_nama():
    while True:
        depan = rng.choice(DEPAN)
        belakang = rng.choice(BELAKANG)
        if depan == belakang:
            continue
        if rng.random() < 0.3:
            tengah = rng.choice(TENGAH)
            if tengah in (depan, belakang):
                continue
            return f"{depan} {tengah} {belakang}"
        return f"{depan} {belakang}"


nama_pakai = set()
pelanggan = []
while len(pelanggan) < 70:
    nama = buat_nama()
    if nama in nama_pakai:
        continue
    nama_pakai.add(nama)
    tanggal = datetime.date(rng.randint(1975, 2005), rng.randint(1, 12), rng.randint(1, 28))
    pelanggan.append({"nama": nama, "tanggal": tanggal, "kota": rng.choice(KOTA)})

assert len({rapikan(p["nama"]) for p in pelanggan}) == 70

# ---------- Kekotoran: 20 nama berspasi, 10 baris ganda (tidak tumpang tindih) ----------
idx_kotor = set(rng.sample(range(70), 20))
idx_ganda = set(rng.sample([i for i in range(70) if i not in idx_kotor], 10))

BENTUK = ["tanggal", "teks-id", "teks-iso"]  # seimbang: 24 / 23 / 23
baris = []
for i, p in enumerate(pelanggan):
    if i in idx_kotor:
        pola = sorted(idx_kotor).index(i) % 4
        nama = kotori(p["nama"], pola)
    else:
        nama = p["nama"]
    bentuk = BENTUK[i % 3]
    if bentuk == "tanggal":
        nilai_tanggal = p["tanggal"]
    elif bentuk == "teks-id":
        nilai_tanggal = p["tanggal"].strftime("%d/%m/%Y")
    else:
        nilai_tanggal = p["tanggal"].isoformat()
    baris.append((nama, nilai_tanggal, p["kota"], p))
for i in sorted(idx_ganda):
    baris.append(baris[i])  # duplikat persis (nama + tanggal + kota identik)

rng.shuffle(baris)
while any(baris[k] == baris[k + 1] for k in range(len(baris) - 1)):
    rng.shuffle(baris)
assert len(baris) == 80

# ---------- Tabel bersih harapan (urutan kemunculan pertama di file) ----------
def parse_tanggal(nilai):
    if isinstance(nilai, datetime.date):
        return nilai
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.datetime.strptime(nilai, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Tanggal tidak bisa diparse: {nilai!r}")


bersih = []
kunci_lihat = set()
for nama, nilai_tanggal, kota, _p in baris:
    kunci = (rapikan(nama), parse_tanggal(nilai_tanggal).isoformat(), kota)
    if kunci in kunci_lihat:
        continue
    kunci_lihat.add(kunci)
    bersih.append({"nama": kunci[0], "tanggal_lahir": kunci[1], "kota": kunci[2]})
assert len(bersih) == 70

# ---------- Workbook ----------
wb = Workbook()
wb.properties.title = "Tantangan Sedang S-12 Office Quest"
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
c = ws["A1"]; c.value = "S-12 — Data Pelanggan yang Kotor"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "S-12"),
    ("Tingkat", "Sedang"),
    ("Pemberi", "Rina"),
    ("Jenis", "Rapikan Data"),
    ("Hadiah", "2.500 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Tantangan pembersihan data paling lengkap di tingkat Sedang."),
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
c = ws.cell(row=r, column=1, value="Data pelanggan hasil gabungan dua file berisi nama ganda, tanggal dengan format campur, dan spasi berlebih di nama. Rina minta tabelnya dibersihkan supaya bisa dipakai untuk pengiriman promo.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Pelanggan”. Di sana ada sekitar 80 baris data pelanggan (Nama, Tanggal Lahir, Kota) — ada baris ganda, tanggal dengan format campur, dan nama dengan spasi berlebih.",
    "2.  Hapus baris ganda: satu pelanggan hanya boleh muncul sekali (nama + tanggal lahir + kota yang sama persis). Jumlah baris akhir yang benar tidak diberitahukan — temukan sendiri berapa baris ganda yang ada.",
    "3.  Samakan format tanggal: semua Tanggal Lahir harus menjadi nilai tanggal Excel asli (bukan teks), dengan format tampilan dd/mm/yyyy. Tanggal yang sekarang berupa teks (“12/03/1990” atau “1990-03-12”) ubah menjadi nilai tanggal — misalnya lewat Text to Columns (Data → Text to Columns) atau dengan mengetik ulang sebagai tanggal.",
    "4.  Rapikan spasi nama dengan TRIM — contoh untuk baris 5: =TRIM(A5). Salin rumusnya ke bawah, lalu salin hasilnya sebagai nilai (Paste Special → Values) supaya spasinya benar-benar hilang. Nama sudah huruf besar-kecil yang benar, jadi jangan ubah hurufnya — cukup TRIM.",
    "5.  Urutan langkah bebas. Tidak ada sel kuning — kerjakan langsung di tabel ini; yang dinilai tabel akhirnya. Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 2.500 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 28; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah tabel akhir — tiap pelanggan muncul tepat sekali, semua nama tanpa spasi berlebih, dan semua tanggal berupa nilai tanggal Excel asli (bukan teks). Satu baris ganda yang tertinggal, satu nama berspasi, atau satu tanggal yang masih teks mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Pelanggan ----------
ds = wb.create_sheet("Pelanggan")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:4"
widths = [30, 18, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:C1")
c = ds["A1"]; c.value = "Data Pelanggan — Hasil Gabungan Dua File"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:C2")
c = ds["A2"]; c.value = "S-12  •  Data Pelanggan yang Kotor  •  Pemberi: Rina"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:C3")
c = ds["A3"]; c.value = "Bersihkan tabel ini di tempat: hapus baris ganda, samakan format tanggal menjadi nilai tanggal (dd/mm/yyyy), dan rapikan spasi nama dengan TRIM. Tidak ada sel kuning — yang dinilai tabel akhirnya."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Nama", "Tanggal Lahir", "Kota"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(baris)
for idx, (nama, nilai_tanggal, kota, _p) in enumerate(baris, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ds.cell(row=rr, column=2, value=nilai_tanggal); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    if isinstance(nilai_tanggal, datetime.date):
        c.number_format = "dd/mm/yyyy"
    c = ds.cell(row=rr, column=3, value=kota); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    ds.row_dimensions[rr].height = 16

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:C{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 2500,
    "jumlah_baris_bersih": len(bersih),
    "kode_tantangan": "S-12",
    "sheets": ["Instruksi", "Pelanggan"],
    "skor_minimum": 80,
    "slug": "tantangan-sedang-s-12-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri S-12",
    "tabel_bersih_harapan": bersih,
    "tingkat": "Sedang",
    "title": "Tantangan Sedang S-12 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

bentuk_hitungan = {"tanggal": 0, "teks-id": 0, "teks-iso": 0}
for _nama, nilai, _kota, _p in baris:
    bentuk_hitungan["tanggal" if isinstance(nilai, datetime.date) else ("teks-id" if "/" in nilai else "teks-iso")] += 1
print(f"Rows: {len(baris)} baris kotor, baris {first}..{last}; "
      f"unik: {len(bersih)}; duplikat: {len(baris) - len(bersih)}; "
      f"nama kotor: {len(idx_kotor)}; bentuk tanggal: {bentuk_hitungan}")
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
