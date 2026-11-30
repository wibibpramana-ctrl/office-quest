#!/usr/bin/env python3
"""Generator: Tantangan Sulit U-08 Office Quest (xlsx).

Arsip paket Jio untuk migrasi: 500 baris = 480 baris dasar (kode unik
PKG-001..PKG-480) + 20 baris duplikat (10 kode, masing-masing disalin
2 kali tambahan — jadi tiap kode ganda muncul 3 kali di file; salinan
tidak bersebelahan, jarak minimal 5 baris, salinan persis). Cacat pada
480 baris unik: spasi berlebih (80 baris), huruf nama salah (50 baris),
tanggal teks dd/mm/yyyy (50) atau yyyy-mm-dd (50). Pemain membersihkan
DI TEMPAT; yang dinilai tabel akhirnya + 3 angka Rekap Migrasi.
Tidak ada sel kuning di tabel data.
"""
import datetime
import json
import math
import os
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(__file__), "..", "tantangan-sulit-u-08-office-quest.xlsx")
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

rng = random.Random(8)

DEPAN = [
    "Agus", "Andi", "Anisa", "Bambang", "Bella", "Budi", "Chandra", "Citra",
    "Dedi", "Dewi", "Dian", "Eko", "Endang", "Fajar", "Fitri", "Gita",
    "Hana", "Hendra", "Indra", "Joko", "Kartika", "Lukman", "Maya", "Nadia",
    "Putri", "Ratna", "Rina", "Rizal", "Sari", "Sinta", "Slamet", "Yoga",
    "Lina", "Rudi", "Tono", "Bima", "Dina", "Farhan", "Gilang", "Intan",
    "Kirana", "Made", "Tania", "Umar", "Vina", "Wahyu", "Yuni", "Zaki",
    "Ahmad", "Cahya", "Dimas", "Eka", "Irfan", "Jaka", "Laras", "Mega",
    "Nanda", "Bagus", "Ratih", "Rizki", "Wulan", "Yusuf", "Damar", "Seno",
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

JALAN = [
    "Jl. Merdeka", "Jl. Sudirman", "Jl. Gatot Subroto", "Jl. Diponegoro",
    "Jl. Ahmad Yani", "Jl. Pahlawan", "Jl. Kenanga", "Jl. Melati",
    "Jl. Anggrek", "Jl. Mawar", "Jl. Cendrawasih", "Jl. Flamboyan",
    "Jl. Sisingamangaraja", "Jl. Thamrin", "Jl. Hayam Wuruk", "Jl. Gajah Mada",
    "Jl. Veteran", "Jl. Asia Afrika", "Jl. Pemuda", "Jl. Kartini",
]
KOTA = ["Jakarta", "Bandung", "Surabaya", "Medan", "Makassar",
        "Semarang", "Yogyakarta", "Bekasi", "Tangerang", "Bogor"]


def rapikan(teks):
    """Setara TRIM Excel: buang spasi awal/akhir, rapatkan spasi ganda."""
    return " ".join(teks.split())


def kotori(teks, pola):
    """Beri spasi berlebih pada teks bersih. Pola 0-3 (pola S-12)."""
    kata = teks.split(" ")
    if pola == 0:      # spasi ganda di tengah
        return kata[0] + "  " + " ".join(kata[1:])
    if pola == 1:      # spasi di awal
        return " " + teks
    if pola == 2:      # spasi di akhir
        return teks + " "
    return " " + kata[0] + "  " + " ".join(kata[1:]) + " "  # kombinasi


def ada_spasi_berlebih(teks):
    """True bila teks punya spasi ganda atau spasi awal/akhir."""
    return teks != rapikan(teks)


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


# ---------- 480 paket unik ----------
nama_pakai = set()
unik = []
for i in range(480):
    while True:
        nama = buat_nama()
        if nama not in nama_pakai:
            break
    nama_pakai.add(nama)
    jalan = rng.choice(JALAN)
    alamat = f"{jalan} No. {rng.randint(1, 200)}, {rng.choice(KOTA)}"
    tanggal = datetime.date(2026, rng.randint(1, 11), rng.randint(1, 28))
    unik.append({
        "kode": f"PKG-{i + 1:03d}",
        "nama": nama,
        "alamat": alamat,
        "tanggal": tanggal,
    })
assert len({u["nama"] for u in unik}) == 480
assert len({u["kode"] for u in unik}) == 480

# ---------- Cacat pada 480 baris unik (boleh tumpang tindih) ----------
idx_spasi = set(rng.sample(range(480), 80))
idx_huruf = set(rng.sample(range(480), 50))
idx_teks = set(rng.sample(range(480), 100))
idx_teks_id = set(rng.sample(sorted(idx_teks), 50))
idx_teks_iso = idx_teks - idx_teks_id
assert len(idx_teks_id) == 50 and len(idx_teks_iso) == 50

# Baris bersih (tanpa cacat apa pun) — sumber duplikat diambil dari sini,
# supaya hitungan cacat sama persis baik dihitung pada 480 baris unik
# maupun pada 500 baris file.
idx_bersih = [i for i in range(480)
              if i not in idx_spasi and i not in idx_huruf and i not in idx_teks]
assert len(idx_bersih) >= 50

baris = []  # (kode, nama_tampil, alamat_tampil, nilai_tanggal, sumber_unik)
for i, u in enumerate(unik):
    nama = u["nama"]
    alamat = u["alamat"]
    if i in idx_huruf:
        nama = nama.lower() if rng.random() < 0.5 else nama.upper()
    if i in idx_spasi:
        sasaran = rng.choice(["nama", "alamat", "keduanya"])
        pola = rng.randrange(4)
        if sasaran in ("nama", "keduanya"):
            nama = kotori(nama, pola)
        if sasaran in ("alamat", "keduanya"):
            alamat = kotori(alamat, rng.randrange(4))
    if i in idx_teks_id:
        nilai_tanggal = u["tanggal"].strftime("%d/%m/%Y")
    elif i in idx_teks_iso:
        nilai_tanggal = u["tanggal"].isoformat()
    else:
        nilai_tanggal = u["tanggal"]
    baris.append((u["kode"], nama, alamat, nilai_tanggal, u))

jumlah_diperbaiki = len(idx_spasi | idx_huruf | idx_teks)

# ---------- Duplikat: 10 kode, masing-masing 2 salinan tambahan ----------
# (jadi tiap kode ganda muncul 3 kali di file; total 20 baris duplikat).
# Sumber: baris bersih terdekat dari 10 titik sebar; salinan disisipkan
# 25 dan 50 baris sesudah sumber. Hitungan: 480 baris dasar + 20 salinan
# = 500 baris; sesudah 20 salinan dihapus tersisa 480 baris bersih.
bersih_sorted = sorted(idx_bersih)
target = [10, 55, 100, 145, 190, 235, 280, 325, 370, 415]
sumber_dup = []
for t in target:
    kandidat = [i for i in bersih_sorted if i >= t and i not in sumber_dup]
    assert kandidat, f"tidak ada baris bersih >= {t}"
    sumber_dup.append(kandidat[0])
assert len(set(sumber_dup)) == 10
assert all(s + 50 <= 479 for s in sumber_dup)
assert all(b - a >= 25 for a, b in zip(sumber_dup, sumber_dup[1:]))
sisip = {}
for s in sumber_dup:
    sisip[s + 25] = s
    sisip[s + 50] = s
assert len(sisip) == 20  # titik sisip tidak boleh bertabrakan
final = []
for i, row in enumerate(baris):
    final.append(row)
    if i in sisip:
        final.append(baris[sisip[i]])
assert len(final) == 500

# Verifikasi internal: duplikat salinan persis + jarak >= 5 baris.
from collections import defaultdict
posisi = defaultdict(list)
for pos, row in enumerate(final):
    posisi[row[0]].append(pos)
kode_duplikat = sorted(k for k, v in posisi.items() if len(v) == 3)
assert len(kode_duplikat) == 10, f"kode ganda: {len(kode_duplikat)}"
assert all(len(v) == 1 for k, v in posisi.items() if k not in kode_duplikat)
for k in kode_duplikat:
    ps = posisi[k]
    assert all(b - a >= 5 for a, b in zip(ps, ps[1:])), f"duplikat {k} bersebelahan: {ps}"
    assert all(final[p] == final[ps[0]] for p in ps), f"duplikat {k} bukan salinan persis"
assert len(posisi) == 480

# ---------- Workbook ----------
wb = Workbook()
wb.properties.title = "Tantangan Sulit U-08 Office Quest"
wb.properties.creator = "Office Quest"


def tinggi_teks(teks, lebar_kolom=125):
    """Perkiraan tinggi baris (pt) untuk teks wrap di gabungan 6 kolom."""
    baris = max(1, math.ceil(len(teks) / lebar_kolom))
    return max(28, 14 * baris + 6)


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
c = ws["A1"]; c.value = "U-08 — Migrasi Arsip Paket Jio"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "U-08"),
    ("Tingkat", "Sulit"),
    ("Pemberi", "Jio"),
    ("Jenis", "Rapikan Data / Logistik"),
    ("Hadiah", "10.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 80"),
    ("Perkiraan", "Tantangan volume terbesar sebelum tingkat Ekstra Sulit."),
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
c = ws.cell(row=r, column=1, value="Arsip paket lama akan dipindah ke sistem baru. 500 baris alamat dan kode paket harus bersih dulu — ada kode ganda, alamat dengan spasi acak, dan tanggal format lama. Jio minta datanya dirapikan supaya migrasi tidak membawa sampah ke sistem baru.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Arsip Paket”. Di sana ada 500 baris data paket (Kode Paket, Nama Penerima, Alamat, Tanggal Kirim) — ada kode ganda, nama dan alamat dengan spasi berlebih, nama dengan huruf yang salah, dan tanggal yang masih berupa teks. Hapus baris duplikat: satu kode paket hanya boleh muncul sekali. Kode yang sama persis muncul lebih dari sekali — boleh pakai fitur Remove Duplicates di Excel (Data → Remove Duplicates, berdasarkan kolom Kode Paket), atau cari dan hapus sendiri. Sesudah langkah ini harus tersisa 480 baris dengan kode unik.",
    "2.  Rapikan spasi dengan TRIM — contoh untuk baris 5: =TRIM(B5). Spasi ganda di tengah dan spasi di awal/akhir nama dan alamat harus hilang. Salin rumusnya ke bawah, lalu salin hasilnya sebagai nilai (Paste Special → Values) supaya spasinya benar-benar hilang.",
    "3.  Rapikan huruf nama dengan PROPER — contoh untuk baris 5: =PROPER(B5). Nama yang huruf kecil semua atau huruf besar semua menjadi huruf besar di awal tiap kata. Alamat tidak perlu PROPER — cukup TRIM.",
    "4.  Samakan format tanggal: semua Tanggal Kirim harus menjadi nilai tanggal Excel asli (bukan teks), dengan format tampilan dd/mm/yyyy. Tanggal yang sekarang berupa teks (“05/03/2026” atau “2026-03-05”) ubah menjadi nilai tanggal — misalnya lewat Text to Columns (Data → Text to Columns) atau dengan =DATEVALUE(D5) lalu salin sebagai nilai.",
    "5.  Isi 3 angka di blok “Rekap Migrasi” di bawah tabel (sel kuning): Jumlah Duplikat yang Dihapus, Jumlah Baris yang Diperbaiki, dan Jumlah Baris Bersih Akhir.",
    "6.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 80 = lulus, hadiah 10.000 koin diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = tinggi_teks(s); r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah tabel akhir — tiap kode paket muncul tepat sekali (480 baris), semua nama tanpa spasi berlebih dan dengan huruf yang benar, semua alamat tanpa spasi berlebih, dan semua tanggal berupa nilai tanggal Excel asli (bukan teks) — plus 3 angka di blok Rekap Migrasi (duplikat yang dihapus, baris yang diperbaiki, baris bersih akhir). Satu baris ganda yang tertinggal, satu nama berspasi, atau satu tanggal yang masih teks mengurangi skor.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Arsip Paket ----------
ds = wb.create_sheet("Arsip Paket")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "landscape"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 0
ds.print_title_rows = "1:4"
widths = [16, 30, 48, 18]
for i, w in enumerate(widths, 1):
    ds.column_dimensions[get_column_letter(i)].width = w

ds.merge_cells("A1:D1")
c = ds["A1"]; c.value = "Arsip Paket — 500 Baris untuk Migrasi"; c.font = title_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center")
ds.row_dimensions[1].height = 30
ds.merge_cells("A2:D2")
c = ds["A2"]; c.value = "U-08  •  Migrasi Arsip Paket Jio  •  Pemberi: Jio"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ds.row_dimensions[2].height = 18
ds.merge_cells("A3:D3")
c = ds["A3"]; c.value = "Bersihkan tabel ini di tempat: hapus baris duplikat, rapikan spasi dan huruf nama dengan TRIM dan PROPER, samakan format tanggal menjadi nilai tanggal (dd/mm/yyyy). Tidak ada sel kuning di tabel ini — yang dinilai tabel akhirnya; 3 sel kuning hanya di blok Rekap Migrasi di bawah tabel."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center")
ds.row_dimensions[3].height = 16

headers = ["Kode Paket", "Nama Penerima", "Alamat", "Tanggal Kirim"]
for i, h in enumerate(headers, 1):
    c = ds.cell(row=4, column=i, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.row_dimensions[4].height = 22

first, last = 5, 4 + len(final)
for idx, (kode, nama, alamat, nilai_tanggal, _u) in enumerate(final, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 0 else PatternFill("solid", fgColor=WHITE)
    c = ds.cell(row=rr, column=1, value=kode); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    c = ds.cell(row=rr, column=2, value=nama); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ds.cell(row=rr, column=3, value=alamat); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    c = ds.cell(row=rr, column=4, value=nilai_tanggal); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    if isinstance(nilai_tanggal, datetime.date):
        c.number_format = "dd/mm/yyyy"
    ds.row_dimensions[rr].height = 16

# ---------- Blok Rekap Migrasi (di bawah tabel) ----------
r = last + 1  # baris 505: pemisah kosong
ds.row_dimensions[r].height = 8
r += 1        # baris 506: judul blok
ds.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
c = ds.cell(row=r, column=1, value="Rekap Migrasi"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
r += 1        # baris 507-509: 3 angka jawaban
rekap = [
    "Jumlah Duplikat yang Dihapus",
    "Jumlah Baris yang Diperbaiki",
    "Jumlah Baris Bersih Akhir",
]
for label in rekap:
    ds.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    a = ds.cell(row=r, column=1, value=label); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center"); a.border = border
    for cc in (2, 3):
        x = ds.cell(row=r, column=cc); x.fill = PatternFill("solid", fgColor=CREAM2); x.border = border
    b = ds.cell(row=r, column=4, value=None); b.fill = PatternFill("solid", fgColor=YELLOW); b.border = border
    b.number_format = "#,##0"; b.alignment = Alignment(vertical="center", horizontal="center")
    ds.row_dimensions[r].height = 18
    r += 1

ds.freeze_panes = "A5"
ds.auto_filter.ref = f"A4:D{last}"
ds.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- meta.json ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 10000,
    "jumlah_baris_awal": len(final),
    "jumlah_baris_bersih": 480,
    "jumlah_diperbaiki": jumlah_diperbaiki,
    "jumlah_duplikat": len(final) - 480,
    "kode_duplikat": kode_duplikat,
    "kode_tantangan": "U-08",
    "sheets": ["Instruksi", "Arsip Paket"],
    "skor_minimum": 80,
    "slug": "tantangan-sulit-u-08-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri U-08",
    "tingkat": "Sulit",
    "title": "Tantangan Sulit U-08 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)

print(f"Rows: {len(final)} baris, baris {first}..{last}; unik: 480; "
      f"duplikat: {len(final) - 480} baris ({len(kode_duplikat)} kode: {kode_duplikat}); "
      f"spasi: {len(idx_spasi)}; huruf: {len(idx_huruf)}; tanggal teks: {len(idx_teks)} "
      f"(id {len(idx_teks_id)} / iso {len(idx_teks_iso)}); diperbaiki: {jumlah_diperbaiki}")
wb.save(OUT)
print("Saved:", OUT)
print("Meta:", META)
