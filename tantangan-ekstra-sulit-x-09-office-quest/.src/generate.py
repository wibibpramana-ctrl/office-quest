#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-09 Office Quest (xlsx).

Forensik Piutang: Pola Lapping dan Kiting — 200 faktur (20 pelanggan x 10),
199 pembayaran menurut buku (1 dicuri), 11 pembayaran lapping, 188 normal.
Pola + palet Forest Cream sama seperti M-02-M-04/U-08/U-13/X-07. Generator
ini juga menulis meta.json dari data yang sama (satu sumber kebenaran).

DESAIN DATA (diputuskan di generator ini, sesuai brief X-09):
- Rantai lapping: 12 peristiwa. Pelanggan A (Toko Berkah Jaya) membayar
  faktur FK-001 pada 3 Nov 2026 — uangnya DICURI, tidak ada di Daftar
  Pembayaran. 11 pembayaran berikutnya (pelanggan B..L) dicatat di buku
  tetapi masing-masing menutup faktur milik pelanggan SEBELUMNYA dalam
  rantai (B menutup F-A, C menutup F-B, ..., L menutup F-K), dicatat
  TERLAMBAT 7-14 hari sesudah tanggal bayar. Jumlah tiap faktur rantai
  BERBEDA-BEDA. Jumlah Dibayar yang dicatat = jumlah yang benar-benar
  dibayar pelanggan itu (jumlah fakturnya sendiri) — bukan jumlah faktur
  yang (salah) ditutup — supaya pemain mencocokkan pelanggan + tanggal +
  urutan, bukan jumlah.
- "Faktur yang Seharusnya Ditutup" = faktur TERTUA (menurut Tanggal Faktur)
  milik pelanggan pembayar yang masih terbuka di buku pada saat pembayaran
  itu (diproses dalam urutan Daftar Pembayaran). Agar aturan ini selalu
  memberi jawaban yang dimaksud, dijaga tiga hal:
  (a) Tiap pelanggan membayar fakturnya dari yang tertanggal paling awal
      (tanggal bayar tidak menurun mengikuti tanggal faktur).
  (b) Pelanggan rantai C1..C11: faktur rantainya adalah faktur TERTUA
      mereka; pembayaran normal mereka semuanya bertanggal SETELAH
      D(j+1) — tanggal faktur rantai mereka ditutup di buku oleh
      pembayaran rantai pelanggan berikutnya.
  (c) Pelanggan rantai C12 (terakhir): faktur rantainya adalah faktur
      TERAKHIR mereka (tertanggal paling akhir, 18 Nov); 9 pembayaran
      normalnya semuanya sebelum D12 (20 Nov). Dengan begitu, pada
      pembayaran rantai C12, faktur rantai itulah satu-satunya yang masih
      terbuka — dan pada pembayaran normal C12, faktur rantai tidak pernah
      menjadi yang tertua karena selalu ada faktur normal yang lebih awal
      dan masih terbuka.
  Tanpa (b) dan (c), faktur rantai yang masih terbuka akan menjadi
  "seharusnya" yang salah untuk pembayaran normal pelanggan itu.
- Total diduga digelapkan = jumlah faktur pertama rantai (FK-001,
  Rp4.800.000) — BUKAN jumlah kolom G Analisis.
- CATATAN KEJUJURAN (untuk parent): brief menulis faktur yang dicuri itu
  "tetap 'Terbuka' di buku" dan "tidak ditutup pembayaran mana pun".
  Secara harfiah, faktur terakhir rantai (FK-120) juga "Sudah bayar
  menurut pelanggan, terbuka di buku, tidak ditutup pembayaran mana pun"
  — karena pembayarannya dicatat menutup faktur pelanggan lain. Yang
  membedakan FK-001: pembayarannya TIDAK ADA SAMA SEKALI di Daftar
  Pembayaran (tidak ada baris pembayaran dari pelanggan itu pada tanggal
  bayar tersebut), sedangkan pembayaran FK-120 ADA di buku (salah
  alamat). Langkah 6 di Instruksi memakai aturan yang tepat ini, dan
  verifikasi memeriksa: tepat 1 faktur "Sudah" yang tidak punya
  pembayaran dari pelanggannya sendiri di buku (= FK-001).
- Semua 200 faktur dibayar pelanggan (200 pembayaran pelanggan; 199 di
  buku + 1 dicuri). Karena itu kalimat brief "ada beberapa faktur Belum"
  tidak bisa dipenuhi bersamaan dengan hitungan pasti 199 baris
  pembayaran — aritmetikanya memaksa semua faktur terbayar. Dipilih
  mengikuti hitungan pasti (11 lapping + 188 normal = 199).
"""
import json
import os
import random
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-09-office-quest.xlsx")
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
date_fmt = "DD/MM/YYYY"

NOV = lambda d: date(2026, 11, d)  # noqa: E731
NOV30 = NOV(30)

PELANGGAN = [
    "Toko Berkah Jaya", "Toko Sinar Abadi", "Toko Makmur Sentosa",
    "Toko Cahaya Baru", "Toko Rezeki Lancar", "Toko Dewi Sartika",
    "Toko Maju Bersama", "Toko Sejahtera Abadi", "Toko Lancar Jaya",
    "Toko Barokah", "Toko Sinar Jaya", "Toko Mitra Sejati",
    "Toko Harapan Baru", "Toko Jaya Abadi", "Toko Sukses Bersama",
    "Toko Amanah", "Toko Purnama", "Toko Bintang Timur",
    "Toko Cemerlang", "Toko Nusantara",
]

# (idx pelanggan, tgl faktur, tgl bayar pelanggan, jumlah, jeda catat;
#  jeda None = pembayaran DICURI, tidak ada di buku)
RANTAI = [
    (0, NOV(1), NOV(3), 4_800_000, None),
    (1, NOV(2), NOV(5), 7_300_000, 9),
    (2, NOV(2), NOV(6), 2_500_000, 7),
    (3, NOV(3), NOV(8), 9_100_000, 12),
    (4, NOV(4), NOV(9), 3_600_000, 8),
    (5, NOV(5), NOV(11), 6_200_000, 14),
    (6, NOV(6), NOV(12), 1_900_000, 10),
    (7, NOV(7), NOV(14), 8_400_000, 7),
    (8, NOV(8), NOV(15), 5_700_000, 13),
    (9, NOV(9), NOV(17), 3_100_000, 9),
    (10, NOV(10), NOV(18), 6_800_000, 11),
    (11, NOV(18), NOV(20), 4_200_000, 8),
]

rng = random.Random(911)

# ---------- Bangun 200 faktur ----------
# faktur: dict(no, pelanggan, tgl_faktur, jumlah, tgl_bayar_pelanggan, rantai_idx|None)
faktur = []
for ci, nama in enumerate(PELANGGAN):
    if ci < 11:  # C1..C11: faktur rantai = yang tertanggal paling awal
        _, tgl_r, _, jml_r, _ = RANTAI[ci]
        tgl_lain = sorted(rng.sample(range(tgl_r.day + 1, 26), 9))
        daftar = [(tgl_r, jml_r, ci)] + [(NOV(d), rng.randrange(10, 101) * 100_000, None)
                                          for d in tgl_lain]
    elif ci == 11:  # C12: faktur rantai = yang tertanggal paling akhir
        _, tgl_r, _, jml_r, _ = RANTAI[ci]
        tgl_lain = sorted(rng.sample(range(1, tgl_r.day), 9))
        daftar = [(NOV(d), rng.randrange(10, 101) * 100_000, None)
                  for d in tgl_lain] + [(tgl_r, jml_r, ci)]
    else:  # pelanggan biasa: 10 tanggal berbeda
        tgl_semua = sorted(rng.sample(range(1, 26), 10))
        daftar = [(NOV(d), rng.randrange(10, 101) * 100_000, None)
                  for d in tgl_semua]
    daftar.sort(key=lambda t: t[0])
    for k, (tgl, jml, rantai_idx) in enumerate(daftar):
        faktur.append({
            "no": f"FK-{ci * 10 + k + 1:03d}",
            "pelanggan": nama,
            "tgl_faktur": tgl,
            "jumlah": jml,
            "rantai_idx": rantai_idx,
        })

by_no = {f["no"]: f for f in faktur}
by_pelanggan = {}
for f in faktur:
    by_pelanggan.setdefault(f["pelanggan"], []).append(f)
for lst in by_pelanggan.values():
    lst.sort(key=lambda f: (f["tgl_faktur"], f["no"]))

# Faktur rantai per pelanggan (F1..F12)
faktur_rantai = [by_no[f"FK-{ci * 10 + (1 if ci < 11 else 10):03d}"] if ci < 11
                 else by_no["FK-120"] for ci in range(12)]
# Verifikasi penomoran rantai: C1..C11 -> FK-001, FK-011, ..., FK-101 (awal);
# C12 -> FK-120 (akhir).
assert [f["no"] for f in faktur_rantai] == [
    "FK-001", "FK-011", "FK-021", "FK-031", "FK-041", "FK-051",
    "FK-061", "FK-071", "FK-081", "FK-091", "FK-101", "FK-120",
], [f["no"] for f in faktur_rantai]
for ci, f in enumerate(faktur_rantai):
    assert f["tgl_faktur"] == RANTAI[ci][1], (ci, f)
    assert f["jumlah"] == RANTAI[ci][3], (ci, f)
    assert f["rantai_idx"] == ci, (ci, f)
assert len({f["jumlah"] for f in faktur_rantai}) == 12, "jumlah rantai harus berbeda-beda"

# ---------- Tanggal bayar pelanggan (semua faktur dibayar) ----------
for f in faktur:
    f["tgl_bayar"] = None

for ci in range(12):
    _, _, tgl_bayar_r, _, _ = RANTAI[ci]
    faktur_rantai[ci]["tgl_bayar"] = tgl_bayar_r

for ci, nama in enumerate(PELANGGAN):
    lst = by_pelanggan[nama]
    prev = None
    for f in lst:
        if f["tgl_bayar"] is not None:  # faktur rantai
            prev = f["tgl_bayar"]
            continue
        lag = rng.randint(1, 3)
        bayar = f["tgl_faktur"] + timedelta(days=lag)
        if prev is not None and bayar < prev:
            bayar = prev
        if ci < 11:  # normal C1..C11 harus SETELAH D(j+1)
            batas = RANTAI[ci + 1][2] + timedelta(days=1)
            if bayar < batas:
                bayar = batas
        elif ci == 11:  # normal C12 harus SEBELUM D12
            batas = RANTAI[11][2] - timedelta(days=1)
            if bayar > batas:
                bayar = batas
        if bayar > NOV30:
            bayar = NOV30
        assert bayar > f["tgl_faktur"], (f, bayar)
        assert bayar <= NOV30, (f, bayar)
        f["tgl_bayar"] = bayar
        prev = bayar
    # tanggal bayar tidak menurun mengikuti tanggal faktur
    bayars = [f["tgl_bayar"] for f in lst]
    assert bayars == sorted(bayars), (nama, bayars)

# ---------- Daftar Pembayaran menurut buku (199 baris) ----------
# pembayaran: dict(pelanggan, ditutup, tgl_bayar, tgl_catat, jumlah, lapping)
pembayaran = []
for f in faktur:
    if f["rantai_idx"] == 0:
        continue  # dicuri — tidak ada di buku
    if f["rantai_idx"] is not None:  # peristiwa rantai 2..12: menutup faktur sebelumnya
        ci = f["rantai_idx"]
        ditutup = faktur_rantai[ci - 1]["no"]
        jeda = RANTAI[ci][4]
        pembayaran.append({
            "pelanggan": f["pelanggan"], "ditutup": ditutup,
            "tgl_bayar": f["tgl_bayar"],
            "tgl_catat": f["tgl_bayar"] + timedelta(days=jeda),
            "jumlah": f["jumlah"], "lapping": True,
            "seharusnya": f["no"],
        })
    else:  # normal
        jeda = rng.randint(0, 2)
        catat = f["tgl_bayar"] + timedelta(days=jeda)
        if catat > NOV30:
            catat = NOV30
        pembayaran.append({
            "pelanggan": f["pelanggan"], "ditutup": f["no"],
            "tgl_bayar": f["tgl_bayar"], "tgl_catat": catat,
            "jumlah": f["jumlah"], "lapping": False,
            "seharusnya": f["no"],
        })

assert len(pembayaran) == 199, len(pembayaran)
# Urutan file: tanggal bayar, lalu tanggal faktur yang ditutup, lalu pelanggan
pembayaran.sort(key=lambda p: (p["tgl_bayar"], by_no[p["ditutup"]]["tgl_faktur"], p["pelanggan"]))
for i, p in enumerate(pembayaran, 1):
    p["no_bayar"] = f"BYR-{i:03d}"

# ---------- Simulasi "seharusnya" dalam urutan file + asersi rancangan ----------
tertutup = set()
hasil = []
for p in pembayaran:
    terbuka = [f for f in by_pelanggan[p["pelanggan"]] if f["no"] not in tertutup]
    seharusnya = min(terbuka, key=lambda f: (f["tgl_faktur"], f["no"]))
    assert seharusnya["no"] == p["seharusnya"], (p, seharusnya)
    assert seharusnya["tgl_faktur"] <= p["tgl_bayar"], (p, seharusnya)
    jeda = (p["tgl_catat"] - p["tgl_bayar"]).days
    cocok = "Ya" if seharusnya["no"] == p["ditutup"] else "Tidak"
    lapping = "Ya" if by_no[p["ditutup"]]["pelanggan"] != p["pelanggan"] else "Tidak"
    assert lapping == ("Ya" if p["lapping"] else "Tidak"), (p, lapping)
    assert lapping == ("Ya" if cocok == "Tidak" else "Tidak"), (p, cocok, lapping)
    assert p["jumlah"] == seharusnya["jumlah"], (p, seharusnya)
    if p["lapping"]:
        assert 7 <= jeda <= 14, (p, jeda)
    else:
        assert 0 <= jeda <= 2, (p, jeda)
    hasil.append({
        "no_bayar": p["no_bayar"], "pelanggan": p["pelanggan"],
        "jeda_hari": jeda, "faktur_seharusnya": seharusnya["no"],
        "faktur_ditutup": p["ditutup"], "cocok": cocok, "lapping": lapping,
        "nilai": p["jumlah"] if lapping == "Ya" else 0,
    })
    tertutup.add(p["ditutup"])

n_lapping = sum(1 for h in hasil if h["lapping"] == "Ya")
assert n_lapping == 11, n_lapping
assert len(hasil) - n_lapping == 188, len(hasil) - n_lapping

# Rantai berurutan tanggal; tiap pembayaran rantai menutup faktur pelanggan sebelumnya
lap = [p for p in pembayaran if p["lapping"]]
assert [p["tgl_bayar"] for p in lap] == sorted(p["tgl_bayar"] for p in lap), "rantai harus berurutan tanggal"
assert [p["pelanggan"] for p in lap] == [PELANGGAN[i] for i in range(1, 12)], [p["pelanggan"] for p in lap]
assert [p["ditutup"] for p in lap] == [faktur_rantai[i]["no"] for i in range(11)], [p["ditutup"] for p in lap]

# Tepat 1 faktur "Sudah" yang pembayarannya tidak ada sama sekali di buku
# (tidak ada baris pembayaran dari pelanggan itu pada tanggal bayar tersebut)
kunci_bayar = {(p["pelanggan"], p["tgl_bayar"]) for p in pembayaran}
dicuri = [f for f in faktur if (f["pelanggan"], f["tgl_bayar"]) not in kunci_bayar]
assert len(dicuri) == 1 and dicuri[0]["no"] == "FK-001", [f["no"] for f in dicuri]
# Faktur yang tidak pernah muncul sebagai "ditutup" di buku (harafiah): FK-120
tak_pernah_ditutup = [f for f in faktur if f["no"] not in {p["ditutup"] for p in pembayaran}]
assert [f["no"] for f in tak_pernah_ditutup] == ["FK-120"], [f["no"] for f in tak_pernah_ditutup]

TGL_AWAL = lap[0]["tgl_bayar"]
TGL_AKHIR = lap[-1]["tgl_bayar"]
TOTAL_DIGELAPKAN = faktur_rantai[0]["jumlah"]
REKAP = {
    "jumlah_lapping": n_lapping,
    "total_digelapkan": TOTAL_DIGELAPKAN,
    "tanggal_awal": TGL_AWAL.isoformat(),
    "tanggal_akhir": TGL_AKHIR.isoformat(),
    "pelanggan_dicuri": PELANGGAN[0],
    "faktur_dicuri": "FK-001",
}
print(f"Faktur: {len(faktur)}; Pembayaran buku: {len(pembayaran)} "
      f"(lapping {n_lapping}, normal {len(hasil) - n_lapping}); "
      f"dicuri {REKAP['faktur_dicuri']} Rp{TOTAL_DIGELAPKAN:,}; "
      f"pola {TGL_AWAL} s.d. {TGL_AKHIR}")

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-09 Office Quest"
wb.properties.creator = "Office Quest"


def judul_sheet(ws, judul, sub, note, ncols):
    last = get_column_letter(ncols)
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]; c.value = judul; c.font = title_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]; c.value = sub; c.font = sub_font
    c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 18
    ws.merge_cells(f"A3:{last}3")
    c = ws["A3"]; c.value = note
    c.font = Font(name="Calibri", size=10, italic=True, color=GREY)
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 28


def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h); c.font = head_font
        c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    ws.row_dimensions[row].height = 30


def section_row(ws, row, teks, ncols):
    last = get_column_letter(ncols)
    ws.merge_cells(f"A{row}:{last}{row}")
    c = ws.cell(row=row, column=1, value=teks); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 22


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
c = ws["A1"]; c.value = "X-09 — Forensik Piutang: Pola Lapping dan Kiting"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-09"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Dito"),
    ("Jenis", "Studi Kasus — Audit Forensik"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor \u2265 90"),
    ("Perkiraan", "Tidak ada rumus tunggal — ini penelusuran pola dari data transaksi mentah, seperti investigasi forensik sungguhan."),
]
r = 4
for label, val in info:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    a = ws.cell(row=r, column=1, value=label); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    b = ws.cell(row=r, column=3, value=val); b.font = body_font; b.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 30 if r == 10 else 18
    r += 1

r += 1  # 11 kosong
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Cerita"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value="Seorang kasir diduga menutup pencurian kas dengan lapping: pembayaran pelanggan B dipakai menutup piutang pelanggan A, pembayaran C menutup B, dan seterusnya — jadi tidak ada piutang yang terlihat macet, tapi selalu ada yang tertutup terlambat. Dito minta seluruh pembayaran dan faktur bulan November 2026 ditelusuri: faktur mana yang seharusnya ditutup tiap pembayaran, pembayaran mana yang lapping, dan berapa uang yang diduga digelapkan beserta rentang tanggal polanya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet \u201cAnalisis Lapping\u201d. Di sana ada 199 baris pembayaran (No Bayar sudah terisi, urutannya sama dengan Daftar Pembayaran di sheet \u201cData Transaksi\u201d). Lima kolom berikutnya masih kosong (sel kuning): Jeda Hari, Faktur yang Seharusnya Ditutup, Cocok?, Lapping?, dan Nilai — kolom A (No Bayar) dan kolom D (Faktur yang Ditutup menurut Buku) sudah terisi. Aturan deteksi lengkap ada di bawah (bagian \u201cAturan deteksi\u201d).", 44),
    ("2.  Isi Jeda Hari = Tanggal Catat di Buku \u2212 Tanggal Bayar — contoh untuk baris pertama: ='Data Transaksi'!E209-'Data Transaksi'!D209. Pembayaran normal dicatat 0\u20132 hari sesudah bayar; pembayaran lapping selalu dicatat 7\u201314 hari sesudah bayar.", 44),
    ("3.  Isi Faktur yang Seharusnya Ditutup: faktur TERTUA milik pelanggan pembayar yang masih terbuka pada tanggal bayar. Caranya: urutkan faktur pelanggan itu berdasarkan Tanggal Faktur; faktur yang sudah ditutup pembayaran sebelumnya (baris di atasnya di Daftar Pembayaran) dilewati; yang tertua di antara sisanya itulah jawabannya. Tulis nomor fakturnya (mis. FK-042).", 58),
    ("4.  Isi Cocok? — contoh: =IF(C5=D5,\"Ya\",\"Tidak\"). Isi Lapping? — contoh: =IF(E5=\"Tidak\",\"Ya\",\"Tidak\"). Pada data ini, \u201cTidak cocok\u201d berarti lapping: faktur yang ditutup milik pelanggan lain, sedangkan faktur seharusnya milik pembayar sendiri masih terbuka. Isi Nilai — contoh: =IF(F5=\"Ya\",'Data Transaksi'!F209,0) (Jumlah Dibayar bila lapping, 0 bila bukan).", 58),
    ("5.  Cari faktur yang uangnya diduga dicuri: faktur yang menurut pelanggan \u201cSudah bayar\u201d tetapi TIDAK ADA pembayaran dari pelanggan itu di Daftar Pembayaran — tidak ada baris pembayaran dari pelanggan itu pada tanggal bayar tersebut. Itulah pembayaran pertama rantai yang tidak pernah masuk buku. PERHATIAN: faktur terakhir rantai memang masih terbuka di buku karena pembayarannya dicatat menutup faktur pelanggan lain — itu BUKAN yang dicuri; yang dicuri adalah pembayaran yang tidak ada catatannya sama sekali.", 72),
    ("6.  Isi blok \u201cRekap\u201d di bawah tabel: \u201cJumlah pembayaran lapping\u201d dengan =COUNTIF(F5:F203,\"Ya\"); \u201cTotal nilai diduga digelapkan\u201d dengan jumlah faktur yang dicuri pada langkah 5 — BUKAN jumlah kolom G (kolom G hanya menjumlahkan pembayaran lapping yang tercatat, sedangkan yang digelapkan adalah pembayaran pertama yang tidak pernah masuk buku); \u201cTanggal awal pola lapping\u201d dengan =MINIFS('Data Transaksi'!D209:D407,'Analisis Lapping'!F5:F203,\"Ya\") dan \u201cTanggal akhir pola lapping\u201d dengan MAXIFS yang sama; \u201cPelanggan yang uangnya diduga dicuri\u201d dan \u201cNo faktur yang uangnya diduga dicuri\u201d ditulis sebagai teks.", 86),
    ("7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor \u2265 90 = lulus, hadiah 15.000 koin diberikan sekali.", 30),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Aturan deteksi (lengkap — pakai aturan ini saja)"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
rules = [
    "1.  Pembayaran normal menutup faktur tertua milik pelanggan itu sendiri (yang masih terbuka pada tanggal bayar) dan dicatat 0\u20132 hari sesudah tanggal bayar.",
    "2.  Pembayaran lapping menutup faktur milik pelanggan LAIN, sedangkan faktur tertua milik pembayar sendiri masih terbuka pada tanggal itu.",
    "3.  Pembayaran lapping selalu dicatat terlambat (7\u201314 hari sesudah tanggal bayar) — keterlambatan saja BUKAN bukti lapping; harus digabung dengan syarat nomor 2 (faktur yang ditutup milik pelanggan lain).",
    "4.  Uang yang diduga digelapkan adalah pembayaran pertama rantai: faktur yang statusnya \u201cSudah bayar\u201d menurut pelanggan tetapi tidak ada pembayaran dari pelanggan itu di Daftar Pembayaran. Nilainya = jumlah faktur itu — bukan jumlah kolom G pada sheet Analisis.",
    "5.  Rentang tanggal pola = tanggal bayar pembayaran lapping pertama s.d. terakhir dalam rantai (yang tercatat di buku).",
]
for s in rules:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 30; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah 5 kolom jawaban tiap pembayaran (199 baris) dan 6 angka Rekap. Satu sel salah mengurangi skor. Perhatikan: keterlambatan saja bukan bukti lapping; total yang digelapkan adalah jumlah faktur pertama rantai, bukan jumlah kolom G; dan tanggal awal/akhir pola diambil dari pembayaran lapping yang tercatat, bukan dari pembayaran yang dicuri.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Transaksi ----------
dt = wb.create_sheet("Data Transaksi")
dt.sheet_properties.pageSetUpPr.fitToPage = True
dt.page_setup.orientation = "landscape"; dt.page_setup.paperSize = dt.PAPERSIZE_A4
dt.page_setup.fitToWidth = 1; dt.page_setup.fitToHeight = 0
dt.print_title_rows = "1:5"
for i, w in enumerate([14, 24, 16, 18, 28, 18], 1):
    dt.column_dimensions[get_column_letter(i)].width = w
judul_sheet(dt, "Data Transaksi — Faktur dan Pembayaran (November 2026)",
            "X-09  •  Forensik Piutang: Pola Lapping dan Kiting  •  Pemberi: Dito",
            "Semua angka sudah terisi. Daftar Faktur: 200 faktur dari 20 pelanggan "
            "(masing-masing 10 faktur), November 2026. Daftar Pembayaran: 199 pembayaran "
            "menurut buku — satu pembayaran tidak pernah masuk buku. "
            "Jumlah tiap faktur kelipatan Rp100.000.",
            6)
section_row(dt, 4, "Daftar Faktur", 6)
header_row(dt, 5, ["No Faktur", "Pelanggan", "Tanggal Faktur", "Jumlah Faktur (Rp)",
                   "Status Bayar menurut Pelanggan", "Tanggal Bayar Pelanggan"])
for idx, f in enumerate(faktur, 1):
    rr = 5 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 1 else PatternFill("solid", fgColor=WHITE)
    vals = [f["no"], f["pelanggan"], f["tgl_faktur"], f["jumlah"], "Sudah", f["tgl_bayar"]]
    for col, v in enumerate(vals, 1):
        c = dt.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col in (1, 3, 5, 6) else "left")
        if col in (3, 6):
            c.number_format = date_fmt
        if col == 4:
            c.number_format = money_fmt
    dt.row_dimensions[rr].height = 16
dt.freeze_panes = "A6"
dt.auto_filter.ref = "A5:F205"

section_row(dt, 207, "Daftar Pembayaran (menurut buku)", 6)
header_row(dt, 208, ["No Bayar", "Pelanggan Pembayar", "No Faktur yang Ditutup",
                     "Tanggal Bayar", "Tanggal Catat di Buku", "Jumlah Dibayar (Rp)"])
for idx, p in enumerate(pembayaran, 1):
    rr = 208 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 1 else PatternFill("solid", fgColor=WHITE)
    vals = [p["no_bayar"], p["pelanggan"], p["ditutup"], p["tgl_bayar"], p["tgl_catat"], p["jumlah"]]
    for col, v in enumerate(vals, 1):
        c = dt.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col in (1, 3, 4, 5) else "left")
        if col in (4, 5):
            c.number_format = date_fmt
        if col == 6:
            c.number_format = money_fmt
    dt.row_dimensions[rr].height = 16
dt.auto_filter.ref = "A208:F407"

# ---------- Sheet 3: Analisis Lapping ----------
an = wb.create_sheet("Analisis Lapping")
an.sheet_properties.pageSetUpPr.fitToPage = True
an.page_setup.orientation = "landscape"; an.page_setup.paperSize = an.PAPERSIZE_A4
an.page_setup.fitToWidth = 1; an.page_setup.fitToHeight = 0
an.print_title_rows = "1:4"
for i, w in enumerate([13, 16, 30, 30, 10, 10, 18], 1):
    an.column_dimensions[get_column_letter(i)].width = w
judul_sheet(an, "Analisis Lapping — Telusuri Pembayaran",
            "X-09  •  Forensik Piutang: Pola Lapping dan Kiting  •  Pemberi: Dito",
            "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). "
            "Faktur yang seharusnya ditutup adalah faktur tertua milik pelanggan "
            "pembayar yang masih terbuka pada tanggal bayar.",
            7)
header_row(an, 4, ["No Bayar", "Jeda Hari (Bayar \u2192 Catat)",
                   "Faktur yang Seharusnya Ditutup", "Faktur yang Ditutup menurut Buku",
                   "Cocok?", "Lapping?", "Nilai (Rp)"])
yfill = PatternFill("solid", fgColor=YELLOW)
for idx, (p, h) in enumerate(zip(pembayaran, hasil), 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 1 else PatternFill("solid", fgColor=WHITE)
    c = an.cell(row=rr, column=1, value=p["no_bayar"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    for col in (2, 3, 5, 6, 7):
        c = an.cell(row=rr, column=col, value=None); c.font = body_font; c.fill = yfill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center")
    c = an.cell(row=rr, column=4, value=p["ditutup"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    an.cell(row=rr, column=7).number_format = money_fmt
    an.row_dimensions[rr].height = 16
an.freeze_panes = "A5"
an.auto_filter.ref = "A4:G203"

section_row(an, 205, "Rekap", 7)
rekap_rows = [
    ("Jumlah pembayaran lapping", REKAP["jumlah_lapping"], "0"),
    ("Total nilai diduga digelapkan (Rp)", REKAP["total_digelapkan"], money_fmt),
    ("Tanggal awal pola lapping", TGL_AWAL, date_fmt),
    ("Tanggal akhir pola lapping", TGL_AKHIR, date_fmt),
    ("Pelanggan yang uangnya diduga dicuri", REKAP["pelanggan_dicuri"], None),
    ("No faktur yang uangnya diduga dicuri", REKAP["faktur_dicuri"], None),
]
for i, (label, _val, fmt) in enumerate(rekap_rows):
    rr = 206 + i
    an.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    a = an.cell(row=rr, column=1, value=label); a.font = label_font
    a.fill = PatternFill("solid", fgColor=CREAM2); a.alignment = Alignment(vertical="center")
    an.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=7)
    c = an.cell(row=rr, column=3, value=None); c.font = body_font; c.fill = yfill; c.border = border
    c.alignment = Alignment(vertical="center", horizontal="center")
    if fmt:
        c.number_format = fmt
    an.row_dimensions[rr].height = 18

# ---------- meta.json ----------
meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "kode_tantangan": "X-09",
    "sheets": ["Instruksi", "Data Transaksi", "Analisis Lapping"],
    "skor_minimum": 90,
    "slug": "tantangan-ekstra-sulit-x-09-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-09",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-09 Office Quest",
    "type": "spreadsheet",
    "pembayaran_harapan": hasil,
    "rekap_harapan": REKAP,
}
wb.save(OUT)
print("Saved:", OUT)
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print("Saved:", META)
