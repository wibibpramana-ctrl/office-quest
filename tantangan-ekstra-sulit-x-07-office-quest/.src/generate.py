#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-07 Office Quest (xlsx).

Audit Payroll 500 Karyawan — sampel 60 karyawan, hitung ulang gaji satu bulan
dan bandingkan dengan hasil sistem baru. Pola + palet Forest Cream sama
seperti M-02-M-04/U-12/U-02/S-21. Generator ini juga menulis meta.json dari
data yang sama (satu sumber kebenaran).

Aturan hitung (sesuai brief X-07):
 1. Gaji Pokok Prorata = Gaji Pokok x (Hari Hadir / 22)
 2. Upah Lembur per Jam = Gaji Pokok / 173 (dibulatkan); Lembur Biasa =
    Jam Biasa x 1,5 x Upah per Jam; Lembur Hari Libur = Jam Libur x 2 x Upah
 3. Tunjangan Tidak Tetap diprorata seperti gaji pokok (resign/baru);
    Tunjangan Tetap TIDAK diprorata
 4. Gaji Bruto = Pokok Prorata + Tunjangan Tetap + Tunjangan Tidak Tetap
    (prorata) + Lembur Biasa + Lembur Hari Libur
 5. BPJS Kesehatan = 1% x (Pokok Prorata + Tunjangan Tetap), dasar maks
    12.000.000
 6. BPJS Ketenagakerjaan = 3% x (Pokok Prorata + Tunjangan Tetap)
 7. Biaya Jabatan = 5% x Gaji Bruto, maks 500.000/bulan
 8. PTKP/bulan: TK/0 4.500.000; K/0 4.875.000; K/1 5.250.000
 9. PPh 21 = 5% x MAKS(Bruto - BPJS Kes - BPJS Ket - Biaya Jabatan - PTKP, 0)
10. Gaji Bersih = Bruto - BPJS Kes - BPJS Ket - PPh 21
11. Selisih = Gaji Bersih (benar) - Hasil Sistem Baru
12. Semua nilai uang dibulatkan ke rupiah terdekat (ROUND_HALF_UP) tiap langkah.

Model "Hasil Sistem Baru" per penyebab (sistem memakai pipeline yang sama
dengan SATU/DUA kesalahan yang konsisten):
 - Benar: pipeline benar.
 - Lembur tidak terbayar: lembur Biasa dan Libur dianggap 0 (bruto dan
   potongan turunannya dihitung ulang dari bruto tanpa lembur).
 - Resign digaji penuh / Karyawan baru digaji penuh: tidak ada prorata
   (pokok + tunjangan tidak tetap dibayar penuh).
 - BPJS salah tarif: Kesehatan 2% dan Ketenagakerjaan 5% (batas 12 jt
   tetap dipakai); PPh dihitung dari BPJS sistem itu sendiri.
 - PPh 21 salah hitung: PPh = 5% x Gaji Bruto (tanpa pengurang apa pun).
 - Tunjangan tidak tetap tidak diprorata: pokok diprorata, tunjangan
   tidak tetap dibayar penuh.
 - Campuran (2 penyebab): kedua kesalahan diterapkan sekaligus.
"""
import json
import os
from decimal import Decimal, ROUND_HALF_UP

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-07-office-quest.xlsx")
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

HARI_KERJA = 22
PTKP = {"TK/0": 4_500_000, "K/0": 4_875_000, "K/1": 5_250_000}

PENYEBAB_LABEL = {
    "Benar": "Benar",
    "Lembur": "Lembur tidak terbayar",
    "Resign": "Resign digaji penuh",
    "Baru": "Karyawan baru digaji penuh",
    "BPJS": "BPJS salah tarif",
    "PPh": "PPh 21 salah hitung",
    "Tunjangan": "Tunjangan tidak tetap tidak diprorata",
    "Campuran": "Campuran (2 penyebab)",
}

# (nama, ptkp, gaji_pokok, tunj_tetap, tunj_tidak_tetap, hadir,
#  lembur_jam_biasa, lembur_jam_libur, status, penyebab, campuran)
DATA = [
    ("Agus Setiawan", "TK/0", 4_000_000, 500_000, 0, 22, 0, 0, "Aktif", "Benar", None),
    ("Budi Santoso", "K/0", 6_500_000, 750_000, 500_000, 22, 6, 0, "Aktif", "Benar", None),
    ("Citra Lestari", "TK/0", 5_000_000, 600_000, 250_000, 22, 4, 2, "Aktif", "Benar", None),
    ("Dewi Anggraini", "K/1", 8_000_000, 1_000_000, 750_000, 22, 8, 0, "Aktif", "Benar", None),
    ("Eko Prasetyo", "TK/0", 7_500_000, 800_000, 0, 22, 0, 4, "Aktif", "Benar", None),
    ("Fitri Handayani", "K/0", 9_000_000, 1_200_000, 1_000_000, 22, 10, 2, "Aktif", "Benar", None),
    ("Hadi Gunawan", "TK/0", 12_000_000, 1_500_000, 500_000, 22, 5, 0, "Aktif", "Benar", None),
    ("Indra Lesmana", "K/1", 4_500_000, 500_000, 0, 22, 0, 0, "Aktif", "Benar", None),
    ("Joko Susilo", "TK/0", 10_000_000, 1_000_000, 0, 22, 12, 0, "Aktif", "Benar", None),
    ("Kartika Sari", "K/0", 5_500_000, 700_000, 300_000, 22, 3, 3, "Aktif", "Benar", None),
    ("Lina Marlina", "TK/0", 6_000_000, 800_000, 400_000, 22, 8, 0, "Aktif", "Lembur", None),
    ("Maya Kusuma", "K/0", 7_000_000, 900_000, 0, 22, 0, 6, "Aktif", "Lembur", None),
    ("Nadia Putri", "TK/0", 5_500_000, 600_000, 500_000, 22, 10, 4, "Aktif", "Lembur", None),
    ("Putri Ayu Lestari", "K/1", 9_500_000, 1_100_000, 600_000, 22, 6, 2, "Aktif", "Lembur", None),
    ("Ratna Dewi", "TK/0", 8_500_000, 1_000_000, 0, 22, 14, 0, "Aktif", "Lembur", None),
    ("Rizky Ananda", "K/0", 4_500_000, 500_000, 250_000, 22, 5, 5, "Aktif", "Lembur", None),
    ("Sinta Maharani", "TK/0", 11_000_000, 1_400_000, 800_000, 22, 7, 3, "Aktif", "Lembur", None),
    ("Tono Saputra", "K/1", 6_500_000, 750_000, 0, 22, 9, 1, "Aktif", "Lembur", None),
    ("Wulan Sari", "TK/0", 5_000_000, 550_000, 350_000, 22, 4, 6, "Aktif", "Lembur", None),
    ("Andi Wijaya", "TK/0", 6_000_000, 700_000, 600_000, 11, 0, 0, "Resign 15 Nov", "Resign", None),
    ("Bambang Sutrisno", "K/0", 8_000_000, 900_000, 500_000, 13, 4, 0, "Resign 18 Nov", "Resign", None),
    ("Dedi Supriadi", "TK/0", 5_000_000, 600_000, 0, 6, 0, 2, "Resign 8 Nov", "Resign", None),
    ("Dian Cahyono", "K/1", 10_000_000, 1_200_000, 1_000_000, 15, 3, 0, "Resign 21 Nov", "Resign", None),
    ("Fajar Nugroho", "TK/0", 7_500_000, 800_000, 750_000, 9, 0, 0, "Resign 12 Nov", "Resign", None),
    ("Gita Permata", "K/0", 4_500_000, 500_000, 250_000, 7, 2, 0, "Resign 10 Nov", "Resign", None),
    ("Hana Wijayanti", "TK/0", 9_000_000, 1_000_000, 500_000, 12, 0, 4, "Resign 16 Nov", "Resign", None),
    ("Hendra Saputra", "K/0", 5_500_000, 650_000, 400_000, 14, 0, 0, "Baru 11 Nov", "Baru", None),
    ("Irfan Hakim", "TK/0", 6_500_000, 700_000, 0, 9, 5, 0, "Baru 18 Nov", "Baru", None),
    ("Joko Prasetyo", "K/1", 8_500_000, 950_000, 600_000, 16, 0, 2, "Baru 8 Nov", "Baru", None),
    ("Kusuma Wardani", "TK/0", 4_000_000, 500_000, 300_000, 11, 0, 0, "Baru 15 Nov", "Baru", None),
    ("Lukman Hakim", "K/0", 7_000_000, 850_000, 500_000, 8, 3, 0, "Baru 19 Nov", "Baru", None),
    ("Muhammad Rizky", "TK/0", 10_500_000, 1_300_000, 750_000, 18, 0, 0, "Baru 5 Nov", "Baru", None),
    ("Nina Zatul", "K/1", 5_000_000, 600_000, 0, 13, 0, 3, "Baru 13 Nov", "Baru", None),
    ("Agus Salim", "TK/0", 7_000_000, 800_000, 500_000, 22, 6, 0, "Aktif", "BPJS", None),
    ("Bambang Riyanto", "K/0", 9_000_000, 1_100_000, 0, 22, 0, 5, "Aktif", "BPJS", None),
    ("Dewi Sartika", "TK/0", 12_000_000, 2_000_000, 1_000_000, 22, 4, 0, "Aktif", "BPJS", None),
    ("Eko Saputra", "K/1", 6_000_000, 750_000, 250_000, 22, 8, 2, "Aktif", "BPJS", None),
    ("Fitri Rahmawati", "TK/0", 5_000_000, 600_000, 0, 22, 0, 0, "Aktif", "BPJS", None),
    ("Gunawan Setiawan", "K/0", 8_000_000, 900_000, 750_000, 22, 10, 0, "Aktif", "BPJS", None),
    ("Hartono Wijaya", "TK/0", 11_500_000, 1_400_000, 500_000, 22, 5, 5, "Aktif", "BPJS", None),
    ("Intan Permata", "K/1", 4_500_000, 550_000, 300_000, 22, 2, 0, "Aktif", "BPJS", None),
    ("Jaka Santoso", "TK/0", 10_000_000, 1_250_000, 0, 22, 0, 8, "Aktif", "BPJS", None),
    ("Kurniawan Adi", "TK/0", 6_500_000, 700_000, 400_000, 22, 7, 0, "Aktif", "PPh", None),
    ("Lestari Ningsih", "K/0", 8_500_000, 1_000_000, 600_000, 22, 0, 4, "Aktif", "PPh", None),
    ("Mahmud Hidayat", "TK/0", 5_500_000, 650_000, 0, 22, 9, 1, "Aktif", "PPh", None),
    ("Nurul Hidayah", "K/1", 12_000_000, 1_600_000, 900_000, 22, 6, 0, "Aktif", "PPh", None),
    ("Oktavia Rani", "TK/0", 7_500_000, 850_000, 500_000, 22, 0, 6, "Aktif", "PPh", None),
    ("Prasetyo Nugroho", "K/0", 9_500_000, 1_150_000, 0, 22, 11, 2, "Aktif", "PPh", None),
    ("Queena Salsabila", "TK/0", 4_000_000, 500_000, 250_000, 22, 3, 0, "Aktif", "PPh", None),
    ("Rudi Hartono", "TK/0", 6_000_000, 700_000, 800_000, 10, 0, 0, "Resign 14 Nov", "Tunjangan", None),
    ("Sari Wulandari", "K/0", 8_000_000, 900_000, 1_000_000, 12, 2, 0, "Resign 17 Nov", "Tunjangan", None),
    ("Taufik Hidayat", "TK/0", 5_000_000, 600_000, 500_000, 8, 0, 0, "Baru 19 Nov", "Tunjangan", None),
    ("Ulfa Khairunnisa", "K/1", 9_000_000, 1_050_000, 750_000, 15, 0, 3, "Baru 9 Nov", "Tunjangan", None),
    ("Vera Anggraini", "TK/0", 7_000_000, 800_000, 600_000, 11, 4, 0, "Resign 15 Nov", "Tunjangan", None),
    ("Wawan Setiawan", "TK/0", 7_500_000, 850_000, 600_000, 13, 5, 0, "Resign 18 Nov", "Campuran", ("Resign", "BPJS")),
    ("Yanti Susanti", "K/0", 6_000_000, 700_000, 0, 22, 8, 2, "Aktif", "Campuran", ("Lembur", "PPh")),
    ("Zainal Abidin", "TK/0", 10_000_000, 1_200_000, 800_000, 9, 0, 0, "Baru 17 Nov", "Campuran", ("Baru", "PPh")),
    ("Ani Rahmawati", "K/1", 5_500_000, 650_000, 400_000, 22, 6, 4, "Aktif", "Campuran", ("Lembur", "BPJS")),
    ("Budi Hartono", "TK/0", 8_500_000, 950_000, 500_000, 14, 0, 0, "Resign 19 Nov", "Campuran", ("Resign", "PPh")),
    ("Candra Kirana", "K/0", 9_000_000, 1_000_000, 750_000, 11, 3, 0, "Baru 16 Nov", "Campuran", ("Baru", "BPJS")),
]


def rhu(x):
    """Bulat ke rupiah terdekat, ROUND_HALF_UP."""
    return int(Decimal(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def pipeline(gaji_pokok, tunj_tetap, tunj_tidak_tetap, hadir, jam_biasa, jam_libur,
             ptkp, prorata_pokok=True, prorata_tunjangan=True, lembur=True,
             bpjs_kes_rate=Decimal("0.01"), bpjs_ket_rate=Decimal("0.03"),
             pph_mode="normal"):
    pokok = rhu(Decimal(gaji_pokok) * hadir / HARI_KERJA) if prorata_pokok else gaji_pokok
    upah = rhu(Decimal(gaji_pokok) / 173)
    lb = rhu(Decimal(jam_biasa) * Decimal("1.5") * upah) if lembur else 0
    ll = rhu(Decimal(jam_libur) * 2 * upah) if lembur else 0
    ttt = rhu(Decimal(tunj_tidak_tetap) * hadir / HARI_KERJA) if prorata_tunjangan else tunj_tidak_tetap
    bruto = pokok + tunj_tetap + ttt + lb + ll
    dasar = pokok + tunj_tetap
    kes = rhu(bpjs_kes_rate * min(dasar, 12_000_000))
    ket = rhu(bpjs_ket_rate * dasar)
    bj = rhu(min(Decimal("0.05") * bruto, Decimal(500_000)))
    ptkp_bulan = PTKP[ptkp]
    if pph_mode == "normal":
        pph = rhu(Decimal("0.05") * max(bruto - kes - ket - bj - ptkp_bulan, 0))
    else:  # 'bruto' — sistem salah: 5% x gaji bruto tanpa pengurang
        pph = rhu(Decimal("0.05") * bruto)
    bersih = bruto - kes - ket - pph
    return {
        "pokok_prorata": pokok, "lembur_biasa": lb, "lembur_libur": ll,
        "tunjangan_tidak_tetap_prorata": ttt, "gaji_bruto": bruto,
        "bpjs_kesehatan": kes, "bpjs_ketenagakerjaan": ket,
        "biaya_jabatan": bj, "ptkp_per_bulan": ptkp_bulan, "pph21": pph,
        "gaji_bersih": bersih,
    }


def sistem_kwargs(penyebab, campuran):
    """Kembalikan override pipeline untuk 'Hasil Sistem Baru'."""
    kw = {}
    komps = list(campuran) if campuran else [penyebab]
    for k in komps:
        if k == "Lembur":
            kw["lembur"] = False
        elif k in ("Resign", "Baru"):
            kw["prorata_pokok"] = False
            kw["prorata_tunjangan"] = False
        elif k == "BPJS":
            kw["bpjs_kes_rate"] = Decimal("0.02")
            kw["bpjs_ket_rate"] = Decimal("0.05")
        elif k == "PPh":
            kw["pph_mode"] = "bruto"
        elif k == "Tunjangan":
            kw["prorata_tunjangan"] = False
    return kw


def hitung_semua():
    out = []
    for (nama, ptkp, gaji, tt, ttt, hadir, jb, jl, status, penyebab, campuran) in DATA:
        benar = pipeline(gaji, tt, ttt, hadir, jb, jl, ptkp)
        sistem = pipeline(gaji, tt, ttt, hadir, jb, jl, ptkp, **sistem_kwargs(penyebab, campuran))
        selisih = benar["gaji_bersih"] - sistem["gaji_bersih"]
        label = PENYEBAB_LABEL[penyebab]
        detail = None
        if campuran:
            detail = " + ".join(PENYEBAB_LABEL[c] for c in campuran)
        out.append({
            "nama": nama, "status_ptkp": ptkp, "gaji_pokok": gaji,
            "tunjangan_tetap": tt, "tunjangan_tidak_tetap": ttt,
            "hari_hadir": hadir, "lembur_jam_biasa": jb, "lembur_jam_libur": jl,
            "status_kepegawaian": status, "hasil_sistem": sistem["gaji_bersih"],
            **benar, "selisih": selisih, "penyebab": label,
            "penyebab_detail": detail,
        })
    return out


HASIL = hitung_semua()

# ---------- Asersi rancangan (gagal keras bila angka melanggar syarat) ----------
assert len(DATA) == 60, len(DATA)
assert len({d[0] for d in DATA}) == 60, "nama tidak unik"
assert set(PTKP) <= {d[1] for d in DATA}, "ketiga status PTKP harus dipakai"
assert all(4_000_000 <= d[2] <= 12_000_000 and d[2] % 100_000 == 0 for d in DATA), "gaji pokok"
assert all(d[3] % 50_000 == 0 and d[4] % 50_000 == 0 for d in DATA), "tunjangan"
assert all(0 < d[5] <= 22 for d in DATA), "hari hadir"
from collections import Counter
cnt = Counter(PENYEBAB_LABEL[d[9]] for d in DATA)  # dihitung dengan LABEL (sama seperti meta karyawan_harapan)
assert cnt == {"Benar": 10, "Lembur tidak terbayar": 9, "Resign digaji penuh": 7,
               "Karyawan baru digaji penuh": 7, "BPJS salah tarif": 9,
               "PPh 21 salah hitung": 7, "Tunjangan tidak tetap tidak diprorata": 5,
               "Campuran (2 penyebab)": 6}, dict(cnt)
assert any(h["pokok_prorata"] + h["tunjangan_tetap"] > 12_000_000 for h in HASIL), "butuh kasus batas BPJS 12jt"
assert any(h["pph21"] == 0 for h in HASIL), "butuh kasus PPh 21 = 0"
for h in HASIL:
    if h["penyebab"] == "Benar":
        assert h["selisih"] == 0, h["nama"]
    else:
        assert h["selisih"] != 0, h["nama"]
JUMLAH_SALAH = sum(1 for h in HASIL if h["selisih"] != 0)
TOTAL_SELISIH = sum(h["selisih"] for h in HASIL)
TOTAL_KURANG = sum(h["selisih"] for h in HASIL if h["selisih"] > 0)
TOTAL_LEBIH = -sum(h["selisih"] for h in HASIL if h["selisih"] < 0)
assert TOTAL_SELISIH == TOTAL_KURANG - TOTAL_LEBIH

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-07 Office Quest"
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
c = ws["A1"]; c.value = "X-07 — Audit Payroll 500 Karyawan"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-07"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Bu Olla"),
    ("Jenis", "Studi Kasus — Audit Payroll"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 90"),
    ("Perkiraan", "Tantangan HR tersulit di katalog; semua aturan hitung ditulis lengkap di brief, yang diuji ketelitian menerapkannya ke banyak kasus sekaligus."),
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
c = ws.cell(row=r, column=1, value="Perusahaan dengan 500 karyawan baru mengganti sistem payroll dan bulan pertama hasilnya diprotes ramai-ramai: ada lembur yang tidak terbayar, ada karyawan yang resign di tengah bulan tapi digaji penuh, dan ada potongan BPJS yang salah tarif. Bu Olla minta sampel 60 karyawan dihitung ulang satu per satu — gaji yang benar, selisihnya dengan hasil sistem baru, dan penyebab tiap selisih — supaya yang salah bayar bisa diperbaiki sebelum gajian berikutnya.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    ("1.  Buka sheet “Hitung Gaji”. Di sana ada 60 karyawan (Nama sudah terisi, urutannya sama dengan sheet “Data Karyawan”). Tiga belas kolom berikutnya masih kosong (sel kuning): Gaji Pokok Prorata, Lembur Biasa, Lembur Hari Libur, Tunjangan Tidak Tetap, Gaji Bruto, BPJS Kesehatan, BPJS Ketenagakerjaan, Biaya Jabatan, PTKP per Bulan, PPh 21, Gaji Bersih, Selisih vs Sistem, dan Penyebab. Aturan hitung lengkap ada di bawah (bagian “Aturan hitung”).", 44),
    ("2.  Isi Gaji Pokok Prorata = Gaji Pokok × Hari Hadir ÷ Hari Kerja Sebulan, dibulatkan ke rupiah terdekat — contoh untuk baris pertama: =ROUND('Data Karyawan'!C5*'Data Karyawan'!G5/'Data Karyawan'!F5,0). Karyawan Aktif hadir penuh 22/22, jadi gajinya utuh; yang resign atau baru masuk diprorata.", 44),
    ("3.  Isi Lembur Biasa dan Lembur Hari Libur. Upah lembur per jam = Gaji Pokok ÷ 173, dibulatkan dulu ke rupiah terdekat; Lembur Biasa = Jam Biasa × 1,5 × upah per jam; Lembur Hari Libur = Jam Libur × 2 × upah per jam — contoh: =ROUND('Data Karyawan'!H5*1.5*ROUND('Data Karyawan'!C5/173,0),0) dan =ROUND('Data Karyawan'!I5*2*ROUND('Data Karyawan'!C5/173,0),0).", 58),
    ("4.  Isi Tunjangan Tidak Tetap (sesudah prorata) — contoh: =ROUND('Data Karyawan'!E5*'Data Karyawan'!G5/'Data Karyawan'!F5,0). Perhatian: Tunjangan Tetap TIDAK diprorata, tetap dibayar penuh walau karyawan resign atau baru masuk.", 44),
    ("5.  Isi Gaji Bruto = Gaji Pokok Prorata + Tunjangan Tetap + Tunjangan Tidak Tetap + Lembur Biasa + Lembur Hari Libur — contoh: =B5+C5+D5+E5+'Data Karyawan'!D5.", 30),
    ("6.  Isi BPJS Kesehatan = 1% × (Gaji Pokok Prorata + Tunjangan Tetap), dasarnya maksimal 12.000.000 — contoh: =ROUND(1%*MIN(B5+'Data Karyawan'!D5,12000000),0). Isi BPJS Ketenagakerjaan = 3% × (Gaji Pokok Prorata + Tunjangan Tetap) — contoh: =ROUND(3%*(B5+'Data Karyawan'!D5),0).", 58),
    ("7.  Isi Biaya Jabatan = 5% × Gaji Bruto, maksimal 500.000 — contoh: =ROUND(MIN(5%*F5,500000),0). Isi PTKP per Bulan dari Status PTKP — contoh: =IF('Data Karyawan'!B5=\"TK/0\",4500000,IF('Data Karyawan'!B5=\"K/0\",4875000,5250000)).", 44),
    ("8.  Isi PPh 21 = 5% × MAKS(Gaji Bruto − BPJS Kesehatan − BPJS Ketenagakerjaan − Biaya Jabatan − PTKP, 0) — contoh: =ROUND(5%*MAX(F5-G5-H5-I5-J5,0),0). Bila hasilnya negatif, PPh 21-nya 0: ada karyawan yang memang tidak kena pajak.", 44),
    ("9.  Isi Gaji Bersih = Gaji Bruto − BPJS Kesehatan − BPJS Ketenagakerjaan − PPh 21 — contoh: =F5-G5-H5-K5. Isi Selisih vs Sistem = Gaji Bersih − Hasil Sistem Baru — contoh: =L5-'Data Karyawan'!K5. Selisih positif berarti sistem kurang bayar, negatif berarti sistem lebih bayar.", 44),
    ("10.  Isi Penyebab dengan SATU penyebab dari daftar yang diizinkan (lihat bagian “Penyebab yang diizinkan” di bawah): “Benar” bila selisihnya 0; bila tidak 0, pilih penyebab yang paling cocok — tulis teksnya persis seperti di daftar.", 44),
    ("11.  Di blok “Rekap” di bawah tabel, isi “Jumlah karyawan yang sistemnya salah” dengan =COUNTIF(M5:M64,\"<>0\"), “Total Selisih” dengan =SUM(M5:M64), “Total Kurang Bayar” dengan =SUMIF(M5:M64,\">0\"), dan “Total Lebih Bayar” dengan =-SUMIF(M5:M64,\"<0\"). Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 90 = lulus, hadiah 15.000 koin diberikan sekali.", 58),
]
for s, h in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = h; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Aturan hitung (lengkap — pakai aturan ini saja)"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
rules = [
    "1.  Gaji Pokok Prorata = Gaji Pokok × (Hari Hadir ÷ Hari Kerja Sebulan). Karyawan Aktif hadir penuh (22/22).",
    "2.  Upah Lembur per Jam = Gaji Pokok ÷ 173, dibulatkan ke rupiah terdekat. Lembur Biasa = Jam Biasa × 1,5 × Upah per Jam. Lembur Hari Libur = Jam Libur × 2 × Upah per Jam.",
    "3.  Tunjangan Tidak Tetap dibayar penuh hanya untuk karyawan sebulan penuh; untuk yang resign atau baru masuk diprorata dengan cara yang sama seperti gaji pokok (× Hari Hadir ÷ Hari Kerja Sebulan). Tunjangan Tetap TIDAK diprorata — tetap dibayar penuh.",
    "4.  Gaji Bruto = Gaji Pokok Prorata + Tunjangan Tetap + Tunjangan Tidak Tetap (sesudah prorata) + Lembur Biasa + Lembur Hari Libur.",
    "5.  BPJS Kesehatan = 1% × (Gaji Pokok Prorata + Tunjangan Tetap); bila jumlah di dalam kurung di atas 12.000.000, pakai 12.000.000 sebagai dasar.",
    "6.  BPJS Ketenagakerjaan = 3% × (Gaji Pokok Prorata + Tunjangan Tetap) — JHT 2% + JP 1%. JKK dan JKM ditanggung perusahaan, tidak dipotong dari gaji.",
    "7.  Biaya Jabatan = 5% × Gaji Bruto, maksimal 500.000 per bulan.",
    "8.  PTKP per bulan: TK/0 = 54.000.000 ÷ 12 = 4.500.000; K/0 = 58.500.000 ÷ 12 = 4.875.000; K/1 = 63.000.000 ÷ 12 = 5.250.000.",
    "9.  PPh 21 = 5% × MAKS(Gaji Bruto − BPJS Kesehatan − BPJS Ketenagakerjaan − Biaya Jabatan − PTKP per bulan, 0).",
    "10.  Gaji Bersih = Gaji Bruto − BPJS Kesehatan − BPJS Ketenagakerjaan − PPh 21.",
    "11.  Selisih = Gaji Bersih (hitungan benar) − Hasil Sistem Baru. Positif = sistem kurang bayar; negatif = sistem lebih bayar.",
    "12.  Pembulatan: semua nilai uang dibulatkan ke rupiah terdekat (ROUND_HALF_UP) pada tiap langkah hitungan — contohnya di Excel: ROUND(...,0). Pembagi 173 membuat upah lembur tidak bulat, jadi pembulatan di tiap langkah itu penting.",
]
for s in rules:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 30; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Penyebab yang diizinkan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value="“Benar” (selisih 0) • “Lembur tidak terbayar” • “Resign digaji penuh” • “Karyawan baru digaji penuh” • “BPJS salah tarif” • “PPh 21 salah hitung” • “Tunjangan tidak tetap tidak diprorata” • “Campuran (2 penyebab)” (bila dua kesalahan sekaligus). Tulis teksnya persis seperti di daftar ini.")
c.font = body_font; c.alignment = wrap; r += 3
ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah 13 kolom hitungan tiap karyawan (60 baris), kolom Penyebab, dan 4 angka Rekap. Satu sel salah mengurangi skor. Perhatikan pembulatan di tiap langkah dan batas-batasnya (dasar BPJS Kesehatan maksimal 12.000.000, Biaya Jabatan maksimal 500.000, PPh 21 tidak boleh negatif).")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Karyawan ----------
dk = wb.create_sheet("Data Karyawan")
dk.sheet_properties.pageSetUpPr.fitToPage = True
dk.page_setup.orientation = "landscape"; dk.page_setup.paperSize = dk.PAPERSIZE_A4
dk.page_setup.fitToWidth = 1; dk.page_setup.fitToHeight = 1
dk.print_title_rows = "1:4"
for i, w in enumerate([22, 12, 16, 16, 20, 13, 12, 15, 15, 18, 18], 1):
    dk.column_dimensions[get_column_letter(i)].width = w
judul_sheet(dk, "Data Karyawan — Sampel 60 Karyawan (November 2026)",
            "X-07  •  Audit Payroll 500 Karyawan  •  Pemberi: Bu Olla",
            "Semua angka sudah terisi. Hari Kerja Sebulan sama untuk semua karyawan (22 hari). "
            "“Hasil Sistem Baru” adalah gaji bersih menurut sistem payroll baru — sebagian benar, sebagian salah.",
            11)
headers_dk = ["Nama", "Status PTKP", "Gaji Pokok (Rp)", "Tunjangan Tetap (Rp)",
              "Tunjangan Tidak Tetap (Rp)", "Hari Kerja Sebulan", "Hari Hadir",
              "Lembur Jam Biasa", "Lembur Hari Libur", "Status Kepegawaian",
              "Hasil Sistem Baru (Rp)"]
header_row(dk, 4, headers_dk)
for idx, h in enumerate(HASIL, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 1 else PatternFill("solid", fgColor=WHITE)
    vals = [h["nama"], h["status_ptkp"], h["gaji_pokok"], h["tunjangan_tetap"],
            h["tunjangan_tidak_tetap"], HARI_KERJA, h["hari_hadir"],
            h["lembur_jam_biasa"], h["lembur_jam_libur"], h["status_kepegawaian"],
            h["hasil_sistem"]]
    for col, v in enumerate(vals, 1):
        c = dk.cell(row=rr, column=col, value=v); c.font = body_font; c.fill = fill; c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col in (2, 6, 7, 8, 9, 10) else "left")
        if col in (3, 4, 5, 11):
            c.number_format = money_fmt
    dk.row_dimensions[rr].height = 16
dk.freeze_panes = "A5"
dk.auto_filter.ref = f"A4:K{4 + len(HASIL)}"

# ---------- Sheet 3: Hitung Gaji ----------
hg = wb.create_sheet("Hitung Gaji")
hg.sheet_properties.pageSetUpPr.fitToPage = True
hg.page_setup.orientation = "landscape"; hg.page_setup.paperSize = hg.PAPERSIZE_A4
hg.page_setup.fitToWidth = 1; hg.page_setup.fitToHeight = 1
hg.print_title_rows = "1:4"
for i, w in enumerate([22, 17, 15, 15, 19, 16, 16, 19, 15, 15, 13, 16, 16, 32], 1):
    hg.column_dimensions[get_column_letter(i)].width = w
judul_sheet(hg, "Hitung Gaji — Hitung Ulang 60 Karyawan",
            "X-07  •  Audit Payroll 500 Karyawan  •  Pemberi: Bu Olla",
            "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). "
            "Semua nilai uang dibulatkan ke rupiah terdekat pada tiap langkah.",
            14)
headers_hg = ["Nama", "Gaji Pokok Prorata (Rp)", "Lembur Biasa (Rp)", "Lembur Hari Libur (Rp)",
              "Tunjangan Tidak Tetap (Rp)", "Gaji Bruto (Rp)", "BPJS Kesehatan (Rp)",
              "BPJS Ketenagakerjaan (Rp)", "Biaya Jabatan (Rp)", "PTKP per Bulan (Rp)",
              "PPh 21 (Rp)", "Gaji Bersih (Rp)", "Selisih vs Sistem (Rp)", "Penyebab"]
header_row(hg, 4, headers_hg)
for idx, h in enumerate(HASIL, 1):
    rr = 4 + idx
    fill = PatternFill("solid", fgColor=CREAM) if idx % 2 == 1 else PatternFill("solid", fgColor=WHITE)
    c = hg.cell(row=rr, column=1, value=h["nama"]); c.font = body_font; c.fill = fill; c.border = border
    c.alignment = Alignment(vertical="center")
    for col in range(2, 15):
        c = hg.cell(row=rr, column=col); c.font = body_font
        c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
        c.alignment = Alignment(vertical="center", horizontal="center" if col == 14 else "right")
        if col <= 13:
            c.number_format = money_fmt
    hg.row_dimensions[rr].height = 16
hg.freeze_panes = "A5"
hg.auto_filter.ref = f"A4:N{4 + len(HASIL)}"

# Blok Rekap (baris 66 heading, 67-70 isi; baris 65 kosong pemisah)
r = 66
hg.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
c = hg.cell(row=r, column=1, value="Rekap"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
hg.row_dimensions[r].height = 22
rekap_rows = [
    ("Jumlah karyawan yang sistemnya salah", "jumlah"),
    ("Total Selisih (benar − sistem)", "total"),
    ("Total Kurang Bayar (sistem membayar kurang; jumlah selisih positif)", "kurang"),
    ("Total Lebih Bayar (sistem membayar lebih; tulis sebagai angka POSITIF)", "lebih"),
]
for label, _key in rekap_rows:
    r += 1
    c = hg.cell(row=r, column=1, value=label); c.font = label_font
    c.fill = PatternFill("solid", fgColor=CREAM2); c.alignment = Alignment(vertical="center", wrap_text=True)
    c.border = border
    a = hg.cell(row=r, column=2); a.font = body_font
    a.fill = PatternFill("solid", fgColor=YELLOW); a.border = border
    a.number_format = money_fmt; a.alignment = Alignment(vertical="center", horizontal="right")
    hg.row_dimensions[r].height = 60 if len(label) > 40 else 30

wb.save(OUT)
print("Saved:", OUT)

# ---------- meta.json ----------
karyawan_harapan = []
for h in HASIL:
    karyawan_harapan.append({
        "nama": h["nama"], "status_ptkp": h["status_ptkp"],
        "gaji_pokok": h["gaji_pokok"], "tunjangan_tetap": h["tunjangan_tetap"],
        "tunjangan_tidak_tetap": h["tunjangan_tidak_tetap"],
        "hari_hadir": h["hari_hadir"],
        "lembur_jam_biasa": h["lembur_jam_biasa"],
        "lembur_jam_libur": h["lembur_jam_libur"],
        "status_kepegawaian": h["status_kepegawaian"],
        "hasil_sistem": h["hasil_sistem"],
        "pokok_prorata": h["pokok_prorata"],
        "lembur_biasa": h["lembur_biasa"], "lembur_libur": h["lembur_libur"],
        "tunjangan_tidak_tetap_prorata": h["tunjangan_tidak_tetap_prorata"],
        "gaji_bruto": h["gaji_bruto"],
        "bpjs_kesehatan": h["bpjs_kesehatan"],
        "bpjs_ketenagakerjaan": h["bpjs_ketenagakerjaan"],
        "biaya_jabatan": h["biaya_jabatan"],
        "ptkp_per_bulan": h["ptkp_per_bulan"], "pph21": h["pph21"],
        "gaji_bersih": h["gaji_bersih"], "selisih": h["selisih"],
        "penyebab": h["penyebab"], "penyebab_detail": h["penyebab_detail"],
    })
meta = {
    "format": "xlsx",
    "hadiah_koin": 15000,
    "karyawan_harapan": karyawan_harapan,
    "kode_tantangan": "X-07",
    "rekap_harapan": {
        "jumlah_salah": JUMLAH_SALAH,
        "total_selisih": TOTAL_SELISIH,
        "total_kurang_bayar": TOTAL_KURANG,
        "total_lebih_bayar": TOTAL_LEBIH,
    },
    "jumlah_per_penyebab": dict(sorted(cnt.items())),
    "sheets": ["Instruksi", "Data Karyawan", "Hitung Gaji"],
    "skor_minimum": 90,
    "slug": "tantangan-ekstra-sulit-x-07-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-07",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-07 Office Quest",
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print("Saved:", META)
print(f"60 karyawan; jumlah salah={JUMLAH_SALAH}; total selisih={TOTAL_SELISIH:,}; "
      f"kurang bayar={TOTAL_KURANG:,}; lebih bayar={TOTAL_LEBIH:,}")
print("Per penyebab:", dict(sorted(cnt.items())))
print("Kasus batas BPJS>12jt:", [h["nama"] for h in HASIL if h["pokok_prorata"] + h["tunjangan_tetap"] > 12_000_000])
print("Kasus PPh 21 = 0:", [h["nama"] for h in HASIL if h["pph21"] == 0])
