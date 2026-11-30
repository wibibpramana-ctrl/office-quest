#!/usr/bin/env python3
"""Generator: Tantangan Ekstra Sulit X-25 Office Quest (xlsx).

"Dari Trial Balance Mentah sampai Laporan Investor" — tantangan penutup
katalog (file 100/100). Pola batch M-02/M-03/M-04 (palet Forest Cream,
subjudul "Status: DRAFT", 0 rumus terisi; pemain menulis rumusnya sendiri).
Generator sekaligus menulis meta.json (satu sumber kebenaran).

DESAIN ANGKA (semua kelipatan Rp1.000.000) — PT Maju Bersama, tahun 2026:
- Trial Balance mentah (20 akun): TOTAL DEBIT = TOTAL KREDIT = 25.720.000.000.
- Jurnal penyesuaian P-1 s.d. P-6:
  P-1 Akrual gaji 260jt (Beban Gaji / Utang Gaji — gaji Desember belum dibayar).
  P-2 Asuransi dimuka 360jt (Beban Asuransi / Asuransi Dibayar Dimuka —
      premi 480jt dibayar 1 Apr 2026 untuk 12 bulan; terpakai Apr-Des = 9 bln).
  P-3 Depresiasi peralatan 480jt (Beban Depresiasi / Akum. Penyusutan —
      peralatan 4.800jt, masa manfaat 10 tahun, garis lurus).
  P-4 Cadangan piutang 100jt (Beban Cadangan / Cadangan Piutang Tak Tertagih —
      5% x Piutang SETELAH koreksi P-5: 5% x 2.000jt).
  P-5 Koreksi kesalahan tahun lalu 400jt (Laba Ditahan Awal / Piutang Usaha —
      penjualan 2025 tercatat ganda; mengurangi Laba Ditahan Awal, BUKAN
      laba 2026).
  P-6 Kejadian penyesuaian K-1 300jt (Beban Cadangan / Cadangan Piutang —
      pelanggan PT Sinar Abadi pailit Jan 2027; piutang 300jt sudah ada
      per 31 Des 2026, jadi cadangan khusus).
- Kejadian K-2 TIDAK menyesuaikan: kebakaran gudang Feb 2027, kerugian
  ditaksir 500jt — hanya diungkapkan di ringkasan, TIDAK mengubah angka.
- Laba Rugi sesudah penyesuaian: Pendapatan 15.000jt, HPP 8.400jt,
  Laba Kotor 6.600jt, Beban Operasi 4.800jt, Laba Bersih 1.800jt.
  (Laba bersih SEBELUM penyesuaian 3.300jt — penyesuaian benar-benar
  mengubah angka.)
- Neraca sesudah penyesuaian: Aset Lancar 8.060jt, Aset Tetap Bersih
  3.120jt, Total Aset 11.180jt; Utang Lancar 2.760jt, Utang JP 3.000jt,
  Total Utang 5.760jt; Modal Saham 2.500jt, Laba Ditahan Akhir 2.920jt
  (1.520 - 400 + 1.800); Total Pasiva 11.180jt; Selisih 0.
- Rasio (half-up 2 desimal, pola X-14): Rasio Lancar 2.92, Margin 0.12,
  Perputaran Piutang 9.38 (Pendapatan / Piutang Bersih Akhir 1.600jt),
  Perputaran Persediaan 2.80, Leverage 0.52.
- Tren 3 tahun: Laba Bersih 1.200 / 1.500 / 1.800jt dan Arus Kas Operasi
  1.600 / 1.900 / 2.100jt — keduanya NAIK 3 tahun berturut-turut.
- Asersi di bawah gagal keras bila syarat desain dilanggar.
"""
import json
import os
from decimal import Decimal, ROUND_HALF_UP
from fractions import Fraction
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "tantangan-ekstra-sulit-x-25-office-quest.xlsx")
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
left_mid = Alignment(horizontal="left", vertical="center", wrap_text=True)
right_mid = Alignment(horizontal="right", vertical="center")
money_fmt = "#,##0"

# ---------------- Data ----------------
# Trial Balance mentah per 31 Des 2026 (jutaan Rp dikali 1.000.000).
# Format: (akun, debit, kredit, keterangan)
TB = [
    ("Kas", 2400000000, 0, "Kas dan setara kas."),
    ("Investasi Jangka Pendek", 500000000, 0, "Deposito 3 bulan."),
    ("Piutang Usaha", 2400000000, 0, "Piutang dagang (sebelum koreksi P-5)."),
    ("Piutang Karyawan", 200000000, 0, "Pinjaman karyawan jangka pendek."),
    ("Persediaan", 3000000000, 0, "Persediaan barang dagang."),
    ("Asuransi Dibayar Dimuka", 480000000, 0, "Premi 12 bulan, dibayar 1 Apr 2026."),
    ("Perlengkapan Kantor", 240000000, 0, "Perlengkapan belum terpakai."),
    ("Peralatan", 4800000000, 0, "Masa manfaat 10 tahun (lihat P-3)."),
    ("Akumulasi Penyusutan Peralatan", 0, 1200000000, "Akumulasi s.d. 31 Des 2025."),
    ("Utang Usaha", 0, 2000000000, "Utang dagang kepada supplier."),
    ("Utang Pajak", 0, 300000000, "Pajak terutang."),
    ("Utang Dividen", 0, 200000000, "Dividen diumumkan, belum dibayar."),
    ("Utang Bank Jangka Panjang", 0, 3000000000, "Jatuh tempo 2029."),
    ("Modal Saham", 0, 2500000000, "Modal disetor."),
    ("Laba Ditahan Awal", 0, 1520000000, "Saldo 1 Jan 2026 (sebelum koreksi P-5)."),
    ("Pendapatan", 0, 15000000000, "Penjualan tahun 2026."),
    ("HPP", 8400000000, 0, "Harga pokok penjualan."),
    ("Beban Gaji", 1800000000, 0, "Gaji karyawan (sebelum akrual P-1)."),
    ("Beban Sewa", 600000000, 0, "Sewa kantor tahun 2026."),
    ("Beban Umum & Administrasi", 900000000, 0, "Beban umum dan administrasi."),
]

# Jurnal penyesuaian: (kode, penyesuaian, akun debit, akun kredit, jumlah, keterangan)
JURNAL = [
    ("P-1", "Akrual Gaji", "Beban Gaji", "Utang Gaji", 260000000,
     "Gaji Desember 2026 belum dibayar."),
    ("P-2", "Asuransi Dibayar Dimuka", "Beban Asuransi", "Asuransi Dibayar Dimuka", 360000000,
     "Premi 480jt / 12 bln x 9 bln terpakai (Apr-Des)."),
    ("P-3", "Depresiasi Peralatan", "Beban Depresiasi", "Akumulasi Penyusutan Peralatan", 480000000,
     "Peralatan 4.800jt / 10 tahun, garis lurus."),
    ("P-4", "Cadangan Piutang Tak Tertagih", "Beban Cadangan Piutang", "Cadangan Piutang Tak Tertagih", 100000000,
     "5% x Piutang SETELAH koreksi P-5 (5% x 2.000jt)."),
    ("P-5", "Koreksi Kesalahan Tahun Lalu", "Laba Ditahan Awal", "Piutang Usaha", 400000000,
     "Penjualan 2025 tercatat ganda; mengurangi Laba Ditahan Awal, BUKAN laba 2026."),
    ("P-6", "Cadangan Khusus (K-1)", "Beban Cadangan Piutang", "Cadangan Piutang Tak Tertagih", 300000000,
     "PT Sinar Abadi pailit Jan 2027; piutang 300jt sudah ada per 31 Des 2026."),
]

TREN = [
    (2024, 1200000000, 1600000000, "Laba dan arus kas naik."),
    (2025, 1500000000, 1900000000, "Laba dan arus kas naik."),
    (2026, None, 2100000000, "Laba Bersih 2026 dirujuk dari Laba Bersih di sheet Laporan dan Analisis."),
]

# ---------------- Hitungan (Fraction; untuk meta.json) ----------------
total_debit = sum(d for _, d, _, _ in TB)
total_kredit = sum(k for _, _, k, _ in TB)
assert total_debit == total_kredit == 25720000000, f"TB tidak balance: {total_debit} vs {total_kredit}"

jurnal_harapan = []
for kode, nama, ad, ak, jml, _ket in JURNAL:
    jurnal_harapan.append({"kode": kode, "penyesuaian": nama, "akun_debit": ad,
                           "jumlah_debit": jml, "akun_kredit": ak, "jumlah_kredit": jml})

pendapatan = 15000000000
hpp = 8400000000
laba_kotor = pendapatan - hpp
beban_operasi = (1800000000 + 260000000) + 600000000 + 900000000 + 360000000 + 480000000 + (100000000 + 300000000)
laba_bersih = laba_kotor - beban_operasi
laba_bersih_sebelum = pendapatan - hpp - (1800000000 + 600000000 + 900000000)

piutang_bersih = 2400000000 - 400000000 - (100000000 + 300000000)
aset_lancar = 2400000000 + 500000000 + piutang_bersih + 200000000 + 3000000000 + (480000000 - 360000000) + 240000000
aset_tetap_bersih = 4800000000 - (1200000000 + 480000000)
total_aset = aset_lancar + aset_tetap_bersih
utang_lancar = 2000000000 + 260000000 + 300000000 + 200000000
total_utang = utang_lancar + 3000000000
laba_ditahan_akhir = 1520000000 - 400000000 + laba_bersih
modal_ld_akhir = 2500000000 + laba_ditahan_akhir
total_pasiva = total_utang + modal_ld_akhir
selisih = total_aset - total_pasiva


def r2(fr):
    """Bulatkan Fraction ke 2 desimal, half-up (pola X-14)."""
    return float((Decimal(fr.numerator) / Decimal(fr.denominator)).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP))


rasio_harapan = {
    "rasio_lancar": r2(Fraction(aset_lancar, utang_lancar)),
    "margin_laba_bersih": r2(Fraction(laba_bersih, pendapatan)),
    "perputaran_piutang": r2(Fraction(pendapatan, piutang_bersih)),
    "perputaran_persediaan": r2(Fraction(hpp, 3000000000)),
    "leverage": r2(Fraction(total_utang, total_aset)),
}

tren_harapan = [
    {"tahun": 2024, "laba_bersih": 1200000000, "arus_kas_operasi": 1600000000},
    {"tahun": 2025, "laba_bersih": 1500000000, "arus_kas_operasi": 1900000000},
    {"tahun": 2026, "laba_bersih": laba_bersih, "arus_kas_operasi": 2100000000},
]

# ---------------- Asersi desain ----------------
assert laba_bersih == 1800000000, f"laba bersih berubah: {laba_bersih}"
assert laba_bersih != laba_bersih_sebelum, "penyesuaian tidak mengubah laba bersih"
assert selisih == 0, f"neraca tidak balance: selisih {selisih}"
assert rasio_harapan["rasio_lancar"] > 1, "rasio lancar <= 1"
assert 0 < rasio_harapan["margin_laba_bersih"] < 0.30, "margin di luar 0-30%"
assert 1 <= rasio_harapan["perputaran_piutang"] <= 12, "perputaran piutang di luar 1-12"
assert 1 <= rasio_harapan["perputaran_persediaan"] <= 12, "perputaran persediaan di luar 1-12"
assert 0 < rasio_harapan["leverage"] < 1, "leverage di luar 0-1"
assert tren_harapan[0]["laba_bersih"] < tren_harapan[1]["laba_bersih"] < tren_harapan[2]["laba_bersih"], "tren laba tidak naik"
assert tren_harapan[0]["arus_kas_operasi"] < tren_harapan[1]["arus_kas_operasi"] < tren_harapan[2]["arus_kas_operasi"], "tren AKO tidak naik"
assert all(v % 1000000 == 0 for v in (total_debit, total_kredit, laba_bersih, total_aset, total_pasiva)), "ada nilai bukan kelipatan Rp1.000.000"

laporan_harapan = {
    "laba_rugi": {"pendapatan": pendapatan, "hpp": hpp, "laba_kotor": laba_kotor,
                  "beban_operasi": beban_operasi, "laba_bersih": laba_bersih},
    "neraca": {"aset_lancar": aset_lancar, "aset_tetap_bersih": aset_tetap_bersih,
               "total_aset": total_aset, "utang_lancar": utang_lancar,
               "utang_jangka_panjang": 3000000000, "total_utang": total_utang,
               "modal_laba_ditahan_akhir": modal_ld_akhir, "total_pasiva": total_pasiva,
               "selisih": selisih},
}

ringkasan_harapan = {
    "laba_bersih": laba_bersih,
    "total_aset": total_aset,
    "rasio_lancar": rasio_harapan["rasio_lancar"],
    "margin_laba_bersih": rasio_harapan["margin_laba_bersih"],
    "kejadian_k2": "Kebakaran gudang Februari 2027 — diungkapkan, tidak mengubah angka",
}

wb = Workbook()
wb.properties.title = "Tantangan Ekstra Sulit X-25 Office Quest"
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


def isi(ws, row, col, val, font=body_font, fill=None, fmt=None, align=None):
    c = ws.cell(row=row, column=col, value=val); c.font = font; c.border = border
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if fmt:
        c.number_format = fmt
    if align:
        c.alignment = align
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
c = ws["A1"]; c.value = "X-25 — Dari Trial Balance Mentah sampai Laporan Investor"
c.font = title_font; c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
ws.merge_cells("A2:F2")
c = ws["A2"]; c.value = "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT"
c.font = sub_font; c.fill = PatternFill("solid", fgColor=GREEN_DARK); c.alignment = Alignment(vertical="center")
ws.row_dimensions[2].height = 20

info = [
    ("Kode tantangan", "X-25"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Studi Kasus — Laporan Tahunan Terintegrasi"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian) + EKS-16 Lencana Legenda Kantor"),
    ("Syarat lulus", "Skor ≥ 85, termasuk grafik dan ringkasan yang sesuai dengan angka laporannya"),
    ("Perkiraan", "Tantangan puncak katalog — menggabungkan pembukuan, pelaporan, analisis rasio, dan penulisan keputusan dalam satu pekerjaan."),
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
c = ws.cell(row=r, column=1, value="Ini pekerjaan penutup tahun yang sesungguhnya di perusahaan menengah, PT Maju Bersama. Yang tersedia hanya trial balance mentah per 31 Desember 2026, daftar jurnal penyesuaian yang belum dibukukan, dan catatan kejadian setelah tanggal laporan. Investor menunggu laporan lengkapnya: laba rugi dan neraca yang balance, 5 rasio kunci, grafik tren 3 tahun, dan ringkasan eksekutif yang angkanya sama dengan laporan.")
c.font = body_font; c.alignment = wrap; r += 3

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws.cell(row=r, column=1, value="Yang dikerjakan"); c.font = Font(name="Calibri", size=12, bold=True, color=GREEN); r += 1
steps = [
    "1.  Buka sheet “Data Laporan”. Di sana ada Tabel 1 Trial Balance mentah (20 akun, Debit = Kredit Rp25.720.000.000), Tabel 2 Jurnal Penyesuaian P-1 s.d. P-6, Tabel 3 Kejadian Setelah Tanggal Laporan (K-1 dan K-2), dan Tabel 4 Tren 3 Tahun. Bukukan jurnal P-1 s.d. P-6 di Blok 1 sheet “Laporan dan Analisis” — salin jumlahnya dari Tabel 2; tiap jurnal debit HARUS sama dengan kredit. Perhatikan P-5 (koreksi tahun lalu) mengurangi Laba Ditahan Awal, bukan laba 2026; P-4 dihitung dari Piutang SETELAH koreksi P-5 (5% x Rp2.000.000.000).",
    "2.  Susun Laba Rugi setelah penyesuaian di Blok 2: Pendapatan dan HPP dari trial balance (tidak berubah oleh penyesuaian); Laba Kotor = Pendapatan − HPP — contoh: =C16-C17; Beban Operasi = Gaji (termasuk akrual P-1) + Sewa + Umum + Asuransi (P-2) + Depresiasi (P-3) + Cadangan (P-4 + P-6); Laba Bersih = Laba Kotor − Beban Operasi — contoh: =C18-C19.",
    "3.  Susun Neraca setelah penyesuaian di Blok 3: Total Aset = Aset Lancar + Aset Tetap Bersih — contoh: =C24+C25; Modal + Laba Ditahan Akhir = Modal Saham + (Laba Ditahan Awal − Koreksi P-5 + Laba Bersih) — contoh: =C30+(C31-C32+C20); Total Pasiva = Total Utang + Modal dan Laba Ditahan Akhir — contoh: =C29+C33; Pembuktian = Total Aset − Total Pasiva — contoh: =C26-C34 — HARUS 0.",
    "4.  Hitung 5 rasio di Blok 4 dan bulatkan 2 desimal (pakai ROUND, 2 argumen): Rasio Lancar = Aset Lancar / Utang Lancar — contoh: =ROUND(C24/C27,2); Margin Laba Bersih = Laba Bersih / Pendapatan — contoh: =ROUND(C20/C16,2); Perputaran Piutang = Pendapatan / Piutang Akhir — Piutang Akhir = Piutang Usaha setelah P-5 dikurangi Cadangan (P-4 + P-6) = 2.400.000.000 − 400.000.000 − 400.000.000 = 1.600.000.000 — contoh: =ROUND(C16/1600000000,2); Perputaran Persediaan = HPP / Persediaan Akhir (3.000.000.000, tidak berubah oleh penyesuaian) — contoh: =ROUND(C17/3000000000,2); Leverage = Total Utang / Total Aset — contoh: =ROUND(C29/C26,2).",
    "5.  Isi Tabel Tren 3 Tahun di Blok 5: Laba Bersih 2026 dirujuk dari Laba Bersih laporan — contoh: =C20; Arus Kas Operasi sudah terisi. Lalu BUAT GRAFIK tren Laba Bersih dan Arus Kas Operasi 3 tahun dari tabel ini (Insert → Chart, pilih data tabel) — grafik adalah bagian yang dinilai: grafik harus menunjukkan pola yang sama dengan tabel (keduanya naik 3 tahun berturut-turut).",
    "6.  Tulis Ringkasan Eksekutif di sel kuning Blok 6 (3–5 kalimat) — sebutkan Laba Bersih, Total Aset, Rasio Lancar, dan Margin Laba Bersih dengan angka yang SAMA dengan laporan Anda; angka yang berbeda dengan laporan menggagalkan ringkasan. Ungkapkan juga kejadian K-2 (kebakaran gudang Februari 2027) — diungkapkan saja, tidak mengubah angka.",
    "7.  Simpan file ini, lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 85 = lulus, hadiah 15.000 koin + EKS-16 Lencana Legenda Kantor diberikan sekali.",
]
for s in steps:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(row=r, column=1, value=s); c.font = body_font; c.alignment = wrap
    ws.row_dimensions[r].height = 44; r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r+1, end_column=6)
c = ws.cell(row=r, column=1, value="Catatan penilaian: yang diperiksa adalah semua sel kuning — 6 jurnal (debit dan kredit), 5 baris Laba Rugi, 9 baris Neraca, 5 rasio, Laba Bersih 2026 di tabel tren, dan ringkasan eksekutif. Pembuktian neraca harus 0; grafik dinilai dari kesesuaiannya dengan tabel tren; ringkasan dinilai dari kesesuaian angkanya dengan laporan.")
c.font = small_font; c.alignment = wrap

# ---------- Sheet 2: Data Laporan ----------
ds = wb.create_sheet("Data Laporan")
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.page_setup.orientation = "portrait"; ds.page_setup.paperSize = ds.PAPERSIZE_A4
ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.print_title_rows = "1:2"
for col, w in zip("ABCDEF", [16, 34, 22, 22, 18, 46]):
    ds.column_dimensions[col].width = w

judul_sheet(ds, "Data Laporan — Trial Balance, Jurnal Penyesuaian, dan Tren",
            "X-25  •  Dari Trial Balance Mentah sampai Laporan Investor  •  Pemberi: Pak Bima", 6)
ds.merge_cells("A3:F3")
c = ds["A3"]; c.value = "Semua angka di bawah ini sudah terisi — ini data yang disediakan. Jangan mengubahnya; pakai untuk mengisi sheet “Laporan dan Analisis”."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
ds.row_dimensions[3].height = 28

# Tabel 1 — Trial Balance
section(ds, 5, "Tabel 1 — Trial Balance Mentah per 31 Desember 2026 (PT Maju Bersama)", 6)
ds.merge_cells("A6:B6")
c = ds.cell(row=6, column=1, value="Akun"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
c = ds.cell(row=6, column=2); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
for col, h in ((3, "Debit (Rp)"), (4, "Kredit (Rp)")):
    c = ds.cell(row=6, column=col, value=h); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
ds.merge_cells("E6:F6")
c = ds.cell(row=6, column=5, value="Keterangan"); c.font = head_font
c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
c = ds.cell(row=6, column=6); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
ds.row_dimensions[6].height = 30
for i, (akun, d, k, ket) in enumerate(TB):
    r = 7 + i
    fill = CREAM if i % 2 == 0 else WHITE
    ds.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    a = ds.cell(row=r, column=1, value=akun); a.font = body_font; a.fill = PatternFill("solid", fgColor=fill); a.border = border; a.alignment = left_mid
    b = ds.cell(row=r, column=2); b.fill = PatternFill("solid", fgColor=fill); b.border = border
    isi(ds, r, 3, d, fill=fill, fmt=money_fmt, align=right_mid)
    isi(ds, r, 4, k, fill=fill, fmt=money_fmt, align=right_mid)
    ds.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    e = ds.cell(row=r, column=5, value=ket); e.font = body_font; e.fill = PatternFill("solid", fgColor=fill); e.border = border; e.alignment = left_mid
    f = ds.cell(row=r, column=6); f.fill = PatternFill("solid", fgColor=fill); f.border = border
    ds.row_dimensions[r].height = 18
r = 27
ds.merge_cells("A27:B27")
a = ds.cell(row=27, column=1, value="TOTAL"); a.font = label_font; a.fill = PatternFill("solid", fgColor=CREAM2); a.border = border; a.alignment = left_mid
b = ds.cell(row=27, column=2); b.fill = PatternFill("solid", fgColor=CREAM2); b.border = border
isi(ds, 27, 3, total_debit, font=label_font, fill=CREAM2, fmt=money_fmt, align=right_mid)
isi(ds, 27, 4, total_kredit, font=label_font, fill=CREAM2, fmt=money_fmt, align=right_mid)
ds.merge_cells("E27:F27")
e = ds.cell(row=27, column=5, value="Debit = Kredit — balance."); e.font = label_font; e.fill = PatternFill("solid", fgColor=CREAM2); e.border = border; e.alignment = left_mid
f = ds.cell(row=27, column=6); f.fill = PatternFill("solid", fgColor=CREAM2); f.border = border
ds.row_dimensions[27].height = 18

# Tabel 2 — Jurnal Penyesuaian
section(ds, 29, "Tabel 2 — Daftar Jurnal Penyesuaian (belum dibukukan)", 6)
header_row(ds, 30, ["Kode", "Penyesuaian", "Akun Debit", "Akun Kredit", "Jumlah (Rp)", "Keterangan"])
for i, (kode, nama, ad, ak, jml, ket) in enumerate(JURNAL):
    r = 31 + i
    fill = CREAM if i % 2 == 0 else WHITE
    isi(ds, r, 1, kode, fill=fill, align=center)
    isi(ds, r, 2, nama, fill=fill, align=left_mid)
    isi(ds, r, 3, ad, fill=fill, align=left_mid)
    isi(ds, r, 4, ak, fill=fill, align=left_mid)
    isi(ds, r, 5, jml, fill=fill, fmt=money_fmt, align=right_mid)
    isi(ds, r, 6, ket, fill=fill, align=left_mid)
    ds.row_dimensions[r].height = 28

# Tabel 3 — Kejadian Setelah Tanggal Laporan
section(ds, 38, "Tabel 3 — Kejadian Setelah Tanggal Laporan (31 Desember 2026)", 6)
header_row(ds, 39, ["Kode", "Kejadian", "Kejadian", "Menyesuaikan?", "Dampak", "Dampak"])
ds.merge_cells("B39:C39")
c = ds.cell(row=39, column=3); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
ds.merge_cells("E39:F39")
c = ds.cell(row=39, column=6); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
kejadian = [
    ("K-1", "Pelanggan PT Sinar Abadi pailit Januari 2027; piutangnya Rp300.000.000 sudah ada per 31 Des 2026.",
     "YA", "Tambah cadangan (jurnal P-6); angka laporan berubah."),
    ("K-2", "Kebakaran gudang Februari 2027; kerugian ditaksir Rp500.000.000.",
     "TIDAK", "Hanya diungkapkan di ringkasan; angka laporan TIDAK berubah."),
]
for i, (kode, kej, ya, dampak) in enumerate(kejadian):
    r = 40 + i
    fill = CREAM if i % 2 == 0 else WHITE
    isi(ds, r, 1, kode, fill=fill, align=center)
    ds.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    b = ds.cell(row=r, column=2, value=kej); b.font = body_font; b.fill = PatternFill("solid", fgColor=fill); b.border = border; b.alignment = wrap
    cc = ds.cell(row=r, column=3); cc.fill = PatternFill("solid", fgColor=fill); cc.border = border
    isi(ds, r, 4, ya, fill=fill, align=center)
    ds.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    e = ds.cell(row=r, column=5, value=dampak); e.font = body_font; e.fill = PatternFill("solid", fgColor=fill); e.border = border; e.alignment = wrap
    f = ds.cell(row=r, column=6); f.fill = PatternFill("solid", fgColor=fill); f.border = border
    ds.row_dimensions[r].height = 30

# Tabel 4 — Tren 3 Tahun
section(ds, 43, "Tabel 4 — Tren 3 Tahun (untuk grafik)", 6)
header_row(ds, 44, ["Tahun", "Laba Bersih (Rp)", "Arus Kas Operasi (Rp)", "Keterangan", "Keterangan", "Keterangan"])
ds.merge_cells("D44:F44")
c = ds.cell(row=44, column=5); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
c = ds.cell(row=44, column=6); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
for i, (tahun, lb, ako, ket) in enumerate(TREN):
    r = 45 + i
    fill = CREAM if i % 2 == 0 else WHITE
    isi(ds, r, 1, tahun, fill=fill, align=center)
    if lb is None:
        isi(ds, r, 2, "Diisi dari laporan", fill=fill, align=center)
    else:
        isi(ds, r, 2, lb, fill=fill, fmt=money_fmt, align=right_mid)
    isi(ds, r, 3, ako, fill=fill, fmt=money_fmt, align=right_mid)
    ds.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
    d = ds.cell(row=r, column=4, value=ket); d.font = body_font; d.fill = PatternFill("solid", fgColor=fill); d.border = border; d.alignment = left_mid
    e = ds.cell(row=r, column=5); e.fill = PatternFill("solid", fgColor=fill); e.border = border
    f = ds.cell(row=r, column=6); f.fill = PatternFill("solid", fgColor=fill); f.border = border
    ds.row_dimensions[r].height = 18
ds.freeze_panes = "A4"

# ---------- Sheet 3: Laporan dan Analisis ----------
la = wb.create_sheet("Laporan dan Analisis")
la.sheet_properties.pageSetUpPr.fitToPage = True
la.page_setup.orientation = "portrait"; la.page_setup.paperSize = la.PAPERSIZE_A4
la.page_setup.fitToWidth = 1; la.page_setup.fitToHeight = 1
la.print_title_rows = "1:2"
for col, w in zip("ABCDEF", [30, 30, 20, 30, 20, 46]):
    la.column_dimensions[col].width = w

judul_sheet(la, "Laporan dan Analisis — PT Maju Bersama 2026",
            "X-25  •  Dari Trial Balance Mentah sampai Laporan Investor  •  Pemberi: Pak Bima", 6)
la.merge_cells("A3:F3")
c = la["A3"]; c.value = "Isi sel kuning dengan rumus (lihat contoh di sheet Instruksi). Pembuktian neraca harus 0; grafik dibuat dari Tabel Tren 3 Tahun."
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
la.row_dimensions[3].height = 28


def blok_header(row, uraian, jumlah, keterangan):
    la.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    a = la.cell(row=row, column=1, value=uraian); a.font = head_font
    a.fill = PatternFill("solid", fgColor=GREEN); a.alignment = center; a.border = border
    b = la.cell(row=row, column=2); b.fill = PatternFill("solid", fgColor=GREEN); b.border = border
    c = la.cell(row=row, column=3, value=jumlah); c.font = head_font
    c.fill = PatternFill("solid", fgColor=GREEN); c.alignment = center; c.border = border
    la.merge_cells(start_row=row, start_column=4, end_row=row, end_column=6)
    d = la.cell(row=row, column=4, value=keterangan); d.font = head_font
    d.fill = PatternFill("solid", fgColor=GREEN); d.alignment = center; d.border = border
    for col in (5, 6):
        e = la.cell(row=row, column=col); e.fill = PatternFill("solid", fgColor=GREEN); e.border = border
    la.row_dimensions[row].height = 22


def blok_baris(row, uraian, jumlah_val, keterangan, jawab=False, fmt=money_fmt):
    la.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    a = la.cell(row=row, column=1, value=uraian); a.font = label_font if jawab else body_font
    a.border = border; a.alignment = left_mid
    b = la.cell(row=row, column=2); b.border = border
    if jawab:
        kuning(la, row, 3, fmt=fmt)
    else:
        isi(la, row, 3, jumlah_val, fmt=fmt, align=right_mid)
    la.merge_cells(start_row=row, start_column=4, end_row=row, end_column=6)
    d = la.cell(row=row, column=4, value=keterangan); d.font = body_font; d.border = border; d.alignment = left_mid
    for col in (5, 6):
        e = la.cell(row=row, column=col); e.border = border
    la.row_dimensions[row].height = 18


# Blok 1 — Jurnal Penyesuaian
section(la, 5, "Blok 1 — Jurnal Penyesuaian", 6)
header_row(la, 6, ["Penyesuaian", "Akun Debit", "Jumlah Debit (Rp)", "Akun Kredit", "Jumlah Kredit (Rp)", "Keterangan"])
catatan_jurnal = [
    "Gaji Desember belum dibayar.",
    "9 bulan terpakai (Apr-Des).",
    "4.800jt / 10 tahun.",
    "5% x 2.000jt (setelah P-5).",
    "Mengurangi Laba Ditahan Awal.",
    "Cadangan khusus (K-1).",
]
for i, (kode, nama, ad, ak, jml, _ket) in enumerate(JURNAL):
    r = 7 + i
    fill = CREAM if i % 2 == 0 else WHITE
    a = la.cell(row=r, column=1, value=f"{kode} — {nama}"); a.font = body_font; a.fill = PatternFill("solid", fgColor=fill); a.border = border; a.alignment = left_mid
    b = la.cell(row=r, column=2, value=ad); b.font = body_font; b.fill = PatternFill("solid", fgColor=fill); b.border = border; b.alignment = left_mid
    kuning(la, r, 3, fmt=money_fmt)
    d = la.cell(row=r, column=4, value=ak); d.font = body_font; d.fill = PatternFill("solid", fgColor=fill); d.border = border; d.alignment = left_mid
    kuning(la, r, 5, fmt=money_fmt)
    f = la.cell(row=r, column=6, value=catatan_jurnal[i]); f.font = body_font; f.fill = PatternFill("solid", fgColor=fill); f.border = border; f.alignment = left_mid
    la.row_dimensions[r].height = 18

# Blok 2 — Laba Rugi
section(la, 14, "Blok 2 — Laporan Laba Rugi (Setelah Penyesuaian)", 6)
blok_header(15, "Uraian", "Jumlah (Rp)", "Keterangan")
blok_baris(16, "Pendapatan", None, "Dari trial balance (tidak berubah).", jawab=True)
blok_baris(17, "HPP", None, "Dari trial balance (tidak berubah).", jawab=True)
blok_baris(18, "Laba Kotor", None, "Pendapatan − HPP.", jawab=True)
blok_baris(19, "Beban Operasi", None, "Gaji + Sewa + Umum + Asuransi + Depresiasi + Cadangan.", jawab=True)
blok_baris(20, "Laba Bersih", None, "Laba Kotor − Beban Operasi.", jawab=True)

# Blok 3 — Neraca
section(la, 22, "Blok 3 — Neraca (Setelah Penyesuaian)", 6)
blok_header(23, "Uraian", "Jumlah (Rp)", "Keterangan")
blok_baris(24, "Aset Lancar", None, "Kas + Investasi JP + Piutang bersih + Persediaan + Asuransi dimuka + Perlengkapan.", jawab=True)
blok_baris(25, "Aset Tetap Bersih", None, "Peralatan − Akumulasi Penyusutan.", jawab=True)
blok_baris(26, "Total Aset", None, "Aset Lancar + Aset Tetap Bersih.", jawab=True)
blok_baris(27, "Utang Lancar", None, "Utang Usaha + Utang Gaji + Utang Pajak + Utang Dividen.", jawab=True)
blok_baris(28, "Utang Jangka Panjang", None, "Utang Bank.", jawab=True)
blok_baris(29, "Total Utang", None, "Utang Lancar + Utang Jangka Panjang.", jawab=True)
blok_baris(30, "Modal Saham", 2500000000, "Dari trial balance (tidak berubah).")
blok_baris(31, "Laba Ditahan Awal", 1520000000, "Dari trial balance (sebelum koreksi P-5).")
blok_baris(32, "Koreksi P-5 (pengurang)", 400000000, "Penjualan 2025 tercatat ganda.")
blok_baris(33, "Modal + Laba Ditahan Akhir", None, "Modal Saham + (Laba Ditahan Awal − Koreksi P-5 + Laba Bersih).", jawab=True)
blok_baris(34, "Total Pasiva", None, "Total Utang + Modal dan Laba Ditahan Akhir.", jawab=True)
blok_baris(35, "Pembuktian — Selisih", None, "Total Aset − Total Pasiva. HARUS 0.", jawab=True)

# Blok 4 — Rasio
section(la, 37, "Blok 4 — Rasio Kunci (dibulatkan 2 desimal)", 6)
blok_header(38, "Rasio", "Nilai", "Keterangan")
blok_baris(39, "Rasio Lancar (x)", None, "Aset Lancar / Utang Lancar.", jawab=True, fmt="0.00")
blok_baris(40, "Margin Laba Bersih", None, "Laba Bersih / Pendapatan.", jawab=True, fmt="0.00")
blok_baris(41, "Perputaran Piutang (x)", None, "Pendapatan / Piutang Akhir (bersih).", jawab=True, fmt="0.00")
blok_baris(42, "Perputaran Persediaan (x)", None, "HPP / Persediaan Akhir.", jawab=True, fmt="0.00")
blok_baris(43, "Leverage (x)", None, "Total Utang / Total Aset.", jawab=True, fmt="0.00")

# Blok 5 — Tren 3 Tahun
section(la, 45, "Blok 5 — Tren 3 Tahun (untuk grafik)", 6)
header_row(la, 46, ["Tahun", "Laba Bersih (Rp)", "Arus Kas Operasi (Rp)", "Keterangan", "Keterangan", "Keterangan"])
la.merge_cells("D46:F46")
c = la.cell(row=46, column=5); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
c = la.cell(row=46, column=6); c.fill = PatternFill("solid", fgColor=GREEN); c.border = border
for i, (tahun, lb, ako, ket) in enumerate(TREN):
    r = 47 + i
    fill = CREAM if i % 2 == 0 else WHITE
    isi(la, r, 1, tahun, fill=fill, align=center)
    if lb is None:
        kuning(la, r, 2, fmt=money_fmt)
    else:
        isi(la, r, 2, lb, fill=fill, fmt=money_fmt, align=right_mid)
    isi(la, r, 3, ako, fill=fill, fmt=money_fmt, align=right_mid)
    la.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
    d = la.cell(row=r, column=4, value=ket); d.font = body_font; d.fill = PatternFill("solid", fgColor=fill); d.border = border; d.alignment = left_mid
    for col in (5, 6):
        e = la.cell(row=r, column=col); e.fill = PatternFill("solid", fgColor=fill); e.border = border
    la.row_dimensions[r].height = 18

# Blok 6 — Ringkasan Eksekutif
section(la, 51, "Blok 6 — Ringkasan Eksekutif", 6)
la.merge_cells("A52:F52")
c = la.cell(row=52, column=1, value="Tulis ringkasan eksekutif 3–5 kalimat di sel kuning di bawah ini. Angka yang disebut HARUS sama dengan laporan Anda.")
c.font = Font(name="Calibri", size=10, italic=True, color=GREY); c.alignment = Alignment(vertical="center", wrap_text=True)
la.row_dimensions[52].height = 28
la.merge_cells("A53:F53")
c = la.cell(row=53, column=1, value=None)
c.fill = PatternFill("solid", fgColor=YELLOW); c.border = border
for col in range(2, 7):
    cc = la.cell(row=53, column=col); cc.fill = PatternFill("solid", fgColor=YELLOW); cc.border = border
la.row_dimensions[53].height = 64
la.merge_cells("A54:F54")
c = la.cell(row=54, column=1, value="Angka yang HARUS disebut (samakan dengan laporan Anda):")
c.font = label_font; c.alignment = Alignment(vertical="center")
la.row_dimensions[54].height = 18
panduan = [
    "•  Laba Bersih 2026",
    "•  Total Aset",
    "•  Rasio Lancar",
    "•  Margin Laba Bersih",
    "•  Kejadian K-2 (kebakaran gudang Februari 2027) — diungkapkan, tidak mengubah angka",
]
for i, teks in enumerate(panduan):
    r = 55 + i
    la.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = la.cell(row=r, column=1, value=teks); c.font = body_font; c.alignment = Alignment(vertical="center", wrap_text=True)
    la.row_dimensions[r].height = 18

la.freeze_panes = "A4"
wb.save(OUT)
print(f"Saved: {OUT}")
print(f"TB {total_debit:,} = {total_kredit:,}; Laba Bersih {laba_bersih:,}; Total Aset {total_aset:,}; Selisih {selisih}")

# ---------------- meta.json ----------------
meta = {
    "format": "xlsx",
    "hadiah_item_eksklusif": "EKS-16 Lencana Legenda Kantor",
    "hadiah_koin": 15000,
    "jurnal_harapan": jurnal_harapan,
    "kode_tantangan": "X-25",
    "laba_bersih_sebelum_penyesuaian": laba_bersih_sebelum,
    "laporan_harapan": laporan_harapan,
    "memerlukan_grafik": True,
    "rasio_harapan": rasio_harapan,
    "ringkasan_harapan": ringkasan_harapan,
    "sheets": ["Instruksi", "Data Laporan", "Laporan dan Analisis"],
    "skor_minimum": 85,
    "slug": "tantangan-ekstra-sulit-x-25-office-quest",
    "source": "Draft Katalog Tantangan Office Quest (revisi 100 tantangan, 26 November 2026), entri X-25",
    "tingkat": "Ekstra Sulit",
    "title": "Tantangan Ekstra Sulit X-25 Office Quest",
    "tren_harapan": tren_harapan,
    "trial_balance_harapan": {"total_debit": total_debit, "total_kredit": total_kredit},
    "type": "spreadsheet",
}
with open(META, "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2, sort_keys=True)
print(f"Saved: {META}")
