#!/usr/bin/env python3
"""Generator: Contoh Tantangan Sulit U-01 Office Quest — Audit Keuangan Satu Kuartal.
Sumber isi: Draft Katalog Tantangan Office Quest, entri U-01 (Pak Bima, Audit,
10 kesalahan ditanam, syarat lulus >= 90, hadiah 10.000 koin)."""
import random
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = "/home/hatch/workspace/goals/office-quest/files/contoh-tantangan-sulit-u-01-office-quest/contoh-tantangan-sulit-u-01-office-quest.xlsx"

HIJAU = "2E5339"; SAGE = "7A8B6F"; KREM = "FFF9EC"; EMAS = "C9A227"
KUNING_ISI = "FFF3B0"; ABU = "EDEBE4"; PUTIH = "FFFFFF"
thin = Side(style="thin", color="B9B29A")
BORD = Border(left=thin, right=thin, top=thin, bottom=thin)
RP = '#,##0'

def judul(ws, teks, sub, lebar=8):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=lebar)
    c = ws.cell(row=1, column=1, value=teks)
    c.font = Font(name="Calibri", size=16, bold=True, color=HIJAU)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=lebar)
    c = ws.cell(row=2, column=1, value=sub)
    c.font = Font(name="Calibri", size=11, italic=True, color=SAGE)

def header_row(ws, row, headers, widths=None):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = Font(name="Calibri", size=11, bold=True, color=PUTIH)
        c.fill = PatternFill("solid", fgColor=HIJAU)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORD
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

# ---------------- data transaksi ----------------
random.seed(2026)
CATS = ["Penjualan", "Pembelian Bahan", "Gaji", "Sewa", "Listrik & Internet",
        "Alat Tulis & Kantor", "Transportasi", "Konsumsi", "Perawatan", "Pemasaran"]
TEMPLATE = {
    "Penjualan": [("Penjualan produk ke Toko Berkah", 1500000, 12000000),
                  ("Penjualan produk ke CV Sinar Abadi", 2000000, 15000000),
                  ("Penjualan tunai harian", 750000, 5000000)],
    "Pembelian Bahan": [("Beli bahan baku produksi", 1000000, 8000000),
                        ("Beli bahan kemasan", 500000, 3000000)],
    "Gaji": [("Gaji karyawan mingguan", 3000000, 6000000),
             ("Upah pekerja harian", 600000, 1500000)],
    "Sewa": [("Sewa gudang bulanan", 2500000, 2500000),
             ("Sewa kendaraan operasional", 1200000, 1800000)],
    "Listrik & Internet": [("Bayar tagihan listrik kantor", 900000, 2200000),
                           ("Bayar internet dan telepon", 550000, 850000)],
    "Alat Tulis & Kantor": [("Beli kertas dan tinta printer", 250000, 750000),
                            ("Beli perlengkapan kantor", 150000, 600000)],
    "Transportasi": [("Isi bensin mobil operasional", 200000, 400000),
                     ("Ongkos kirim dokumen ke klien", 50000, 200000)],
    "Konsumsi": [("Beli kopi, teh, dan gula pantry", 150000, 450000),
                 ("Konsumsi rapat mingguan", 300000, 900000)],
    "Perawatan": [("Servis AC kantor", 400000, 1200000),
                  ("Perbaikan printer kantor", 350000, 950000)],
    "Pemasaran": [("Cetak brosur promosi", 600000, 1800000),
                  ("Iklan media sosial bulanan", 800000, 2500000)],
}
rows = []
hari = date(2026, 1, 5)
while len(rows) < 150:
    if hari > date(2026, 3, 31):
        hari = date(2026, 1, 5)
    if hari.weekday() < 6:
        cat = random.choice(CATS)
        ket, lo, hi = random.choice(TEMPLATE[cat])
        amt = random.randrange(lo, hi + 1, 5000)
        rows.append([hari, ket, cat, amt])
    hari += timedelta(days=random.choice([0, 1, 1, 2]))
rows = rows[:150]
rows.sort(key=lambda r: r[0])

# --- tanam 10 kesalahan (indeks 0-based sesudah urut tanggal) ---
# 1-2: nomor bukti ganda (diisi saat penomoran bukti di bawah)
# 3: transaksi ganda persis
src = rows[32]; rows[109] = [src[0], src[1], src[2], src[3]]
# 4-6: kategori tertukar
rows[27] = [rows[27][0], "Beli kertas A4, tinta printer, dan map arsip", "Transportasi", 485000]
rows[72] = [rows[72][0], "Isi bensin mobil operasional untuk antar dokumen", "Konsumsi", 300000]
rows[120] = [rows[120][0], "Bayar tagihan listrik kantor bulan Februari", "Alat Tulis & Kantor", 1850000]
# 7: salah ketik kelebihan satu nol (seharusnya 450.000)
rows[54] = [rows[54][0], "Beli kopi, gula, dan teh untuk pantry", "Konsumsi", 4500000]
# 8: tanggal di luar kuartal (seharusnya tercatat di kuartal berikutnya)
rows[98] = [date(2026, 4, 15), rows[98][1], rows[98][2], rows[98][3]]
# 9-10: total rekap staf salah (di sheet Rekap, bukan di baris data)

bukti = []
for i in range(150):
    bukti.append(f"BKT-2026-{i+1:03d}")
bukti[20] = bukti[5]    # kesalahan 1: nomor bukti ganda
bukti[86] = bukti[39]   # kesalahan 2: nomor bukti ganda

wb = openpyxl.Workbook()
wb.properties.title = "Contoh Tantangan Sulit U-01 — Audit Keuangan Satu Kuartal (Office Quest)"
wb.properties.creator = "Office Quest"

# ---------------- Sheet Petunjuk ----------------
ws = wb.active
ws.title = "Petunjuk"
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.column_dimensions["A"].width = 22
ws.column_dimensions["B"].width = 95
judul(ws, "U-01 — Audit Keuangan Satu Kuartal",
      "Tantangan Sulit • Pemberi: Pak Bima • Hadiah: 10.000 koin (tanpa XP) • Syarat lulus: skor ≥ 90", 2)
isi = [
    ("Cerita", "Sebelum laporan kuartal dikirim ke Direktur, Pak Bima minta audit diam-diam: di dalam data ini tersembunyi 10 kesalahan — total yang salah, transaksi ganda, dan kategori yang tertukar. Temukan semuanya."),
    ("Data", "Sheet “Data Transaksi” berisi 150 transaksi Kuartal I 2026 (Januari–Maret) sebagaimana dicatat staf. Anggap semua yang tertulis di sana belum tentu benar."),
    ("Langkah 1", "Sisir sheet “Data Transaksi”. Pada setiap baris yang mencurigakan, isi kolom G dengan tanda X dan tulis dugaanmu di kolom H (Catatan Audit). Kolom G dan H berwarna kuning — hanya itu yang boleh diubah di sheet ini."),
    ("Langkah 2", "Isi sheet “Jawaban”: daftarkan tepat 10 kesalahan yang kamu temukan — nomor baris/bukti, jenis kesalahannya, yang tertulis, yang seharusnya, dan nilai koreksinya bila ada."),
    ("Langkah 3", "Isi sheet “Rekap Kuartal”: hitung total tiap kategori dari data sebagaimana tertulis (misalnya dengan SUMIF) di kolom kuning, lalu bandingkan dengan total menurut catatan staf. Selisih dihitung otomatis. Reklasifikasi kategori dicatat di sheet “Jawaban”, bukan di rekap ini."),
    ("Penilaian", "Skor ≥ 90 untuk lulus — audit kuartal tidak menerima kesalahan besar. Hadiah 10.000 koin diberikan sekali, saat pertama kali lulus."),
    ("Legenda", "Sel kuning = sel yang kamu isi. Sel putih/abu = jangan diubah. Satu baris CONTOH terisi di sheet “Jawaban” dan “Rekap Kuartal” untuk menunjukkan cara mengisi — contoh itu bukan jawaban."),
    ("Catatan", "Sheet “Kunci Pemeriksa” berisi daftar 10 kesalahan yang ditanam. Di file untuk pemain sheet itu dihapus; di contoh ini sengaja disertakan supaya isi tantangan bisa dicek."),
]
r = 4
for label, teks in isi:
    a = ws.cell(row=r, column=1, value=label)
    a.font = Font(name="Calibri", size=11, bold=True, color=HIJAU)
    a.alignment = Alignment(vertical="top")
    b = ws.cell(row=r, column=2, value=teks)
    b.font = Font(name="Calibri", size=11)
    b.alignment = Alignment(vertical="top", wrap_text=True)
    ws.row_dimensions[r].height = 42
    r += 1

# ---------------- Sheet Data Transaksi ----------------
wd = wb.create_sheet("Data Transaksi")
judul(wd, "Data Transaksi — Kuartal I 2026 (sebagaimana dicatat staf)",
      "150 transaksi • Isi hanya kolom G (Tandai X) dan H (Catatan Audit)", 8)
header_row(wd, 4, ["No", "Tanggal", "No. Bukti", "Keterangan", "Kategori",
                   "Jumlah (Rp)", "Tandai (X)", "Catatan Audit"],
           [6, 13, 15, 52, 20, 17, 11, 40])
fill_kuning = PatternFill("solid", fgColor=KUNING_ISI)
for i, (tgl, ket, cat, amt) in enumerate(rows):
    rr = 5 + i
    vals = [i + 1, tgl, bukti[i], ket, cat, amt]
    for cc, v in enumerate(vals, 1):
        c = wd.cell(row=rr, column=cc, value=v)
        c.font = Font(name="Calibri", size=11)
        c.border = BORD
        if cc == 2:
            c.number_format = "DD/MM/YYYY"
        if cc == 6:
            c.number_format = RP
            c.alignment = Alignment(horizontal="right")
        if cc in (1, 3):
            c.alignment = Alignment(horizontal="center")
    for cc in (7, 8):
        c = wd.cell(row=rr, column=cc)
        c.fill = fill_kuning
        c.border = BORD
        c.font = Font(name="Calibri", size=11)
tr = 5 + len(rows)
wd.cell(row=tr, column=4, value="TOTAL SEMUA TRANSAKSI (sebagaimana tertulis)").font = Font(name="Calibri", size=11, bold=True, color=HIJAU)
c = wd.cell(row=tr, column=6, value=f"=SUM(F5:F{tr-1})")
c.font = Font(name="Calibri", size=11, bold=True)
c.number_format = RP
c.border = BORD
wd.freeze_panes = "A5"
wd.auto_filter.ref = f"A4:H{tr-1}"
wd.sheet_properties.pageSetUpPr.fitToPage = True
wd.page_setup.orientation = "landscape"
wd.page_setup.fitToWidth = 1

# total per kategori menurut data tertulis (untuk rekap staf + kunci)
from collections import defaultdict
tot = defaultdict(int)
for _, _, cat, amt in rows:
    tot[cat] += amt

# ---------------- Sheet Rekap Kuartal ----------------
wr = wb.create_sheet("Rekap Kuartal")
judul(wr, "Rekap Kuartal I 2026 — Per Kategori",
      "Isi kolom C dengan total dari Data Transaksi sebagaimana tertulis (mis. SUMIF) • Kolom D dihitung otomatis", 5)
# contoh: kategori Sewa diisi benar sebagai contoh cara mengisi
staf = dict(tot)
staf["Penjualan"] = tot["Penjualan"] + 5000000   # kesalahan 9: total staf kelebihan 5.000.000
staf["Konsumsi"] = tot["Konsumsi"] - 750000      # kesalahan 10: total staf kurang 750.000
header_row(wr, 4, ["Kategori", "Total menurut catatan staf (Rp)",
                   "Total hasil audit — isi sendiri (Rp)", "Selisih (Rp)", "Keterangan"],
           [22, 30, 32, 18, 46])
for i, cat in enumerate(CATS):
    rr = 5 + i
    a = wr.cell(row=rr, column=1, value=cat); a.font = Font(name="Calibri", size=11); a.border = BORD
    b = wr.cell(row=rr, column=2, value=staf[cat]); b.number_format = RP; b.border = BORD
    b.font = Font(name="Calibri", size=11)
    c = wr.cell(row=rr, column=3); c.fill = fill_kuning; c.number_format = RP; c.border = BORD
    c.font = Font(name="Calibri", size=11)
    if cat == "Sewa":
        c.value = f"=SUMIF('Data Transaksi'!$E$5:$E$154,$A{rr},'Data Transaksi'!$F$5:$F$154)"
    d = wr.cell(row=rr, column=4, value=f"=IF(C{rr}=\"\",\"\",C{rr}-B{rr})")
    d.number_format = RP; d.border = BORD; d.font = Font(name="Calibri", size=11)
    e = wr.cell(row=rr, column=5, value="CONTOH terisi — samakan cara mengisi untuk kategori lain." if cat == "Sewa" else "")
    e.font = Font(name="Calibri", size=11, italic=True, color=SAGE); e.border = BORD
tr = 5 + len(CATS)
wr.cell(row=tr, column=1, value="TOTAL").font = Font(name="Calibri", size=11, bold=True, color=HIJAU)
for col in (2, 3):
    c = wr.cell(row=tr, column=col, value=f"=SUM({get_column_letter(col)}5:{get_column_letter(col)}{tr-1})")
    c.number_format = RP; c.font = Font(name="Calibri", size=11, bold=True); c.border = BORD
c = wr.cell(row=tr, column=4, value=f"=SUM(D5:D{tr-1})")
c.number_format = RP; c.font = Font(name="Calibri", size=11, bold=True); c.border = BORD
wr.cell(row=tr + 2, column=1, value="Selisih bukan 0 berarti total catatan staf tidak sama dengan data — catat sebagai kesalahan di sheet “Jawaban”.").font = Font(name="Calibri", size=11, italic=True, color=SAGE)
wr.freeze_panes = "A5"

# ---------------- Sheet Jawaban ----------------
wj = wb.create_sheet("Jawaban")
judul(wj, "Daftar Kesalahan yang Ditemukan",
      "Tulis tepat 10 kesalahan • Baris CONTOH di bawah hanya menunjukkan cara mengisi, bukan jawaban", 6)
wj.merge_cells("A4:F4")
c = wj.cell(row=4, column=1, value="CONTOH (bukan jawaban): No 999 • BKT-0000 • Kategori tertukar • Tertulis: Transportasi • Seharusnya: Alat Tulis & Kantor • Koreksi: pindahkan Rp485.000 antar-kategori")
c.font = Font(name="Calibri", size=11, italic=True, color=SAGE)
c.fill = PatternFill("solid", fgColor=ABU)
header_row(wj, 5, ["No", "No. Baris / No. Bukti", "Jenis Kesalahan",
                   "Yang Tertulis", "Yang Seharusnya", "Nilai Koreksi (Rp)"],
           [6, 24, 24, 38, 38, 18])
for i in range(10):
    rr = 6 + i
    a = wj.cell(row=rr, column=1, value=i + 1)
    a.alignment = Alignment(horizontal="center"); a.border = BORD
    a.font = Font(name="Calibri", size=11)
    for cc in range(2, 7):
        c = wj.cell(row=rr, column=cc)
        c.fill = fill_kuning; c.border = BORD; c.font = Font(name="Calibri", size=11)
        if cc == 6:
            c.number_format = RP
wj.freeze_panes = "A6"

# ---------------- Sheet Kunci Pemeriksa ----------------
wk = wb.create_sheet("Kunci Pemeriksa")
judul(wk, "Kunci Pemeriksa — 10 Kesalahan yang Ditanam di U-01",
      "Hanya untuk pemeriksa/Wibi — sheet ini dihapus dari file untuk pemain", 6)
header_row(wk, 4, ["No", "Lokasi", "Jenis Kesalahan", "Yang Tertulis", "Yang Seharusnya", "Nilai (Rp)"],
           [6, 26, 24, 42, 42, 16])
def baris(no_baris):
    tgl, ket, cat, amt = rows[no_baris - 1]
    return tgl, ket, cat, amt
kunci = [
    (1, f"Baris No 21 • {bukti[20]}", "Nomor bukti ganda", f"No. bukti {bukti[20]} dipakai dua kali (juga di baris No 6)", "Dua transaksi berbeda harus punya nomor bukti berbeda", baris(21)[3]),
    (2, f"Baris No 87 • {bukti[86]}", "Nomor bukti ganda", f"No. bukti {bukti[86]} dipakai dua kali (juga di baris No 40)", "Dua transaksi berbeda harus punya nomor bukti berbeda", baris(87)[3]),
    (3, "Baris No 110", "Transaksi ganda persis", "Tanggal, keterangan, kategori, dan jumlah sama persis dengan baris No 33", "Transaksi ini tercatat dua kali — satu catatan harus dihapus", baris(110)[3]),
    (4, "Baris No 28", "Kategori tertukar", "“Beli kertas A4, tinta printer, dan map arsip” dicatat sebagai Transportasi", "Kategori seharusnya Alat Tulis & Kantor", 485000),
    (5, "Baris No 73", "Kategori tertukar", "“Isi bensin mobil operasional untuk antar dokumen” dicatat sebagai Konsumsi", "Kategori seharusnya Transportasi", 300000),
    (6, "Baris No 121", "Kategori tertukar", "“Bayar tagihan listrik kantor bulan Februari” dicatat sebagai Alat Tulis & Kantor", "Kategori seharusnya Listrik & Internet", 1850000),
    (7, "Baris No 55", "Salah ketik jumlah (kelebihan satu nol)", "Kopi, gula, dan teh pantry dicatat Rp4.500.000", "Seharusnya Rp450.000 — selisih koreksi Rp4.050.000", 4500000),
    (8, "Baris No 99", "Tanggal di luar kuartal", "Transaksi bertanggal 15/04/2026 masuk laporan Kuartal I", "Tanggal itu masuk Kuartal II — keluarkan dari rekap Kuartal I", baris(99)[3]),
    (9, "Sheet Rekap — Penjualan", "Total yang salah", f"Total staf Rp{staf['Penjualan']:,}".replace(",", "."), f"Total dari data Rp{tot['Penjualan']:,}".replace(",", ".") + " — staf kelebihan Rp5.000.000", tot["Penjualan"]),
    (10, "Sheet Rekap — Konsumsi", "Total yang salah", f"Total staf Rp{staf['Konsumsi']:,}".replace(",", "."), f"Total dari data Rp{tot['Konsumsi']:,}".replace(",", ".") + " — staf kurang Rp750.000", tot["Konsumsi"]),
]
for i, (no, lok, jenis, tertulis, seharusnya, nilai) in enumerate(kunci):
    rr = 5 + i
    for cc, v in enumerate([no, lok, jenis, tertulis, seharusnya, nilai], 1):
        c = wk.cell(row=rr, column=cc, value=v)
        c.font = Font(name="Calibri", size=11); c.border = BORD
        c.alignment = Alignment(vertical="top", wrap_text=True)
        if cc == 6:
            c.number_format = RP
    wk.row_dimensions[rr].height = 32
wk.freeze_panes = "A5"

wb.save(OUT)
print("saved", OUT)
print("total per kategori:", dict(tot))
