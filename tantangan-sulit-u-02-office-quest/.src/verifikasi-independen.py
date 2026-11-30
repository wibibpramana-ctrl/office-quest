#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-02 Office Quest.

Menghitung ulang jawaban harapan dari file .xlsx (bukan dari generator)
dan membandingkannya dengan meta.json. Sel kosong yang diizinkan:
pasangan merge (judul, info, label, jawaban gabung), baris pemisah 45,
kolom pemisah I dan area J9:K44 di luar tabel acuan tarif.
"""
import json
import os
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-02-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

TARIF = {"Staff": 25000, "Senior": 40000, "Supervisor": 60000, "Manager": 80000}
RENTANG = {
    "Staff": (4000000, 6000000), "Senior": (7000000, 9000000),
    "Supervisor": (10000000, 13000000), "Manager": (15000000, 20000000),
}
YELLOW = "00FFF3B0"

wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))
cek = []


def lolos(nama, ok, detail=""):
    cek.append((nama, bool(ok), detail))
    print(("LOLOS " if ok else "GAGAL ") + nama + (f" — {detail}" if detail else ""))


# --- Sheet dan judul ---
lolos("tepat 4 sheet", wb.sheetnames == ["Instruksi", "Gaji Pokok", "Jam Lembur", "Rekap Gaji"], str(wb.sheetnames))
ins = wb["Instruksi"]
lolos("judul Instruksi", ins["A1"].value == "U-02 — Rekonsiliasi Gaji dan Lembur Se-Kantor", repr(ins["A1"].value))
lolos("subjudul Instruksi", ins["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT", repr(ins["A2"].value))
info = {ins.cell(row=r, column=1).value: ins.cell(row=r, column=3).value for r in range(4, 11)}
lolos("7 baris info", info == {
    "Kode tantangan": "U-02", "Tingkat": "Sulit", "Pemberi": "Bu Olla",
    "Jenis": "Absensi & HR / Keuangan & Anggaran",
    "Hadiah": "10.000 koin + EKS-08 Lencana Rekonsiliator Andal  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 80",
    "Perkiraan": "Pekerjaan lintas sheet dengan tarif berbeda per jabatan.",
}, str(info))

# --- Contoh rumus: petik lurus, sesuai kolom nyata ---
teks_ins = "\n".join(str(c.value) for row in ins.iter_rows() for c in row if isinstance(c.value, str))
RUMUS_CONTOH = [
    "=VLOOKUP(A5,'Gaji Pokok'!$A$5:$C$44,3,FALSE)",
    "=IFERROR(VLOOKUP(A5,'Jam Lembur'!$A$5:$B$43,2,FALSE),0)",
    "=VLOOKUP($B5,$J$5:$K$8,2,FALSE)",
    "=D5*E5", "=C5+F5",
    '=IF(D5=0,"Data lembur tidak ditemukan","Lengkap")',
    "=SUM(G5:G44)",
]
for rumus in RUMUS_CONTOH:
    lolos(f"contoh rumus ada: {rumus}", rumus in teks_ins)
# Pelajaran M-18: yang dilarang adalah petik keriting DI DALAM rumus contoh.
# Prosa boleh pakai petik keriting (nama sheet). Untuk rumus yang memang
# mengandung petik, pastikan varian berpetik-keritingnya tidak ada;
# rumus tanpa petik tidak punya varian keriting (replace = identitas).
lolos("contoh rumus tanpa petik keriting",
     all(('"' not in rumus) or (rumus.replace('"', "\u201c") not in teks_ins
                                and rumus.replace('"', "\u201d") not in teks_ins)
         for rumus in RUMUS_CONTOH))
lolos("Instruksi sebut 0 = tidak ditemukan",
     "0 di kolom Jam Lembur berarti nama itu tidak ada di sheet Jam Lembur" in teks_ins)
lolos("Instruksi sebut tetap dibayar gaji pokok",
     "tetap dibayar gaji pokoknya" in teks_ins)

# --- Sheet Gaji Pokok ---
gp = wb["Gaji Pokok"]
lolos("header Gaji Pokok", [gp.cell(row=4, column=c).value for c in range(1, 4)] == ["Nama", "Jabatan", "Gaji Pokok (Rp)"])
rows_gp = [[gp.cell(row=r, column=c).value for c in range(1, 4)] for r in range(5, 45)]
lolos("Gaji Pokok 40 baris", len(rows_gp) == 40)
lolos("nama Gaji Pokok unik", len({v[0] for v in rows_gp}) == 40)
lolos("jabatan hanya 4 nilai", {v[1] for v in rows_gp} == set(TARIF))
from collections import Counter
cnt = Counter(v[1] for v in rows_gp)
lolos("tiap jabatan >= 5", all(cnt[j] >= 5 for j in TARIF), str(dict(cnt)))
lolos("gaji pokok kelipatan 100rb dalam rentang jabatan",
     all(isinstance(v[2], int) and v[2] % 100000 == 0 and RENTANG[v[1]][0] <= v[2] <= RENTANG[v[1]][1] for v in rows_gp))

# --- Sheet Jam Lembur ---
jl = wb["Jam Lembur"]
lolos("header Jam Lembur", [jl.cell(row=4, column=c).value for c in range(1, 3)] == ["Nama", "Jam Lembur (jam)"])
rows_jl = [[jl.cell(row=r, column=c).value for c in range(1, 3)] for r in range(5, 44)]
lolos("Jam Lembur 39 baris", len(rows_jl) == 39)
lolos("jam bulat 1-20", all(isinstance(v[1], int) and 1 <= v[1] <= 20 for v in rows_jl))
nama_gp = {v[0] for v in rows_gp}
nama_jl = {v[0] for v in rows_jl}
lolos("tepat 3 nama Gaji Pokok tidak ada di Jam Lembur",
     nama_gp - nama_jl == {"Maya Kusuma", "Kartika Sari", "Hendra Saputra"}, str(nama_gp - nama_jl))
lolos("tepat 2 nama Jam Lembur tidak ada di Gaji Pokok",
     nama_jl - nama_gp == {"Tono Saputra", "Wulan Sari"}, str(nama_jl - nama_gp))
lolos("urutan Jam Lembur tidak sama dengan Gaji Pokok",
     [v[0] for v in rows_jl if v[0] in nama_gp] != [v[0] for v in rows_gp if v[0] in nama_jl])

# --- Sheet Rekap Gaji ---
rk = wb["Rekap Gaji"]
lolos("header Rekap", [rk.cell(row=4, column=c).value for c in range(1, 9)] == [
    "Nama", "Jabatan", "Gaji Pokok (Rp)", "Jam Lembur (jam)", "Tarif per Jam (Rp)",
    "Upah Lembur (Rp)", "Gaji Total (Rp)", "Status"])
rows_rk = [[rk.cell(row=r, column=c).value for c in range(1, 9)] for r in range(5, 45)]
lolos("Rekap 40 baris, Nama+Jabatan sama dengan Gaji Pokok",
     [(v[0], v[1]) for v in rows_rk] == [(v[0], v[1]) for v in rows_gp])
lolos("6 kolom jawaban Rekap kosong + kuning",
     all(v[c] is None and rk.cell(row=r + 5, column=c + 1).fill.fgColor.rgb == YELLOW
         for r, v in enumerate(rows_rk) for c in range(2, 8)))
lolos("tabel acuan tarif J5:K8",
     [(rk.cell(row=r, column=10).value, rk.cell(row=r, column=11).value) for r in range(5, 9)] ==
     [("Staff", 25000), ("Senior", 40000), ("Supervisor", 60000), ("Manager", 80000)])
lolos("header tabel acuan", [rk.cell(row=4, column=c).value for c in (10, 11)] == ["Jabatan", "Tarif per Jam (Rp)"])
lolos("baris 45 pemisah kosong", all(rk.cell(row=45, column=c).value is None for c in range(1, 9)))
lolos("heading Catatan baris 46",
     rk.cell(row=46, column=1).value == "Catatan — Nama di Jam Lembur yang tidak ada di Gaji Pokok")
lolos("2 sel teks Catatan kosong + kuning",
     all(rk.cell(row=r, column=4).value is None and rk.cell(row=r, column=4).fill.fgColor.rgb == YELLOW for r in (47, 48)))
lolos("Total Gaji Se-Kantor kosong + kuning",
     rk.cell(row=49, column=1).value == "Total Gaji Se-Kantor"
     and rk.cell(row=49, column=4).value is None and rk.cell(row=49, column=4).fill.fgColor.rgb == YELLOW)

# --- Sel kosong lain: hanya pasangan merge / pemisah / luar tabel ---
gabung = set()
for wsx in wb.worksheets:
    for rng in wsx.merged_cells.ranges:
        for rr in range(rng.min_row, rng.max_row + 1):
            for cc in range(rng.min_col, rng.max_col + 1):
                if (rr, cc) != (rng.min_row, rng.min_col):
                    gabung.add((wsx.title, rr, cc))
boleh = set(gabung)
# Instruksi: baris pemisah kosong pola M-02 (baris 3, 11, 15, 22).
for rr in (3, 11, 15, 22):
    for cc in range(1, 7):
        boleh.add(("Instruksi", rr, cc))
# Rekap: 6 kolom jawaban C5:H44 + 2 sel teks Catatan + Total (sel kiri atas;
# pasangan merge-nya sudah ada di `gabung`).
for rr in range(5, 45):
    for cc in range(3, 9):
        boleh.add(("Rekap Gaji", rr, cc))
for rr in (47, 48, 49):
    boleh.add(("Rekap Gaji", rr, 4))
# Rekap: baris pemisah 45, kolom pemisah I, area J9:K49 di luar tabel acuan
for rr in range(1, 50):
    boleh.add(("Rekap Gaji", rr, 9))
for rr in range(9, 50):
    boleh.add(("Rekap Gaji", rr, 10))
    boleh.add(("Rekap Gaji", rr, 11))
for cc in range(1, 9):
    boleh.add(("Rekap Gaji", 45, cc))
kosong_lain = []
for wsx in wb.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            if c.value is None and (wsx.title, c.row, c.column) not in boleh:
                # sel di luar area terpakai sheet (di bawah/besamping tabel) abaikan bila baris/kolom kosong total
                kosong_lain.append((wsx.title, c.row, c.column))
lolos("tidak ada sel kosong lain di area terpakai", not kosong_lain, str(kosong_lain[:10]))

# --- Jawaban harapan independen dari file ---
jam_d = {v[0]: v[1] for v in rows_jl}
gaji_d = {v[0]: v[2] for v in rows_gp}
hitung = []
for nama, jabatan in [(v[0], v[1]) for v in rows_gp]:
    j = jam_d.get(nama, 0)
    tarif = TARIF[jabatan]
    hitung.append({
        "nama": nama, "jabatan": jabatan, "gaji_pokok": gaji_d[nama],
        "jam_lembur": j, "tarif": tarif, "upah_lembur": j * tarif,
        "gaji_total": gaji_d[nama] + j * tarif,
        "status": "Lengkap" if nama in jam_d else "Data lembur tidak ditemukan",
    })
lolos("gaji_harapan meta = hitungan independen", meta["gaji_harapan"] == hitung)
lolos("semua Gaji Total berbeda", len({e["gaji_total"] for e in hitung}) == 40)
lolos("nama_tidak_ditemukan meta", meta["nama_tidak_ditemukan"] == ["Maya Kusuma", "Kartika Sari", "Hendra Saputra"])
lolos("nama_ekstra_jam_lembur meta", meta["nama_ekstra_jam_lembur"] == ["Tono Saputra", "Wulan Sari"])
lolos("total_gaji meta", meta["total_gaji"] == sum(e["gaji_total"] for e in hitung), str(meta["total_gaji"]))
lolos("meta kode/tingkat/hadiah/skor/item",
     (meta["kode_tantangan"], meta["tingkat"], meta["hadiah_koin"], meta["skor_minimum"],
      meta["hadiah_item_eksklusif"]) == ("U-02", "Sulit", 10000, 80, "EKS-08 Lencana Rekonsiliator Andal"))

print()
gagal = [c for c in cek if not c[1]]
print(f"HASIL: {len(cek) - len(gagal)}/{len(cek)} lolos" + (f", GAGAL: {[c[0] for c in gagal]}" if gagal else ""))
raise SystemExit(1 if gagal else 0)
