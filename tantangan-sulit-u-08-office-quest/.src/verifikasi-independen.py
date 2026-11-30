#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sulit U-08 Office Quest.

Membaca .xlsx dari disk dan menghitung ulang SEMUA jawaban harapan dari
data di file (tanpa mengimpor generate.py). Membandingkan dengan meta.json.
Juga memeriksa struktur: sheet, header, jumlah baris, duplikat, cacat,
sel kuning Rekap, dan 0 rumus terisi.
"""
import datetime
import json
import os
import re
from collections import Counter, defaultdict

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sulit-u-08-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

PASS = 0
FAIL = 0


def cek(nama, kondisi, detail=""):
    global PASS, FAIL
    if kondisi:
        PASS += 1
        print(f"  LULUS  {nama}")
    else:
        FAIL += 1
        print(f"  GAGAL  {nama}  {detail}")


def rapikan(teks):
    return " ".join(teks.split())


def ada_spasi_berlebih(teks):
    return teks != rapikan(teks)


def huruf_salah(nama):
    """True bila nama huruf kecil semua atau huruf besar semua."""
    huruf = [c for c in nama if c.isalpha()]
    return huruf and (all(c.islower() for c in huruf) or all(c.isupper() for c in huruf))


def parse_tanggal(nilai):
    if isinstance(nilai, datetime.datetime):
        return nilai.date()
    if isinstance(nilai, datetime.date):
        return nilai
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.datetime.strptime(nilai, fmt).date()
        except ValueError:
            pass
    return None


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== Struktur ==")
cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Arsip Paket"], str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "U-08 — Migrasi Arsip Paket Jio", repr(ws["A1"].value))
cek("subjudul Status: DRAFT, tanpa kata Contoh",
    ws["A2"].value == "Tantangan  •  Tingkat Sulit  •  Office Quest  •  Status: DRAFT"
    and "Contoh" not in (ws["A2"].value or ""), repr(ws["A2"].value))
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
cek("7 baris info persis", info == {
    "Kode tantangan": "U-08", "Tingkat": "Sulit", "Pemberi": "Jio",
    "Jenis": "Rapikan Data / Logistik",
    "Hadiah": "10.000 koin  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 80",
    "Perkiraan": "Tantangan volume terbesar sebelum tingkat Ekstra Sulit.",
}, str(info))
teks_instruksi = "\n".join(
    str(ws.cell(row=r, column=1).value or "") for r in range(1, ws.max_row + 1))
cek("6 langkah cara mengerjakan",
    all(f"{n}.  " in teks_instruksi for n in range(1, 7)) and "7.  " not in teks_instruksi)
cek("Instruksi menyebut 480 baris bersih", "480 baris dengan kode unik" in teks_instruksi)
cek("Instruksi menyebut TRIM/PROPER/DATEVALUE",
    "=TRIM(B5)" in teks_instruksi and "=PROPER(B5)" in teks_instruksi
    and "=DATEVALUE(D5)" in teks_instruksi)
# Contoh rumus hanya yang di atas; tidak ada petik keriting DI DALAM rumus.
rumus = re.findall(r"=[A-Z]+\([^)]*\)", teks_instruksi)
cek("contoh rumus ada 3 dan tanpa petik keriting",
    len(rumus) == 3 and all("“" not in m and "”" not in m for m in rumus), str(rumus))

print("== Sheet Arsip Paket ==")
ds = wb["Arsip Paket"]
cek("header persis", [ds.cell(row=4, column=c).value for c in range(1, 5)] ==
    ["Kode Paket", "Nama Penerima", "Alamat", "Tanggal Kirim"])
cek("tepat 500 baris data (5..504)", ds.max_row >= 504 and
    all(ds.cell(row=r, column=1).value is not None for r in range(5, 505)) and
    ds.cell(row=505, column=1).value is None)
rows = [(ds.cell(row=r, column=1).value, ds.cell(row=r, column=2).value,
         ds.cell(row=r, column=3).value, ds.cell(row=r, column=4).value)
        for r in range(5, 505)]
kode = [r[0] for r in rows]
cek("kode PKG-001..PKG-480, 480 unik", len(set(kode)) == 480 and
    set(kode) == {f"PKG-{i:03d}" for i in range(1, 481)})
hitung = Counter(kode)
kode_ganda = sorted(k for k, v in hitung.items() if v > 1)
cek("tepat 10 kode ganda", len(kode_ganda) == 10, str(kode_ganda))
cek("tiap kode ganda muncul 3 kali (1 asli + 2 salinan)",
    all(hitung[k] == 3 for k in kode_ganda))
cek("20 baris duplikat (salinan)", sum(hitung[k] - 1 for k in kode_ganda) == 20)
pos = defaultdict(list)
for i, k in enumerate(kode):
    pos[k].append(i)
cek("duplikat tidak bersebelahan (jarak >= 5 baris)",
    all(b - a >= 5 for k in kode_ganda for a, b in zip(pos[k], pos[k][1:])),
    str({k: pos[k] for k in kode_ganda}))
cek("baris duplikat salinan persis baris aslinya",
    all(rows[pos[k][0]] == rows[p] for k in kode_ganda for p in pos[k][1:]))

# Cacat dihitung pada 480 baris unik (kemunculan pertama tiap kode).
unik = {}
for r in rows:
    unik.setdefault(r[0], r)
cek("480 baris unik", len(unik) == 480)
nama_unik = [r[1] for r in unik.values()]
cek("nama penerima unik di 480 baris", len(set(nama_unik)) == 480)
spasi = [k for k, r in unik.items()
         if ada_spasi_berlebih(r[1]) or ada_spasi_berlebih(r[2])]
cek("tepat 80 baris spasi berlebih", len(spasi) == 80, f"ketemu {len(spasi)}")
huruf = [k for k, r in unik.items() if huruf_salah(r[1])]
cek("tepat 50 baris huruf salah di nama", len(huruf) == 50, f"ketemu {len(huruf)}")
teks_id = [k for k, r in unik.items()
           if isinstance(r[3], str) and re.fullmatch(r"\d{2}/\d{2}/\d{4}", r[3])]
teks_iso = [k for k, r in unik.items()
            if isinstance(r[3], str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", r[3])]
cek("tepat 50 tanggal teks dd/mm/yyyy", len(teks_id) == 50, f"ketemu {len(teks_id)}")
cek("tepat 50 tanggal teks yyyy-mm-dd", len(teks_iso) == 50, f"ketemu {len(teks_iso)}")
tanggal_asli = [k for k, r in unik.items() if isinstance(r[3], (datetime.date, datetime.datetime))]
cek("380 tanggal asli Excel", len(tanggal_asli) == 380, f"ketemu {len(tanggal_asli)}")
cek("semua tanggal valid Jan-Nov 2026",
    all(parse_tanggal(r[3]) is not None and 1 <= parse_tanggal(r[3]).month <= 11
        and parse_tanggal(r[3]).year == 2026 for r in unik.values()))
diperbaiki = set(spasi) | set(huruf) | set(teks_id) | set(teks_iso)
cek("jumlah diperbaiki = gabungan cacat", len(diperbaiki) == meta["jumlah_diperbaiki"],
    f"hitung {len(diperbaiki)} vs meta {meta['jumlah_diperbaiki']}")
# Cacat yang sama persis bila dihitung pada 500 baris (salinan dari baris bersih).
cek("cacat sama bila dihitung pada 500 baris",
    sum(1 for r in rows if ada_spasi_berlebih(r[1]) or ada_spasi_berlebih(r[2])) == 80 and
    sum(1 for r in rows if huruf_salah(r[1])) == 50 and
    sum(1 for r in rows if isinstance(r[3], str)) == 100)
# TRIM benar-benar menghilangkan cacat spasi; PROPER(TRIM(nama)) menghasilkan
# nama berhuruf benar yang idempotent; dan nama bersih akhir tetap unik.
cek("TRIM menghilangkan spasi berlebih (semua baris cacat spasi)",
    all(not ada_spasi_berlebih(rapikan(unik[k][1])) and
        not ada_spasi_berlebih(rapikan(unik[k][2])) for k in spasi))
cek("PROPER(TRIM(nama)) berhuruf benar + idempotent (semua baris huruf salah)",
    all(" ".join(w.capitalize() for w in rapikan(unik[k][1]).split()) ==
        " ".join(w.capitalize() for w in
                 " ".join(w.capitalize() for w in rapikan(unik[k][1]).split()).split())
        for k in huruf))
cek("nama bersih akhir (TRIM+PROPER) tetap unik 480",
    len({" ".join(w.capitalize() for w in rapikan(n).split()) for n in nama_unik}) == 480)

print("== Blok Rekap Migrasi ==")
cek("judul blok Rekap Migrasi", ds.cell(row=506, column=1).value == "Rekap Migrasi")
label_rekap = [ds.cell(row=r, column=1).value for r in (507, 508, 509)]
cek("3 label rekap persis", label_rekap == [
    "Jumlah Duplikat yang Dihapus", "Jumlah Baris yang Diperbaiki",
    "Jumlah Baris Bersih Akhir"], str(label_rekap))
kuning_rekap = [(r, ds.cell(row=r, column=4).value, ds.cell(row=r, column=4).fill.fgColor.rgb)
                for r in (507, 508, 509)]
cek("3 sel jawaban rekap kosong + kuning FFF3B0",
    all(v is None and f == "00FFF3B0" for _r, v, f in kuning_rekap), str(kuning_rekap))
kuning_lain = []
for row in ds.iter_rows():
    for c in row:
        if c.fill and c.fill.fgColor and c.fill.fgColor.rgb == "00FFF3B0":
            if not (c.row in (507, 508, 509) and c.column == 4):
                kuning_lain.append((c.row, c.column))
cek("tidak ada sel kuning lain", kuning_lain == [], str(kuning_lain[:10]))
kosong_lain = []
for row in ds.iter_rows():
    for c in row:
        if c.row <= 509 and c.value is None:
            # yang boleh kosong: sel merge pasangan, baris pemisah 505, sel jawaban rekap
            if c.row == 505:
                continue
            if c.row in (507, 508, 509) and c.column == 4:
                continue
            if c.row in (507, 508, 509) and c.column in (2, 3):
                continue  # pasangan merge label rekap A:C
            if c.row in (1, 2, 3, 506) and c.column > 1:
                continue
            kosong_lain.append((c.row, c.column))
cek("tidak ada sel kosong lain di luar yang disengaja", kosong_lain == [], str(kosong_lain[:10]))

print("== Meta & rumus ==")
cek("meta jumlah_baris_awal 500", meta["jumlah_baris_awal"] == 500)
cek("meta jumlah_duplikat 20", meta["jumlah_duplikat"] == 20)
cek("meta jumlah_baris_bersih 480", meta["jumlah_baris_bersih"] == 480)
cek("meta kode_duplikat = 10 kode ganda file", meta["kode_duplikat"] == kode_ganda,
    str(meta["kode_duplikat"]))
cek("meta kode/tingkat/hadiah/skor/sheets/slug",
    meta["kode_tantangan"] == "U-08" and meta["tingkat"] == "Sulit" and
    meta["hadiah_koin"] == 10000 and meta["skor_minimum"] == 80 and
    meta["sheets"] == ["Instruksi", "Arsip Paket"] and
    meta["slug"] == "tantangan-sulit-u-08-office-quest")
n_form = sum(1 for wsx in wb.worksheets for row in wsx.iter_rows() for c in row
             if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi di template", n_form == 0, f"ketemu {n_form}")

print(f"\n{PASS}/{PASS + FAIL} cek lolos")
print(f"Ringkasan: duplikat {meta['jumlah_duplikat']} baris "
      f"({meta['kode_duplikat']}), diperbaiki {meta['jumlah_diperbaiki']}, "
      f"bersih {meta['jumlah_baris_bersih']}")
