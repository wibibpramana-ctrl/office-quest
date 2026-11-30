#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Sedang S-20 Office Quest (xlsx).

Menghitung ulang dari file .xlsx (bukan dari generator) dan membandingkan
dengan meta.json. Sel-sel kosong yang diharapkan: kolom jawaban kuning,
baris pemisah, dan sel pendamping merge (bukan sel kiri-atas merge).
"""
import datetime
import json
import os
import re
import sys
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sedang-s-20-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")

checks = []
def cek(nama, ok, detail=""):
    checks.append((nama, ok, detail))
    print(("LOLOS " if ok else "GAGAL ") + nama + (f" — {detail}" if detail else ""))

wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

cek("tepat 2 sheet", wb.sheetnames == ["Instruksi", "Kas Kasir"], str(wb.sheetnames))
ws = wb["Instruksi"]
cek("judul Instruksi", ws["A1"].value == "S-20 — Audit Kecil: Selisih Kas Kasir Toko", repr(ws["A1"].value))
cek("subjudul Instruksi", ws["A2"].value == "Tantangan  •  Tingkat Sedang  •  Office Quest  •  Status: DRAFT", repr(ws["A2"].value))
cek("subjudul tanpa kata Contoh", "Contoh" not in (ws["A2"].value or ""))
info = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=3).value for r in range(4, 11)}
info_harapan = {
    "Kode tantangan": "S-20",
    "Tingkat": "Sedang",
    "Pemberi": "Dito",
    "Jenis": "Audit",
    "Hadiah": "2.500 koin + EKS-06 Lencana Auditor Muda  (tanpa XP — XP hanya dari tugas harian)",
    "Syarat lulus": "Skor ≥ 80",
    "Perkiraan": "Audit kasir adalah pekerjaan nyata yang sensitif; angka harus tepat.",
}
cek("7 baris info persis", info == info_harapan, str(info) if info != info_harapan else "")
# Contoh rumus di Instruksi: ambil semua substring diawali "=" sampai spasi/akhir,
# pastikan tidak ada petik keriting DI DALAM rumus (petik keriting di prosa boleh).
teks_instruksi = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
rumus = re.findall(r"=[A-Z(][^ \u201d]*", teks_instruksi)
cek("contoh rumus ditemukan 3", len(rumus) == 3, str(rumus))
cek("contoh rumus tanpa petik keriting", all("\u201c" not in r and "\u201d" not in r for r in rumus), str(rumus))
cek("contoh rumus Selisih =E5-D5", any(r.startswith("=E5-D5") for r in rumus), str(rumus))
cek("contoh rumus Status IF ABS", any(r.startswith("=IF(ABS(F5)>20000") for r in rumus), str(rumus))
cek("contoh rumus SUMIF", any(r.startswith("=SUMIF($B$5:$B$67,$A71,$F$5:$F$67)") for r in rumus), str(rumus))

ds = wb["Kas Kasir"]
cek("header Kas Kasir persis", [ds.cell(row=4, column=c).value for c in range(1, 8)] ==
    ["Tanggal", "Kasir", "Sesi", "Kas Sistem (Rp)", "Kas Fisik (Rp)", "Selisih (Rp)", "Status"])
rows = [[ds.cell(row=r, column=c).value for c in range(1, 8)] for r in range(5, 68)]
cek("tepat 63 baris data", len(rows) == 63, str(len(rows)))
def tgl(v):
    return v.date() if isinstance(v, datetime.datetime) else v
cek("Tanggal nilai tanggal asli Nov 2026",
    all(isinstance(v[0], (datetime.date, datetime.datetime)) and str(v[0])[:7] == "2026-11" for v in rows))
cek("tanggal 2-8 Nov 2026", sorted({tgl(v[0]) for v in rows}) ==
    [datetime.date(2026, 11, d) for d in range(2, 9)])
from collections import Counter
cek("tiap kasir di semua 7 hari",
    all(len({tgl(v[0]) for v in rows if v[1] == k}) == 7 for k in ["Ratna Dewi", "Agus Setiawan", "Lina Marlina"]))
cek("tiap kasir 21 baris", Counter(v[1] for v in rows) ==
    {"Ratna Dewi": 21, "Agus Setiawan": 21, "Lina Marlina": 21}, str(Counter(v[1] for v in rows)))
cek("Sesi hanya Pagi/Siang/Malam", set(v[2] for v in rows) == {"Pagi", "Siang", "Malam"})
cek("Kas Sistem kelipatan 1.000 dalam 500rb-5jt",
    all(isinstance(v[3], int) and 500000 <= v[3] <= 5000000 and v[3] % 1000 == 0 for v in rows))
cek("Kas Fisik kelipatan 1.000 dalam 500rb-5jt",
    all(isinstance(v[4], int) and 500000 <= v[4] <= 5000000 and v[4] % 1000 == 0 for v in rows))
cek("kolom Selisih kosong + kuning",
    all(v[5] is None and ds.cell(row=r + 5, column=6).fill.fgColor.rgb == "00FFF3B0" for r, v in enumerate(rows)))
cek("kolom Status kosong + kuning",
    all(v[6] is None and ds.cell(row=r + 5, column=7).fill.fgColor.rgb == "00FFF3B0" for r, v in enumerate(rows)))
cek("heading Rekap baris 69", ds["A69"].value == "Rekap — Total Selisih per Kasir", repr(ds["A69"].value))
cek("header Rekap baris 70", ds["A70"].value == "Kasir" and ds["D70"].value == "Total Selisih (Rp)")
cek("3 sel Total Selisih kosong + kuning",
    all(ds.cell(row=r, column=4).value is None and ds.cell(row=r, column=4).fill.fgColor.rgb == "00FFF3B0"
        for r in (71, 72, 73)) and
    [ds.cell(row=r, column=1).value for r in (71, 72, 73)] == ["Ratna Dewi", "Agus Setiawan", "Lina Marlina"])
cek("heading Hari Diselidiki baris 75", (ds["A75"].value or "").startswith("Hari yang Harus Diselidiki"), repr(ds["A75"].value))
cek("3 sel teks Diselidiki kosong + kuning",
    all(ds.cell(row=r, column=1).value is None and ds.cell(row=r, column=1).fill.fgColor.rgb == "00FFF3B0"
        for r in (76, 77, 78)))
# Sel kosong lain: kecualikan sel pendamping merge + sel jawaban + baris pemisah 68/74.
pendamping = set()
for mr in ds.merged_cells.ranges:
    for rr in range(mr.min_row, mr.max_row + 1):
        for cc in range(mr.min_col, mr.max_col + 1):
            if (rr, cc) != (mr.min_row, mr.min_col):
                pendamping.add((rr, cc))
jawaban = {(r, 6) for r in range(5, 68)} | {(r, 7) for r in range(5, 68)} | \
          {(r, 4) for r in (71, 72, 73)} | {(r, 1) for r in (76, 77, 78)}
pemisah = {(r, c) for r in (68, 74) for c in range(1, 8)}
kosong_lain = []
for row in ds.iter_rows():
    for c in row:
        if c.value is None and (c.row, c.column) not in pendamping | jawaban | pemisah:
            kosong_lain.append(c.coordinate)
cek("tidak ada sel kosong lain di Kas Kasir", kosong_lain == [], str(kosong_lain))

# Hitung ulang independen dari file, bandingkan dengan meta.
hitung = []
for v in rows:
    selisih = v[4] - v[3]
    status = "Selidiki" if abs(selisih) > 20000 else "Cocok"
    hitung.append({"tanggal": tgl(v[0]).isoformat(), "kasir": v[1], "sesi": v[2],
                   "kas_sistem": v[3], "kas_fisik": v[4], "selisih": selisih, "status": status})
cek("selisih_harapan meta cocok", meta["selisih_harapan"] == hitung)
selidiki = [e for e in hitung if e["status"] == "Selidiki"]
cek("tepat 3 Selidiki", len(selidiki) == 3, str(len(selidiki)))
cek("3 Selidiki di kasir berbeda", len({e["kasir"] for e in selidiki}) == 3)
cek("3 Selidiki di hari berbeda", len({e["tanggal"] for e in selidiki}) == 3)
cek("3 Selidiki di sesi berbeda", len({e["sesi"] for e in selidiki}) == 3)
cek("3 Selidiki = meta hari_selidiki",
    meta["hari_selidiki"] == [{"tanggal": e["tanggal"], "kasir": e["kasir"], "sesi": e["sesi"], "selisih": e["selisih"]} for e in selidiki])
cek("jumlah_selidiki meta = 3", meta.get("jumlah_selidiki") == 3)
total = [{"kasir": k, "total_selisih": sum(e["selisih"] for e in hitung if e["kasir"] == k)}
         for k in ["Ratna Dewi", "Agus Setiawan", "Lina Marlina"]]
cek("total_selisih_per_kasir meta cocok", meta["total_selisih_per_kasir"] == total, str(total))
cek("total selisih per kasir semua beda", len({t["total_selisih"] for t in total}) == 3)
cek("ada selisih negatif, nol, positif",
    any(e["selisih"] < 0 for e in hitung) and any(e["selisih"] == 0 for e in hitung) and any(e["selisih"] > 0 for e in hitung))
cek("jebakan batas +20.000 = Cocok", any(e["selisih"] == 20000 and e["status"] == "Cocok" for e in hitung))
cek("jebakan batas -20.000 = Cocok", any(e["selisih"] == -20000 and e["status"] == "Cocok" for e in hitung))
cek("meta kode/tingkat/hadiah/skor",
    (meta.get("kode_tantangan"), meta.get("tingkat"), meta.get("hadiah_koin"), meta.get("skor_minimum")) ==
    ("S-20", "Sedang", 2500, 80))
cek("meta hadiah_item_eksklusif EKS-06", meta.get("hadiah_item_eksklusif") == "EKS-06 Lencana Auditor Muda")
cek("meta sheets/slug", meta.get("sheets") == ["Instruksi", "Kas Kasir"] and meta.get("slug") == "tantangan-sedang-s-20-office-quest")
val = json.load(open(os.path.join(BASE, ".src", "validate", "xlsx.json"), encoding="utf-8"))
cek("validasi: 0 rumus terisi", val.get("formulas") == 0 and all(s.get("formulas") == 0 for s in val.get("per_sheet", [])))
cek("validasi: 2 sheet", val.get("sheet_count") == 2)

gagal = [n for n, ok, _ in checks if not ok]
print(f"\n{len(checks) - len(gagal)}/{len(checks)} cek lolos" + (f" — GAGAL: {gagal}" if gagal else ""))
sys.exit(1 if gagal else 0)
