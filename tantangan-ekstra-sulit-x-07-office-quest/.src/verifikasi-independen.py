#!/usr/bin/env python3
"""Verifikasi independen: Tantangan Ekstra Sulit X-07 Office Quest.

Membaca .xlsx dari disk dan menghitung ulang SEMUA jawaban dari nilai-nilai
di sheet "Data Karyawan" dengan Decimal ROUND_HALF_UP, lalu membandingkan
dengan meta.json. TIDAK mengimpor generate.py — model hitung ditulis ulang
di sini dari aturan di brief (termasuk model kesalahan "Hasil Sistem Baru"
per penyebab). Gagal keras (exit 1) bila ada satu pun yang tidak cocok.
"""
import json
import os
import re
import sys
from collections import Counter
from decimal import Decimal, ROUND_HALF_UP

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-ekstra-sulit-x-07-office-quest.xlsx")
META = os.path.join(BASE, "meta.json")
YELLOW = "FFF3B0"

ok = 0
fail = 0


def cek(nama, syarat, detail=""):
    global ok, fail
    if syarat:
        ok += 1
        print(f"  LULUS {nama}")
    else:
        fail += 1
        print(f"  GAGAL {nama} :: {detail}")


def rhu(x):
    return int(Decimal(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def is_yellow(cell):
    try:
        return str(cell.fill.fgColor.rgb)[-6:].upper() == YELLOW
    except Exception:
        return False


PTKP = {"TK/0": 4_500_000, "K/0": 4_875_000, "K/1": 5_250_000}
LABEL = {
    "Benar": "Benar", "Lembur": "Lembur tidak terbayar",
    "Resign": "Resign digaji penuh", "Baru": "Karyawan baru digaji penuh",
    "BPJS": "BPJS salah tarif", "PPh": "PPh 21 salah hitung",
    "Tunjangan": "Tunjangan tidak tetap tidak diprorata",
    "Campuran": "Campuran (2 penyebab)",
}


def pipeline(gaji, tt, ttt, hadir, jb, jl, ptkp, prorata_pokok=True,
             prorata_tunjangan=True, lembur=True,
             kes_rate=Decimal("0.01"), ket_rate=Decimal("0.03"),
             pph_bruto=False):
    pokok = rhu(Decimal(gaji) * hadir / 22) if prorata_pokok else gaji
    upah = rhu(Decimal(gaji) / 173)
    lb = rhu(Decimal(jb) * Decimal("1.5") * upah) if lembur else 0
    ll = rhu(Decimal(jl) * 2 * upah) if lembur else 0
    t = rhu(Decimal(ttt) * hadir / 22) if prorata_tunjangan else ttt
    bruto = pokok + tt + t + lb + ll
    dasar = pokok + tt
    kes = rhu(kes_rate * min(dasar, 12_000_000))
    ket = rhu(ket_rate * dasar)
    bj = rhu(min(Decimal("0.05") * bruto, Decimal(500_000)))
    pb = PTKP[ptkp]
    pph = (rhu(Decimal("0.05") * bruto) if pph_bruto
           else rhu(Decimal("0.05") * max(bruto - kes - ket - bj - pb, 0)))
    return {"pokok_prorata": pokok, "lembur_biasa": lb, "lembur_libur": ll,
            "tunjangan_tidak_tetap_prorata": t, "gaji_bruto": bruto,
            "bpjs_kesehatan": kes, "bpjs_ketenagakerjaan": ket,
            "biaya_jabatan": bj, "ptkp_per_bulan": pb, "pph21": pph,
            "gaji_bersih": bruto - kes - ket - pph}


def sistem_kwargs(label_penyebab, detail):
    kw = {}
    komps = []
    if label_penyebab == "Campuran (2 penyebab)":
        komps = [p.strip() for p in detail.split("+")]
    elif label_penyebab != "Benar":
        komps = [label_penyebab]
    inv = {v: k for k, v in LABEL.items()}
    for c in komps:
        k = inv[c]
        if k == "Lembur":
            kw["lembur"] = False
        elif k in ("Resign", "Baru"):
            kw["prorata_pokok"] = False
            kw["prorata_tunjangan"] = False
        elif k == "BPJS":
            kw["kes_rate"] = Decimal("0.02")
            kw["ket_rate"] = Decimal("0.05")
        elif k == "PPh":
            kw["pph_bruto"] = True
        elif k == "Tunjangan":
            kw["prorata_tunjangan"] = False
    return kw


wb = load_workbook(XLSX)
meta = json.load(open(META, encoding="utf-8"))

print("== Struktur ==")
cek("3 sheet nama benar", wb.sheetnames == ["Instruksi", "Data Karyawan", "Hitung Gaji"], str(wb.sheetnames))
ws_i = wb["Instruksi"]
cek("judul", ws_i["A1"].value == "X-07 — Audit Payroll 500 Karyawan", str(ws_i["A1"].value))
cek("subjudul", ws_i["A2"].value == "Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest  •  Status: DRAFT", str(ws_i["A2"].value))
cek("info 7 baris", [ws_i.cell(r, 3).value for r in range(4, 11)] ==
    ["X-07", "Ekstra Sulit", "Bu Olla", "Studi Kasus — Audit Payroll",
     "15.000 koin  (tanpa XP — XP hanya dari tugas harian)", "Skor ≥ 90",
     "Tantangan HR tersulit di katalog; semua aturan hitung ditulis lengkap di brief, yang diuji ketelitian menerapkannya ke banyak kasus sekaligus."],
    str([ws_i.cell(r, 3).value for r in range(4, 11)]))
cek("meta kode/tingkat/hadiah/skor",
    (meta.get("kode_tantangan"), meta.get("tingkat"), meta.get("hadiah_koin"), meta.get("skor_minimum"))
    == ("X-07", "Ekstra Sulit", 15000, 90), str({k: meta.get(k) for k in ("kode_tantangan", "tingkat", "hadiah_koin", "skor_minimum")}))
cek("meta sheets/slug", meta.get("sheets") == ["Instruksi", "Data Karyawan", "Hitung Gaji"]
    and meta.get("slug") == "tantangan-ekstra-sulit-x-07-office-quest", str(meta.get("sheets")))

n_rumus = sum(1 for ws in wb for row in ws.iter_rows() for c in row
              if isinstance(c.value, str) and c.value.startswith("="))
cek("0 rumus terisi", n_rumus == 0, f"rumus={n_rumus}")

# Contoh rumus di Instruksi: hanya token mirip rumus yang diperiksa petik keritingnya
bad = []
for row in ws_i.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "=" in c.value:
            for m in re.finditer(r"=-?[A-Za-z('][^\s]*", c.value):
                if any(ch in m.group(0) for ch in "“”‘’"):
                    bad.append(m.group(0)[:80])
cek("contoh rumus pakai petik lurus", not bad, str(bad[:3]))
# Contoh rumus memakai alamat yang benar-benar ada di layout
teks_instruksi = "\n".join(str(c.value) for row in ws_i.iter_rows() for c in row if isinstance(c.value, str))
for contoh in ["'Data Karyawan'!C5", "'Data Karyawan'!G5", "'Data Karyawan'!F5",
               "'Data Karyawan'!H5", "'Data Karyawan'!I5", "'Data Karyawan'!E5",
               "'Data Karyawan'!D5", "'Data Karyawan'!K5", "'Data Karyawan'!B5",
               "=B5+C5+D5+E5", "=F5-G5-H5-K5", "=L5-'Data Karyawan'!K5",
               "=COUNTIF(M5:M64", "=SUM(M5:M64)", "=SUMIF(M5:M64", "=-SUMIF(M5:M64"]:
    cek(f"contoh rumus ada: {contoh[:28]}", contoh in teks_instruksi, "tidak ditemukan")

print("== Data Karyawan ==")
dk = wb["Data Karyawan"]
rows = []
for r in range(5, 65):
    rows.append([dk.cell(r, c).value for c in range(1, 12)])
cek("60 baris data", len(rows) == 60, str(len(rows)))
cek("60 nama berbeda", len({x[0] for x in rows}) == 60, str(len({x[0] for x in rows})))
cek("ketiga status PTKP dipakai", set(PTKP) <= {x[1] for x in rows}, str({x[1] for x in rows}))
cek("gaji kelipatan 100rb, 4-12jt",
    all(isinstance(x[2], int) and 4_000_000 <= x[2] <= 12_000_000 and x[2] % 100_000 == 0 for x in rows), "ada gaji di luar syarat")
cek("tunjangan kelipatan 50rb",
    all(x[3] % 50_000 == 0 and x[4] % 50_000 == 0 for x in rows), "ada tunjangan bukan kelipatan 50rb")
cek("hari kerja 22 semua", all(x[5] == 22 for x in rows), "ada hari kerja != 22")
cek("hari hadir 1..22", all(isinstance(x[6], int) and 0 < x[6] <= 22 for x in rows), "ada hari hadir di luar 1..22")
cek("Aktif selalu hadir 22", all(x[6] == 22 for x in rows if x[9] == "Aktif"), "ada Aktif hadir < 22")
cek("Resign/Baru selalu hadir < 22",
    all(x[6] < 22 for x in rows if x[9].startswith(("Resign", "Baru"))), "ada Resign/Baru hadir 22")
cek("status kepegawaian konsisten", all(
    (x[9] == "Aktif") or x[9].startswith("Resign ") or x[9].startswith("Baru ") for x in rows), "ada status aneh")
stray = []
for r in range(1, 65):
    for c in range(1, 12):
        cell = dk.cell(r, c)
        if isinstance(cell, MergedCell):
            continue
        if cell.value is None:
            stray.append(cell.coordinate)
cek("tidak ada sel kosong di Data Karyawan (di luar pengikut merge)", not stray, str(stray[:8]))

print("== Hitung ulang independen vs meta.json ==")
kh = meta["karyawan_harapan"]
cek("meta karyawan_harapan 60 entri", len(kh) == 60, str(len(kh)))
kolom_meta = ["pokok_prorata", "lembur_biasa", "lembur_libur", "tunjangan_tidak_tetap_prorata",
              "gaji_bruto", "bpjs_kesehatan", "bpjs_ketenagakerjaan", "biaya_jabatan",
              "ptkp_per_bulan", "pph21", "gaji_bersih", "selisih"]
salah = []
for i, (x, m) in enumerate(zip(rows, kh), 1):
    nama, ptkp, gaji, tt, ttt, _hk, hadir, jb, jl, status, sistem_file = x
    if m["nama"] != nama:
        salah.append((i, "nama", m["nama"], nama))
        continue
    benar = pipeline(gaji, tt, ttt, hadir, jb, jl, ptkp)
    if m["tunjangan_tidak_tetap"] != ttt:
        salah.append((i, "meta input tunjangan_tidak_tetap", m["tunjangan_tidak_tetap"], ttt))
    kw = sistem_kwargs(m["penyebab"], m.get("penyebab_detail"))
    sistem = pipeline(gaji, tt, ttt, hadir, jb, jl, ptkp, **kw)
    if sistem["gaji_bersih"] != sistem_file:
        salah.append((i, "hasil_sistem", sistem_file, sistem["gaji_bersih"]))
    for k in kolom_meta[:-1]:
        if m[k] != benar[k]:
            salah.append((i, k, m[k], benar[k]))
    if m["selisih"] != benar["gaji_bersih"] - sistem_file:
        salah.append((i, "selisih", m["selisih"], benar["gaji_bersih"] - sistem_file))
    if m["hasil_sistem"] != sistem_file:
        salah.append((i, "meta hasil_sistem", m["hasil_sistem"], sistem_file))
cek("60 karyawan x 13 kolom + hasil sistem cocok persis dengan meta", not salah, str(salah[:5]))
cek("selisih 0 hanya untuk Benar",
    all((m["selisih"] == 0) == (m["penyebab"] == "Benar") for m in kh), "ada selisih 0 di luar Benar / selisih != 0 di Benar")

print("== Desain sampel ==")
cnt = Counter(m["penyebab"] for m in kh)
cek("pembagian per penyebab", dict(cnt) == {"Benar": 10, "Lembur tidak terbayar": 9,
                                            "Resign digaji penuh": 7, "Karyawan baru digaji penuh": 7,
                                            "BPJS salah tarif": 9, "PPh 21 salah hitung": 7,
                                            "Tunjangan tidak tetap tidak diprorata": 5,
                                            "Campuran (2 penyebab)": 6}, str(dict(cnt)))
cek("meta jumlah_per_penyebab cocok", meta.get("jumlah_per_penyebab") == dict(sorted(cnt.items())), str(meta.get("jumlah_per_penyebab")))
cek("ada kasus dasar BPJS > 12jt",
    any(m["pokok_prorata"] + m["tunjangan_tetap"] > 12_000_000 for m in kh),
    "tidak ada")
cek("kasus batas BPJS: Kesehatan = 120.000 persis",
    all(m["bpjs_kesehatan"] == 120_000 for m in kh if m["pokok_prorata"] + m["tunjangan_tetap"] > 12_000_000),
    str([m["bpjs_kesehatan"] for m in kh if m["pokok_prorata"] + m["tunjangan_tetap"] > 12_000_000]))
cek("ada kasus PPh 21 = 0", any(m["pph21"] == 0 for m in kh), "tidak ada")
cek("PPh 21 = 0 hanya bila dasar <= 0",
    all(m["gaji_bruto"] - m["bpjs_kesehatan"] - m["bpjs_ketenagakerjaan"] - m["biaya_jabatan"] - m["ptkp_per_bulan"] <= 0
        for m in kh if m["pph21"] == 0), "ada PPh 0 yang seharusnya kena")
cek("biaya jabatan tidak pernah > 500.000", all(m["biaya_jabatan"] <= 500_000 for m in kh), "ada > 500rb")
cek("penyebab Campuran punya detail 2 komponen",
    all(m.get("penyebab_detail") and len(m["penyebab_detail"].split("+")) == 2 for m in kh if m["penyebab"] == "Campuran (2 penyebab)"),
    "ada Campuran tanpa detail")
cek("Tunjangan: hanya resign/baru",
    all(m["status_kepegawaian"].startswith(("Resign", "Baru")) for m in kh if m["penyebab"] == "Tunjangan tidak tetap tidak diprorata"),
    "ada Tunjangan pada karyawan Aktif")

print("== Rekap ==")
rek = meta["rekap_harapan"]
js = sum(1 for m in kh if m["selisih"] != 0)
ts = sum(m["selisih"] for m in kh)
tk = sum(m["selisih"] for m in kh if m["selisih"] > 0)
tl = -sum(m["selisih"] for m in kh if m["selisih"] < 0)
cek("rekap jumlah_salah", rek["jumlah_salah"] == js == 50, f"meta={rek['jumlah_salah']} hitung={js}")
cek("rekap total_selisih", rek["total_selisih"] == ts, f"meta={rek['total_selisih']} hitung={ts}")
cek("rekap total_kurang_bayar", rek["total_kurang_bayar"] == tk, f"meta={rek['total_kurang_bayar']} hitung={tk}")
cek("rekap total_lebih_bayar", rek["total_lebih_bayar"] == tl, f"meta={rek['total_lebih_bayar']} hitung={tl}")
cek("identitas: total = kurang - lebih", ts == tk - tl, f"{ts} vs {tk}-{tl}")

print("== Sel jawaban kuning kosong ==")
hg = wb["Hitung Gaji"]
jawab = [(r, c) for r in range(5, 65) for c in range(2, 15)]
cek("780 sel jawaban Hitung Gaji kuning kosong",
    len(jawab) == 780 and all(hg.cell(r, c).value is None and is_yellow(hg.cell(r, c)) for r, c in jawab),
    f"n={len(jawab)}")
jawab_rekap = [(67, 2), (68, 2), (69, 2), (70, 2)]
cek("4 sel Rekap kuning kosong",
    all(hg.cell(r, c).value is None and is_yellow(hg.cell(r, c)) for r, c in jawab_rekap),
    "ada sel Rekap tidak kuning/kosong")
cek("label Rekap benar",
    [hg.cell(r, 1).value for r in range(67, 71)] ==
    ["Jumlah karyawan yang sistemnya salah",
     "Total Selisih (benar − sistem)",
     "Total Kurang Bayar (sistem membayar kurang; jumlah selisih positif)",
     "Total Lebih Bayar (sistem membayar lebih; tulis sebagai angka POSITIF)"],
    str([hg.cell(r, 1).value for r in range(67, 71)]))
stray = []
for r in range(1, 71):
    if r == 65:
        continue
    for c in range(1, 15):
        cell = hg.cell(r, c)
        if isinstance(cell, MergedCell):
            continue
        # Baris Rekap 67-70: hanya kolom A (label) dan B (jawaban) yang terisi;
        # kolom C:N kosong memang disengaja (blok Rekap hanya memakai A:B).
        if r in (67, 68, 69, 70) and c >= 3:
            continue
        if cell.value is None and (r, c) not in jawab and (r, c) not in jawab_rekap:
            stray.append(cell.coordinate)
cek("tidak ada sel kosong lain di Hitung Gaji", not stray, str(stray[:8]))

print(f"\nTOTAL: {ok} lulus, {fail} gagal")
sys.exit(1 if fail else 0)
