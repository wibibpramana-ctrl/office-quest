"""Tes mesin pemeriksa (3.4 + 7.3 + 7.5 + 7.6 + 7.7 + 7.8 + 7.9 + 7.10): 135 fixtures cocok (skor dan kode)
dengan manifest, plus kasus sheet hilang, tugas tidak dikenal, dan
file bukan .xlsx.

Fixture berasal dari Langkah 2.3 (backend/tests/fixtures/; 15 tier 1),
7.3 (30 tier 2-3), 7.5 (15 stok_gudang), 7.6 (15 anggaran_acara),
7.7 (15 bonus_sales), 7.8 (15 hitung_lembur) dan 7.9 (15 harga_jual);
manifes mencatat skor/lulus/kode yang diharapkan dari pemeriksa.
"""

import io

import pytest
import json
from pathlib import Path

from openpyxl import Workbook

from app.checker import muat_aturan, periksa_bytes, periksa_lembar

FIXTURES = Path(__file__).resolve().parent / "fixtures"


def _muat_manifes():
    with open(FIXTURES / "manifest.json", encoding="utf-8") as f:
        return json.load(f)


def test_180_fixtures_cocok():
    manifes = _muat_manifes()
    assert len(manifes["fixtures"]) == 180
    cache_aturan = {}
    gagal = []
    for entri in manifes["fixtures"]:
        tugas = entri["tugas"]
        tier = entri.get("tier", 1)
        if (tugas, tier) not in cache_aturan:
            cache_aturan[(tugas, tier)] = muat_aturan(tugas, tier)
        data = (FIXTURES / entri["file"]).read_bytes()
        hasil = periksa_bytes(data, manifes["seed"], cache_aturan[(tugas, tier)], tier=tier)
        if (
            hasil["skor"] != entri["skor"]
            or hasil["lulus"] != entri["lulus"]
            or hasil["kode"] != entri["kode"]
        ):
            gagal.append(
                f'{entri["file"]}: dapat skor={hasil["skor"]} lulus={hasil["lulus"]} '
                f'kode={hasil["kode"]}, manifes skor={entri["skor"]} '
                f'lulus={entri["lulus"]} kode={entri["kode"]}'
            )
    assert not gagal, "; ".join(gagal)


def test_centang_lengkap_dan_poin_total_100():
    manifes = _muat_manifes()
    for tugas in ["rekap_penjualan", "absensi", "penilaian_magang", "stok_gudang", "anggaran_acara", "bonus_sales", "hitung_lembur", "harga_jual", "cari_harga", "laporan_wilayah", "rapikan_teks", "jatuh_tempo"]:
        for tier in (1, 2, 3):
            aturan = muat_aturan(tugas, tier)
            assert sum(c.get("points") or 0 for c in aturan["checks"]) == 100
            nama = f"uji-{tugas}-benar.xlsx" if tier == 1 else f"uji-{tugas}-t{tier}-benar.xlsx"
            data = (FIXTURES / nama).read_bytes()
            hasil = periksa_bytes(data, manifes["seed"], aturan, tier=tier)
            assert hasil["skor"] == 100
            assert len(hasil["centang"]) == len(aturan["checks"])
            assert all(c["lulus"] for c in hasil["centang"])
            assert sum(c["poin"] for c in hasil["centang"]) == 100


def test_sheet_hilang_skor_0_kode_altered():
    aturan = muat_aturan("rekap_penjualan")
    aturan_lain = dict(aturan, sheet="TidakAda")
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "Produk"
    buf = io.BytesIO()
    wb.save(buf)
    hasil = periksa_bytes(buf.getvalue(), "fixture-tahap2", aturan_lain)
    assert hasil["skor"] == 0
    assert hasil["lulus"] is False
    assert hasil["kode"] == ["altered"]
    assert all(not c["lulus"] for c in hasil["centang"])


def test_tugas_tidak_dikenal_skor_0_kode_altered():
    aturan = muat_aturan("rekap_penjualan")
    aturan_asing = dict(aturan, tugas="tugas_asing")
    data = (FIXTURES / "uji-rekap_penjualan-benar.xlsx").read_bytes()
    hasil = periksa_bytes(data, "fixture-tahap2", aturan_asing)
    assert hasil["skor"] == 0
    assert hasil["lulus"] is False
    assert hasil["kode"] == ["altered"]


def test_file_bukan_xlsx_skor_0_kode_altered():
    aturan = muat_aturan("absensi")
    hasil = periksa_bytes(b"ini bukan file xlsx", "fixture-tahap2", aturan)
    assert hasil["skor"] == 0
    assert hasil["lulus"] is False
    assert hasil["kode"] == ["altered"]


def test_lembar_kosong_tanpa_rumus():
    """Template kosong (tanpa jawaban): nilai tidak terbaca, tanpa kode
    nilai — hanya nocache bila ada rumus tanpa cache (di sini tidak ada)."""
    from app.template import template_ke_bytes

    aturan = muat_aturan("rekap_penjualan")
    data = template_ke_bytes("rekap_penjualan", "fixture-tahap2")
    hasil = periksa_bytes(data, "fixture-tahap2", aturan)
    # Hanya no_errors yang lulus (5 poin); sisanya gagal tanpa hard/sum.
    assert hasil["skor"] == 5
    assert hasil["kode"] == []


# --- 7.3: evaluator baru dan tier ---

def test_muat_aturan_tier():
    for tugas in ["rekap_penjualan", "absensi", "penilaian_magang"]:
        for tier in (1, 2, 3):
            aturan = muat_aturan(tugas, tier)
            assert aturan["tugas"] == tugas
            assert sum(c.get("points") or 0 for c in aturan["checks"]) == 100
    import pytest

    with pytest.raises(ValueError):
        muat_aturan("rekap_penjualan", 4)
    with pytest.raises(ValueError):
        muat_aturan("rekap_penjualan", 0)


def test_evaluator_jumlah_kriteria_dan_teks_angka():
    """T3 rekap: SUMIF per kategori + Harga teks tetap terhitung."""
    from app.checker import nilai_harapan
    from app.generator import buat_data_tugas

    aoa = buat_data_tugas("rekap_penjualan", "fixture-tahap2", 3)
    aturan = muat_aturan("rekap_penjualan", 3)
    # Ada 5 Harga bertipe teks.
    teks = [r[2] for r in aoa[1:26] if isinstance(r[2], str)]
    assert len(teks) == 5
    cek_subtotal = next(c for c in aturan["checks"] if (c.get("evaluator") or {}).get("jenis") == "jumlah_kriteria")
    for baris, kategori in ((27, "Makanan"), (28, "Minuman"), (29, "Perawatan")):
        harapan = nilai_harapan(cek_subtotal, aoa, 3, baris, aturan["checks"])
        langsung = sum(
            r[1] * (int(r[2]) if isinstance(r[2], str) else r[2])
            for r in aoa[1:26]
            if r[4] == kategori
        )
        assert harapan == langsung


def test_evaluator_tertimbang_dan_bagi():
    """T2/T3 penilaian (bobot) dan T3 absensi (Kehadiran %)."""
    from app.checker import nilai_harapan
    from app.generator import buat_data_tugas

    aoa = buat_data_tugas("penilaian_magang", "fixture-tahap2", 2)
    aturan = muat_aturan("penilaian_magang", 2)
    cek_akhir = next(c for c in aturan["checks"] if (c.get("evaluator") or {}).get("jenis") == "tertimbang")
    for baris in range(2, 17):
        harapan = nilai_harapan(cek_akhir, aoa, 5, baris, aturan["checks"])
        assert harapan == aoa[baris - 1][1] * 0.4 + aoa[baris - 1][2] * 0.6
    # Tepat satu Nilai Akhir 75 (batas Lulus).
    akhir = [
        nilai_harapan(cek_akhir, aoa, 5, baris, aturan["checks"]) for baris in range(2, 17)
    ]
    assert akhir.count(75) == 1

    aoa3 = buat_data_tugas("absensi", "fixture-tahap2", 3)
    aturan3 = muat_aturan("absensi", 3)
    cek_bagi = next(c for c in aturan3["checks"] if (c.get("evaluator") or {}).get("jenis") == "bagi")
    for baris in range(2, 22):
        harapan = nilai_harapan(cek_bagi, aoa3, 15, baris, aturan3["checks"])
        hadir = sum(1 for v in aoa3[baris - 1][1:11] if v == "H")
        assert harapan == hadir / 10


def test_template_tier2_skor_100_lewat_periksa():
    """Template tier 2 kosong dinilai 5 (hanya no_errors) seperti tier 1."""
    from app.template import template_ke_bytes

    aturan = muat_aturan("rekap_penjualan", 2)
    data = template_ke_bytes("rekap_penjualan", "fixture-tahap2", 2)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=2)
    assert hasil["skor"] == 5
    assert hasil["kode"] == []


# --- 7.5: stok_gudang — evaluator hitung_bersyarat/kurang, cek urutan/filter ---

def test_evaluator_hitung_bersyarat_dan_kurang():
    """T1 stok: Habis/Menipis/Aman dari data seed; T2: jumlah per kategori."""
    from app.checker import alamat_sasaran, nilai_harapan
    from app.generator import buat_data_tugas

    aoa = buat_data_tugas("stok_gudang", "fixture-tahap2", 1)
    aturan = muat_aturan("stok_gudang", 1)
    stok = [b[2] for b in aoa[1:11]]
    harapan = {}
    for cek in aturan["checks"]:
        if cek.get("type") != "value":
            continue
        a = alamat_sasaran(cek)[0]
        harapan[cek["cell"]] = nilai_harapan(cek, aoa, a["kolom"], a["baris"], aturan["checks"])
    assert harapan["B12"] == sum(1 for v in stok if v == 0)
    assert harapan["B13"] == sum(1 for v in stok if 1 <= v <= 9)
    assert harapan["B14"] == sum(1 for v in stok if v >= 10)

    aoa2 = buat_data_tugas("stok_gudang", "fixture-tahap2", 2)
    aturan2 = muat_aturan("stok_gudang", 2)
    for cek, kategori in zip(
        [c for c in aturan2["checks"] if c.get("type") == "value"],
        ["ATK", "Elektronik", "Kebersihan"],
    ):
        a = alamat_sasaran(cek)[0]
        assert nilai_harapan(cek, aoa2, a["kolom"], a["baris"], aturan2["checks"]) == sum(
            1 for b in aoa2[1:16] if b[1] == kategori
        )


def _bangun_stok(tier, urut=None, tukar_kolom=False, pakai_filter=True):
    """Workbook Stok Gudang untuk tes cek urutan/filter: tabel (diurutkan
    bila `urut` = "naik"/"turun"/"nama"), jumlah sebagai angka literal
    (tanpa rumus — jadi formula_uses gagal dengan kode "hard"), filter
    bila `pakai_filter`. Kembalikan bytes .xlsx."""
    import io

    from openpyxl import Workbook

    from app.checker import alamat_sasaran, nilai_harapan
    from app.generator import buat_data_tugas

    aoa = buat_data_tugas("stok_gudang", "fixture-tahap2", tier)
    aturan = muat_aturan("stok_gudang", tier)
    n = 10 if tier == 1 else 15 if tier == 2 else 20
    header, data, ringkasan = aoa[0], [list(b) for b in aoa[1:1 + n]], aoa[1 + n:]
    if urut == "naik":
        data.sort(key=lambda b: b[2])
    elif urut == "turun":
        data.sort(key=lambda b: b[2], reverse=True)
    elif urut == "nama":
        data.sort(key=lambda b: b[0])
    elif tukar_kolom:
        # Salah kaprah: hanya kolom Stok yang diurutkan, baris lain tetap.
        stok_urut = sorted(b[2] for b in data)
        for baris, stok_baru in zip(data, stok_urut):
            baris[2] = stok_baru
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for baris in [header] + data + ringkasan:
        ws.append(list(baris))
    for cek in aturan["checks"]:
        if cek.get("type") != "value":
            continue
        a = alamat_sasaran(cek)[0]
        harapan = nilai_harapan(cek, aoa, a["kolom"], a["baris"], aturan["checks"])
        ws.cell(row=a["baris"], column=a["kolom"] + 1, value=harapan)
    if pakai_filter:
        ws.auto_filter.ref = f"A1:C{1 + n}"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_urutan_lolos_tabel_urut_filter_menyala():
    """T1 terurut naik + filter: semua centang lulus kecuali formula_uses
    (jumlah ditulis angka literal di tes ini) -> 90, kode hard."""
    aturan = muat_aturan("stok_gudang", 1)
    data = _bangun_stok(1, urut="naik", pakai_filter=True)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 90
    assert hasil["kode"] == ["hard"]
    centang = {c["label"]: c for c in hasil["centang"]}
    assert centang["Tabel terurut Stok menaik, baris tetap utuh (A2:C11)"]["lulus"]
    assert centang["Filter otomatis terpasang (A1:C11)"]["lulus"]


def test_urutan_gagal_tabel_acak():
    aturan = muat_aturan("stok_gudang", 1)
    data = _bangun_stok(1, urut=None, pakai_filter=True)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 55  # 90 - 35 urutan
    assert hasil["kode"] == ["urutan", "hard"]


def test_urutan_gagal_satu_kolom_saja():
    """Hanya kolom Stok yang diurutkan (baris tertukar isinya): urutan gagal."""
    aturan = muat_aturan("stok_gudang", 1)
    data = _bangun_stok(1, tukar_kolom=True, pakai_filter=True)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 55
    assert hasil["kode"] == ["urutan", "hard"]


def test_filter_mati_kurangi_lima():
    aturan = muat_aturan("stok_gudang", 1)
    data = _bangun_stok(1, urut="naik", pakai_filter=False)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 85  # 90 - 5 filter
    assert hasil["kode"] == ["filter", "hard"]


def test_urutan_turun_dan_nama_tier2_tier3():
    # T2: formula_uses 10 poin -> 90; T3: formula_uses 5 poin -> 95.
    for tier, urut, skor in ((2, "turun", 90), (3, "nama", 95)):
        aturan = muat_aturan("stok_gudang", tier)
        data = _bangun_stok(tier, urut=urut, pakai_filter=True)
        hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=tier)
        assert hasil["skor"] == skor, (tier, hasil)
        assert hasil["kode"] == ["hard"]


def test_template_stok_kosong():
    """Template kosong: hanya no_errors lulus; urutan + filter gagal."""
    from app.template import template_ke_bytes

    aturan = muat_aturan("stok_gudang", 1)
    data = template_ke_bytes("stok_gudang", "fixture-tahap2")
    hasil = periksa_bytes(data, "fixture-tahap2", aturan)
    assert hasil["skor"] == 5
    assert hasil["kode"] == ["urutan", "filter"]


# --- 7.6: anggaran_acara — evaluator bagi bersarang + jumlah_kriteria langsung, cek format_angka ---

def _bangun_anggaran(tier, pakai_format=True, format_salah=False):
    """Workbook Anggaran Acara untuk tes format: jumlah sebagai angka
    literal (tanpa rumus — jadi cek rumus gagal dengan kode "hard"),
    format Rupiah/persen bila `pakai_format` (atau format '#,##0' tanpa
    Rp bila `format_salah`). Kembalikan bytes .xlsx."""
    import io

    from openpyxl import Workbook

    from app.checker import alamat_sasaran, nilai_harapan
    from app.generator import buat_data_tugas

    aoa = buat_data_tugas("anggaran_acara", "fixture-tahap2", tier)
    aturan = muat_aturan("anggaran_acara", tier)
    n = 10 if tier == 1 else 15 if tier == 2 else 20
    baris_total = 2 + n
    baris_persen = []
    for cek in aturan["checks"]:
        if cek.get("type") == "format_angka" and cek.get("format") == "persen":
            baris_persen = [a["baris"] for a in alamat_sasaran(cek)]
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for baris in aoa:
        ws.append(list(baris))
    for cek in aturan["checks"]:
        if cek.get("type") != "value":
            continue
        a = alamat_sasaran(cek)[0]
        harapan = nilai_harapan(cek, aoa, a["kolom"], a["baris"], aturan["checks"])
        ws.cell(row=a["baris"], column=a["kolom"] + 1, value=harapan)
    if pakai_format:
        for r in range(2, baris_total + 1):
            ws.cell(row=r, column=3).number_format = '"Rp"#,##0'
        for r in baris_persen:
            ws.cell(row=r, column=3).number_format = "0.00%"
    elif format_salah:
        # Angka ribuan tanpa "Rp", persen sebagai angka biasa.
        for r in range(2, baris_total + 1):
            ws.cell(row=r, column=3).number_format = "#,##0"
        for r in baris_persen:
            ws.cell(row=r, column=3).number_format = "0.00"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_evaluator_jumlah_kriteria_langsung_dan_bagi():
    """T1 anggaran: total = jumlah Biaya; tiap kategori = SUMIF; tiap
    persen = SUMIF kategori / anggaran total (bagi bersarang)."""
    from app.checker import alamat_sasaran, nilai_harapan
    from app.generator import buat_data_tugas

    aoa = buat_data_tugas("anggaran_acara", "fixture-tahap2", 1)
    aturan = muat_aturan("anggaran_acara", 1)
    biaya = [b[2] for b in aoa[1:11]]
    harapan = {}
    for cek in aturan["checks"]:
        if cek.get("type") != "value":
            continue
        a = alamat_sasaran(cek)[0]
        harapan[cek["cell"]] = nilai_harapan(cek, aoa, a["kolom"], a["baris"], aturan["checks"])
    assert harapan["C12"] == sum(biaya)
    for kat, sel in (("Konsumsi", "C13"), ("Dekorasi", "C14"), ("Sewa", "C15")):
        total_kat = sum(b[2] for b in aoa[1:11] if b[1] == kat)
        assert harapan[sel] == total_kat
    for kat, sel in (("Konsumsi", "C16"), ("Dekorasi", "C17"), ("Sewa", "C18")):
        total_kat = sum(b[2] for b in aoa[1:11] if b[1] == kat)
        assert harapan[sel] == pytest.approx(total_kat / 5000000)


def test_format_angka_lolos_bila_format_benar():
    """T1 berformat Rupiah + persen: semua centang nilai lulus, hanya
    cek rumus yang gagal (angka literal) -> 85, kode hard."""
    aturan = muat_aturan("anggaran_acara", 1)
    data = _bangun_anggaran(1, pakai_format=True)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 85
    assert hasil["kode"] == ["hard"]
    centang = {c["label"]: c for c in hasil["centang"]}
    assert centang["Biaya dan total berformat Rupiah (C2:C12)"]["lulus"]
    assert centang["Persen berformat persen (C16:C18)"]["lulus"]


def test_format_angka_gagal_tanpa_format():
    """T1 tanpa format: -10 (dua cek format) dari 85 -> 75, kode format + hard."""
    aturan = muat_aturan("anggaran_acara", 1)
    data = _bangun_anggaran(1, pakai_format=False)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 75
    assert hasil["kode"] == ["format", "hard"]


def test_format_angka_gagal_format_salah():
    """Ribuan tanpa Rp + persen sebagai angka biasa: format tetap gagal."""
    aturan = muat_aturan("anggaran_acara", 1)
    data = _bangun_anggaran(1, pakai_format=False, format_salah=True)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 75
    assert hasil["kode"] == ["format", "hard"]


def test_template_anggaran_kosong():
    """Template kosong: hanya no_errors lulus (5); format gagal."""
    from app.template import template_ke_bytes

    aturan = muat_aturan("anggaran_acara", 1)
    data = template_ke_bytes("anggaran_acara", "fixture-tahap2")
    hasil = periksa_bytes(data, "fixture-tahap2", aturan)
    assert hasil["skor"] == 5
    assert hasil["kode"] == ["format"]


# --- 7.7: bonus_sales — evaluator if_bertingkat, kali + hitung_bersyarat pakai rujukan ---

def _bangun_bonus(tier, pakai_format=True, format_salah=False):
    """Workbook Bonus Sales untuk tes format: semua sel jawaban sebagai
    angka literal (tanpa rumus — jadi cek rumus gagal dengan kode
    "hard"), format Rupiah/persen bila `pakai_format` (atau format
    '#,##0' tanpa Rp + persen sebagai angka biasa bila
    `format_salah`). Kembalikan bytes .xlsx."""
    import io

    from openpyxl import Workbook

    from app.checker import alamat_sasaran, nilai_harapan
    from app.generator import buat_data_tugas

    aoa = buat_data_tugas("bonus_sales", "fixture-tahap2", tier)
    aturan = muat_aturan("bonus_sales", tier)
    n = 10 if tier == 1 else 15 if tier == 2 else 20
    akhir = 1 + n
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for baris in aoa:
        ws.append(list(baris))
    for cek in aturan["checks"]:
        if cek.get("type") not in ("value", "value_each"):
            continue
        for a in alamat_sasaran(cek):
            harapan = nilai_harapan(cek, aoa, a["kolom"], a["baris"], aturan["checks"])
            ws.cell(row=a["baris"], column=a["kolom"] + 1, value=harapan)
    if pakai_format:
        for r in range(2, akhir + 1):
            ws.cell(row=r, column=4).number_format = '"Rp"#,##0'
            ws.cell(row=r, column=3).number_format = "0.00%"
    elif format_salah:
        # Angka ribuan tanpa "Rp", persen sebagai angka biasa.
        for r in range(2, akhir + 1):
            ws.cell(row=r, column=4).number_format = "#,##0"
            ws.cell(row=r, column=3).number_format = "0.00"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_evaluator_if_bertingkat_kali_dan_hitung():
    """T1 bonus: Bonus % dari IF bertingkat (keempat tingkat muncul);
    Bonus (Rp) = Penjualan x Bonus % (kali pakai rujukan kolom C);
    total, rata-rata, dan hitung sales >= 10% cocok dengan hitungan
    tangan dari data seed."""
    from app.checker import alamat_sasaran, nilai_harapan
    from app.generator import buat_data_tugas, persen_bonus

    aoa = buat_data_tugas("bonus_sales", "fixture-tahap2", 1)
    aturan = muat_aturan("bonus_sales", 1)
    harapan = {}
    for cek in aturan["checks"]:
        if cek.get("type") not in ("value", "value_each"):
            continue
        for a in alamat_sasaran(cek):
            harapan[(a["kolom"], a["baris"])] = nilai_harapan(
                cek, aoa, a["kolom"], a["baris"], aturan["checks"]
            )
    for r in range(2, 12):
        assert harapan[(2, r)] == persen_bonus(aoa[r - 1][1])
        assert harapan[(3, r)] == pytest.approx(aoa[r - 1][1] * persen_bonus(aoa[r - 1][1]))
    penjualan = [b[1] for b in aoa[1:11]]
    bonus_rp = [p * persen_bonus(p) for p in penjualan]
    assert harapan[(1, 12)] == sum(penjualan)
    assert harapan[(3, 13)] == pytest.approx(sum(bonus_rp))
    assert harapan[(2, 14)] == pytest.approx(sum(persen_bonus(p) for p in penjualan) / 10)
    assert harapan[(2, 15)] == sum(1 for p in penjualan if persen_bonus(p) >= 0.1)
    # Keempat tingkat bonus muncul di tier 1 (baris 2-5 dipaksa).
    assert {harapan[(2, r)] for r in range(2, 6)} == {0, 0.05, 0.10, 0.15}


def test_format_angka_bonus_lolos_bila_format_benar():
    """T1 berformat Rupiah + persen: semua centang nilai lulus, hanya
    cek rumus yang gagal (angka literal) -> 90, kode hard."""
    aturan = muat_aturan("bonus_sales", 1)
    data = _bangun_bonus(1, pakai_format=True)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 90
    assert hasil["kode"] == ["hard"]
    centang = {c["label"]: c for c in hasil["centang"]}
    assert centang["Bonus (Rp) berformat Rupiah (D2:D11)"]["lulus"]
    assert centang["Bonus % berformat persen (C2:C11)"]["lulus"]


def test_format_angka_bonus_gagal_tanpa_format():
    """T1 tanpa format: -10 (dua cek format) dari 90 -> 80, kode format + hard."""
    aturan = muat_aturan("bonus_sales", 1)
    data = _bangun_bonus(1, pakai_format=False)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 80
    assert hasil["kode"] == ["format", "hard"]


def test_template_bonus_kosong():
    """Template kosong: hanya no_errors lulus (5); format gagal."""
    from app.template import template_ke_bytes

    aturan = muat_aturan("bonus_sales", 1)
    data = template_ke_bytes("bonus_sales", "fixture-tahap2")
    hasil = periksa_bytes(data, "fixture-tahap2", aturan)
    assert hasil["skor"] == 5
    assert hasil["kode"] == ["format"]


# --- 7.8: hitung_lembur — evaluator lembur, _agregat pakai rujukan ---

def _bangun_lembur(tier, pakai_format=True, format_salah=False):
    """Workbook Hitung Lembur untuk tes format: semua sel jawaban sebagai
    angka literal (tanpa rumus — jadi cek rumus gagal dengan kode
    "hard"), format Rupiah pada C dan D bila `pakai_format` (atau format
    '#,##0' tanpa Rp bila `format_salah`). Kembalikan bytes .xlsx."""
    import io

    from openpyxl import Workbook

    from app.checker import alamat_sasaran, nilai_harapan
    from app.generator import buat_data_tugas

    aoa = buat_data_tugas("hitung_lembur", "fixture-tahap2", tier)
    aturan = muat_aturan("hitung_lembur", tier)
    n = 10 if tier == 1 else 15 if tier == 2 else 20
    akhir = 1 + n
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for baris in aoa:
        ws.append(list(baris))
    for cek in aturan["checks"]:
        if cek.get("type") not in ("value", "value_each"):
            continue
        for a in alamat_sasaran(cek):
            harapan = nilai_harapan(cek, aoa, a["kolom"], a["baris"], aturan["checks"])
            ws.cell(row=a["baris"], column=a["kolom"] + 1, value=harapan)
    if pakai_format:
        for r in range(2, akhir + 1):
            ws.cell(row=r, column=3).number_format = '"Rp"#,##0'
            ws.cell(row=r, column=4).number_format = '"Rp"#,##0'
    elif format_salah:
        # Angka ribuan tanpa "Rp".
        for r in range(2, akhir + 1):
            ws.cell(row=r, column=3).number_format = "#,##0"
            ws.cell(row=r, column=4).number_format = "#,##0"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_evaluator_lembur_dan_agregat():
    """T1 lembur: Upah Lembur dari evaluator lembur (jam pertama 1,5x,
    sisanya 2x); total, rata-rata, dan hitung >4 jam cocok dengan hitungan
    tangan dari data seed. Total/Rata-rata Upah membuktikan perbaikan
    _agregat (rujukan didahulukan, bukan B*C mentah)."""
    from app.checker import alamat_sasaran, nilai_harapan
    from app.generator import buat_data_tugas, upah_lembur

    aoa = buat_data_tugas("hitung_lembur", "fixture-tahap2", 1)
    aturan = muat_aturan("hitung_lembur", 1)
    harapan = {}
    for cek in aturan["checks"]:
        if cek.get("type") not in ("value", "value_each"):
            continue
        for a in alamat_sasaran(cek):
            harapan[(a["kolom"], a["baris"])] = nilai_harapan(
                cek, aoa, a["kolom"], a["baris"], aturan["checks"]
            )
    for r in range(2, 12):
        assert harapan[(3, r)] == pytest.approx(upah_lembur(aoa[r - 1][1], aoa[r - 1][2]))
    jam = [b[1] for b in aoa[1:11]]
    upah = [upah_lembur(b[1], b[2]) for b in aoa[1:11]]
    assert harapan[(1, 12)] == sum(jam)
    assert harapan[(3, 13)] == pytest.approx(sum(upah))
    assert harapan[(3, 14)] == pytest.approx(sum(upah) / 10)
    assert harapan[(1, 15)] == sum(1 for j in jam if j > 4)
    # Empat baris pertama dipaksa: 0 jam -> 0; 1 jam -> 1,5x; 2 jam ->
    # 1,5x+2x; 6 jam -> masuk hitungan >4 jam.
    assert (aoa[1][1], aoa[2][1], aoa[3][1], aoa[4][1]) == (0, 1, 2, 6)
    assert harapan[(3, 2)] == 0
    assert harapan[(3, 3)] == pytest.approx(aoa[2][2] * 1.5)
    assert harapan[(3, 4)] == pytest.approx(aoa[3][2] * 1.5 + aoa[3][2] * 2)
    # Tanpa perbaikan _agregat, Total Upah akan jadi jumlah B*C mentah.
    assert harapan[(3, 13)] != pytest.approx(sum(j * t for j, t in zip(jam, [b[2] for b in aoa[1:11]])))


def test_format_angka_lembur_lolos_bila_format_benar():
    """T1 berformat Rupiah (C dan D): semua centang nilai lulus, hanya
    cek rumus yang gagal (angka literal) -> 90, kode hard."""
    aturan = muat_aturan("hitung_lembur", 1)
    data = _bangun_lembur(1, pakai_format=True)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 90
    assert hasil["kode"] == ["hard"]
    centang = {c["label"]: c for c in hasil["centang"]}
    assert centang["Upah per Jam berformat Rupiah (C2:C11)"]["lulus"]
    assert centang["Upah Lembur berformat Rupiah (D2:D11)"]["lulus"]


def test_format_angka_lembur_gagal_tanpa_format():
    """T1 tanpa format: -10 (dua cek format) dari 90 -> 80, kode format + hard."""
    aturan = muat_aturan("hitung_lembur", 1)
    data = _bangun_lembur(1, pakai_format=False)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 80
    assert hasil["kode"] == ["format", "hard"]


def test_template_lembur_kosong():
    """Template kosong: hanya no_errors lulus (5); format gagal."""
    from app.template import template_ke_bytes

    aturan = muat_aturan("hitung_lembur", 1)
    data = template_ke_bytes("hitung_lembur", "fixture-tahap2")
    hasil = periksa_bytes(data, "fixture-tahap2", aturan)
    assert hasil["skor"] == 5
    assert hasil["kode"] == ["format"]


# --- 7.9: harga_jual — evaluator jual (ROUND), format Rupiah + persen ---

def _bangun_jual(tier, pakai_format=True, format_salah=False):
    """Workbook Harga Jual untuk tes format: semua sel jawaban sebagai
    angka literal (tanpa rumus — jadi cek rumus gagal dengan kode
    "hard"), format Rupiah pada B dan D + persen pada C bila
    `pakai_format` (atau format tanpa Rp/% bila `format_salah`).
    Kembalikan bytes .xlsx."""
    import io

    from openpyxl import Workbook

    from app.checker import alamat_sasaran, nilai_harapan
    from app.generator import buat_data_tugas

    aoa = buat_data_tugas("harga_jual", "fixture-tahap2", tier)
    aturan = muat_aturan("harga_jual", tier)
    n = 10 if tier == 1 else 15 if tier == 2 else 20
    akhir = 1 + n
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for baris in aoa:
        ws.append(list(baris))
    for cek in aturan["checks"]:
        if cek.get("type") not in ("value", "value_each"):
            continue
        for a in alamat_sasaran(cek):
            harapan = nilai_harapan(cek, aoa, a["kolom"], a["baris"], aturan["checks"])
            ws.cell(row=a["baris"], column=a["kolom"] + 1, value=harapan)
    if pakai_format:
        for r in range(2, akhir + 1):
            ws.cell(row=r, column=2).number_format = '"Rp"#,##0'
            ws.cell(row=r, column=3).number_format = "0.00%"
            ws.cell(row=r, column=4).number_format = '"Rp"#,##0'
    elif format_salah:
        # Angka tanpa "Rp" dan tanpa "%".
        for r in range(2, akhir + 1):
            ws.cell(row=r, column=2).number_format = "#,##0"
            ws.cell(row=r, column=3).number_format = "0.00"
            ws.cell(row=r, column=4).number_format = "#,##0"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_evaluator_jual_dan_agregat():
    """T1 jual: Harga Jual dari evaluator jual (ROUND ke ratusan);
    total, rata-rata, dan hitung >=30% cocok dengan hitungan tangan
    dari data seed. Total Harga Jual membuktikan perbaikan _agregat
    (rujukan didahulukan, bukan B*(1+C) mentah tanpa ROUND)."""
    from app.checker import alamat_sasaran, nilai_harapan
    from app.generator import buat_data_tugas, harga_jual

    aoa = buat_data_tugas("harga_jual", "fixture-tahap2", 1)
    aturan = muat_aturan("harga_jual", 1)
    harapan = {}
    for cek in aturan["checks"]:
        if cek.get("type") not in ("value", "value_each"):
            continue
        for a in alamat_sasaran(cek):
            harapan[(a["kolom"], a["baris"])] = nilai_harapan(
                cek, aoa, a["kolom"], a["baris"], aturan["checks"]
            )
    for r in range(2, 12):
        assert harapan[(3, r)] == pytest.approx(harga_jual(aoa[r - 1][1], aoa[r - 1][2]))
    pokok = [b[1] for b in aoa[1:11]]
    markup = [b[2] for b in aoa[1:11]]
    jual = [harga_jual(p, m) for p, m in zip(pokok, markup)]
    assert harapan[(1, 12)] == sum(pokok)
    assert harapan[(3, 13)] == pytest.approx(sum(jual))
    assert harapan[(2, 14)] == pytest.approx(sum(markup) / 10)
    assert harapan[(2, 15)] == sum(1 for m in markup if m >= 0.3)
    # Empat baris pertama dipaksa: 10%, 20%, 30%, 12%.
    assert (aoa[1][2], aoa[2][2], aoa[3][2], aoa[4][2]) == (0.10, 0.20, 0.30, 0.12)
    assert harapan[(3, 2)] == pytest.approx(harga_jual(aoa[1][1], 0.10))
    assert harapan[(3, 5)] == pytest.approx(harga_jual(aoa[4][1], 0.12))
    # Tanpa ROUND, baris 12% akan jadi B*(1+C) mentah (500640),
    # bukan 500600 — ROUND benar-benar mengubah nilai di baris itu
    # (produk bukan kelipatan 100).
    assert harapan[(3, 5)] != pytest.approx(aoa[4][1] * 1.12)
    assert aoa[4][1] * 1.12 % 100 != 0


def test_format_angka_jual_lolos_bila_format_benar():
    """T1 berformat Rupiah (B dan D) + persen (C): semua centang nilai
    lulus, hanya cek rumus yang gagal (angka literal) -> 90, kode hard."""
    aturan = muat_aturan("harga_jual", 1)
    data = _bangun_jual(1, pakai_format=True)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 90
    assert hasil["kode"] == ["hard"]
    centang = {c["label"]: c for c in hasil["centang"]}
    assert centang["Harga Pokok berformat Rupiah (B2:B11)"]["lulus"]
    assert centang["Markup % berformat persen (C2:C11)"]["lulus"]
    assert centang["Harga Jual berformat Rupiah (D2:D11)"]["lulus"]


def test_format_angka_jual_gagal_tanpa_format():
    """T1 tanpa format: -15 (tiga cek format) dari 90 -> 75, kode format + hard."""
    aturan = muat_aturan("harga_jual", 1)
    data = _bangun_jual(1, pakai_format=False)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 75
    assert hasil["kode"] == ["format", "hard"]


def test_format_angka_jual_gagal_format_salah():
    """T1 format tanpa Rp/%: tiga cek format gagal -> 75, kode format + hard."""
    aturan = muat_aturan("harga_jual", 1)
    data = _bangun_jual(1, pakai_format=False, format_salah=True)
    hasil = periksa_bytes(data, "fixture-tahap2", aturan, tier=1)
    assert hasil["skor"] == 75
    assert hasil["kode"] == ["format", "hard"]


def test_template_jual_kosong():
    """Template kosong: hanya no_errors lulus (5); format gagal."""
    from app.template import template_ke_bytes

    aturan = muat_aturan("harga_jual", 1)
    data = template_ke_bytes("harga_jual", "fixture-tahap2")
    hasil = periksa_bytes(data, "fixture-tahap2", aturan)
    assert hasil["skor"] == 5
    assert hasil["kode"] == ["format"]


# --- 30 Nov 2026: nilai cache berupa teks berformat (kasus Wibi) ---


def test_urai_angka_teks_format_tampilan():
    from app.checker import urai_angka_teks

    kasus = {
        # Kasus Wibi (Google Sheets, lokal AS): ribuan koma, persen titik.
        "Rp2,810,000": 2810000,
        "50.18%": 0.5018,
        # Lokal Indonesia: ribuan titik, persen koma.
        "Rp2.810.000": 2810000,
        "50,18%": 0.5018,
        "Rp 1.410.000": 1410000,
        "28,20%": 0.282,
        # Campuran pemisah: yang terakhir desimal.
        "1.234,56": 1234.56,
        "1,234.56": 1234.56,
        "Rp2.810.000,50": 2810000.5,
        # Polos dan desimal biasa.
        "2810000": 2810000,
        "50.18": 50.18,
        "0.282": 0.282,
        "2.810": 2810,
        "-Rp1.000": -1000,
        "Rp-1.000": -1000,
    }
    for teks, harapan in kasus.items():
        assert urai_angka_teks(teks) == pytest.approx(harapan), teks
    for bukan in ("", "Rp", "%", "halo", "12a", "Rp12a", "Rp  "):
        assert urai_angka_teks(bukan) is None, bukan


def test_nilai_cache_angka_teks_berformat():
    from app.checker import Sel, nilai_cache_angka, sel_berisi_angka

    assert nilai_cache_angka(Sel(nilai="Rp2,810,000")) == 2810000
    assert nilai_cache_angka(Sel(nilai="50.18%")) == pytest.approx(0.5018)
    assert nilai_cache_angka(Sel(nilai="Rp2.810.000")) == 2810000
    assert nilai_cache_angka(Sel(nilai="28,20%")) == pytest.approx(0.282)
    assert nilai_cache_angka(Sel(nilai="halo")) is None
    assert nilai_cache_angka(Sel(nilai=2810000)) == 2810000  # angka biasa tetap jalan
    assert sel_berisi_angka(Sel(nilai="Rp2.810.000")) is True
    assert sel_berisi_angka(Sel(nilai="halo")) is False


def _lembar_anggaran_berformat(nilai_c12_salah=False):
    """Lembar Anggaran Acara seperti file Google Sheets Wibi: nilai
    cache berupa teks berformat ("Rp2,810,000", "50.18%"), rumus
    tetap ada. Harapan dihitung dari seed yang sama."""
    from app.checker import Lembar, Sel, alamat_sasaran, nilai_harapan
    from app.generator import buat_data_tugas

    seed = "benih-uji-format"
    aoa = buat_data_tugas("anggaran_acara", seed, 1)
    aturan = muat_aturan("anggaran_acara", 1)
    sel = {}
    for r, baris in enumerate(aoa, start=1):
        for c, nilai in enumerate(baris):
            sel[(c, r)] = Sel(nilai=nilai)
    kategori = []
    for baris in aoa[1:]:
        if baris[1] not in kategori:
            kategori.append(baris[1])
    for cek in aturan["checks"]:
        if cek.get("type") != "value":
            continue
        a = alamat_sasaran(cek)[0]
        harapan = nilai_harapan(cek, aoa, a["kolom"], a["baris"], aturan["checks"])
        if a["baris"] <= 15:
            teks = "Rp" + f"{int(harapan):,}"
            rumus = "=SUM(C2:C11)" if a["baris"] == 12 else (
                f"=SUMIF($B$2:$B$11,\"{kategori[a['baris'] - 13]}\",$C$2:$C$11)"
            )
            sel[(a["kolom"], a["baris"])] = Sel(rumus=rumus, nilai=teks, format='"Rp"#,##0')
        else:
            teks = f"{harapan * 100:.2f}%"
            rumus = f"=C{a['baris'] - 3}/$G$1"
            sel[(a["kolom"], a["baris"])] = Sel(rumus=rumus, nilai=teks, format="0.00%")
    if nilai_c12_salah:
        sel[(2, 12)] = Sel(rumus="=SUM(C2:C11)", nilai="Rp9.999.999", format='"Rp"#,##0')
    for r in range(2, 12):
        if (2, r) in sel:
            sel[(2, r)].format = '"Rp"#,##0'
    return Lembar(nama="Data", sel=sel), seed, aturan


def test_nilai_teks_berformat_lolos_anggaran():
    """Kasus Wibi ujung ke ujung: 7 cek nilai Anggaran Acara lulus
    walau nilai cache-nya teks berformat — skor 100."""
    from app.checker import periksa_lembar

    lembar, seed, aturan = _lembar_anggaran_berformat()
    hasil = periksa_lembar(lembar, seed, aturan)
    assert hasil["skor"] == 100, hasil
    assert hasil["lulus"] is True
    assert hasil["kode"] == []


def test_nilai_teks_berformat_salah_tetap_gagal():
    """Pengurai tidak mengesahkan segalanya: nilai salah tetap gagal
    (skor 90 — hanya cek C12 yang jatuh; lulus tetap karena 90 >= 70)."""
    from app.checker import periksa_lembar

    lembar, seed, aturan = _lembar_anggaran_berformat(nilai_c12_salah=True)
    hasil = periksa_lembar(lembar, seed, aturan)
    assert hasil["skor"] == 90
    cek_c12 = next(c for c in hasil["centang"] if "C12" in c["label"])
    assert cek_c12["lulus"] is False
