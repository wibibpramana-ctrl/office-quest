"""Tes mesin pemeriksa (3.4 + 7.3): 45 fixtures cocok (skor dan kode)
dengan manifest, plus kasus sheet hilang, tugas tidak dikenal, dan
file bukan .xlsx.

Fixture berasal dari Langkah 2.3 (backend/tests/fixtures/; 15 tier 1)
dan 7.3 (30 tier 2-3); manifes mencatat skor/lulus/kode yang diharapkan
dari pemeriksa.
"""

import io
import json
from pathlib import Path

from openpyxl import Workbook

from app.checker import muat_aturan, periksa_bytes, periksa_lembar

FIXTURES = Path(__file__).resolve().parent / "fixtures"


def _muat_manifes():
    with open(FIXTURES / "manifest.json", encoding="utf-8") as f:
        return json.load(f)


def test_45_fixtures_cocok():
    manifes = _muat_manifes()
    assert len(manifes["fixtures"]) == 45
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
    for tugas in ["rekap_penjualan", "absensi", "penilaian_magang"]:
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
