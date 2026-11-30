"""Tes tiket Tantangan (8.8 batas waktu + 8.9 tanpa hint): terbit
dari tiket tugas, tenggat = terbit + batas menit (batas_waktu) atau
kedaluwarsa tiket tugas (tanpa_hint), dalam/lewat batas, palsu
ditolak, tidak cocok dengan tugas ditolak."""

from datetime import date, datetime, timedelta, timezone

import pytest

from app.tiket import (
    GalatTiket,
    periksa_tiket,
    periksa_tiket_tantangan,
    terbitkan_tiket,
    terbitkan_tiket_tantangan,
    urai_benih_harian,
)

GARAM_TES = "garam-tes-8-8"
KINI = datetime(2026, 11, 30, 10, 0, 0, tzinfo=timezone.utc)


def _tiket_tugas(sekarang=KINI):
    return terbitkan_tiket("rekap_penjualan", GARAM_TES, tier=2, benih_publik="benih-88", sekarang=sekarang)


def test_terbit_menyalin_tugas_dan_tenggat():
    tiket = terbitkan_tiket_tantangan(_tiket_tugas(), GARAM_TES, "batas_waktu", 20, sekarang=KINI)
    muatan = periksa_tiket(tiket, GARAM_TES, sekarang=KINI)
    assert muatan["jenis"] == "rekap_penjualan"
    assert muatan["tier"] == 2
    assert muatan["benih"] == "benih-88"
    assert muatan["modifier"] == "batas_waktu"
    assert muatan["tenggat"] == "2026-11-30T10:20:00Z"
    assert muatan["diterbitkan"] == "2026-11-30T10:00:00Z"


def test_terbit_tanpa_hint_tenggat_mengikuti_tiket_tugas():
    tugas = _tiket_tugas()
    muatan_tugas = periksa_tiket(tugas, GARAM_TES, sekarang=KINI)
    tiket = terbitkan_tiket_tantangan(tugas, GARAM_TES, "tanpa_hint", sekarang=KINI)
    muatan = periksa_tiket(tiket, GARAM_TES, sekarang=KINI)
    assert muatan["modifier"] == "tanpa_hint"
    assert muatan["tenggat"] == muatan_tugas["kedaluwarsa"]
    # Tanpa hint: dalam_batas selalu True bila tiket sah — bahkan
    # 8 jam sesudah terbit (tiket tugasnya kedaluwarsa 02.00 WIB
    # besok, jadi +8 jam masih sah).
    _m, dalam = periksa_tiket_tantangan(tiket, GARAM_TES, muatan_tugas, sekarang=KINI + timedelta(hours=8))
    assert dalam is True


def test_terbit_data_besar_tenggat_mengikuti_tiket_tugas():
    tugas = _tiket_tugas()
    muatan_tugas = periksa_tiket(tugas, GARAM_TES, sekarang=KINI)
    tiket = terbitkan_tiket_tantangan(tugas, GARAM_TES, "data_besar", sekarang=KINI)
    muatan = periksa_tiket(tiket, GARAM_TES, sekarang=KINI)
    assert muatan["modifier"] == "data_besar"
    assert muatan["tenggat"] == muatan_tugas["kedaluwarsa"]
    # Data besar: dalam_batas selalu True bila tiket sah (tidak
    # ada batas waktu — tantangannya datanya sendiri).
    _m, dalam = periksa_tiket_tantangan(tiket, GARAM_TES, muatan_tugas, sekarang=KINI + timedelta(hours=8))
    assert dalam is True


def test_terbit_perbaiki_file_rusak_tenggat_mengikuti_tiket_tugas():
    # 8.11: perbaiki_file_rusak seperti tanpa_hint/data_besar —
    # tenggat = kedaluwarsa tiket tugas, dalam_batas selalu True
    # bila tiket sah (tantangannya membersihkan file, bukan waktu).
    tugas = _tiket_tugas()
    muatan_tugas = periksa_tiket(tugas, GARAM_TES, sekarang=KINI)
    tiket = terbitkan_tiket_tantangan(tugas, GARAM_TES, "perbaiki_file_rusak", sekarang=KINI)
    muatan = periksa_tiket(tiket, GARAM_TES, sekarang=KINI)
    assert muatan["modifier"] == "perbaiki_file_rusak"
    assert muatan["tenggat"] == muatan_tugas["kedaluwarsa"]
    _m, dalam = periksa_tiket_tantangan(tiket, GARAM_TES, muatan_tugas, sekarang=KINI + timedelta(hours=8))
    assert dalam is True


def test_jenis_tidak_dikenal_ditolak():
    tugas = _tiket_tugas()
    with pytest.raises(GalatTiket):
        # 8.10: data_besar kini jenis yang sah — yang ditolak
        # adalah jenis yang tidak ada.
        terbitkan_tiket_tantangan(tugas, GARAM_TES, "tidak_ada", sekarang=KINI)
    with pytest.raises(GalatTiket):
        terbitkan_tiket_tantangan(tugas, GARAM_TES, "batas_waktu", sekarang=KINI)


def test_dalam_batas_dan_lewat_batas():
    tugas = _tiket_tugas()
    tiket = terbitkan_tiket_tantangan(tugas, GARAM_TES, "batas_waktu", 20, sekarang=KINI)
    muatan_tugas = periksa_tiket(tugas, GARAM_TES, sekarang=KINI)
    _m, dalam = periksa_tiket_tantangan(tiket, GARAM_TES, muatan_tugas, sekarang=KINI + timedelta(minutes=19))
    assert dalam is True
    _m, dalam = periksa_tiket_tantangan(tiket, GARAM_TES, muatan_tugas, sekarang=KINI + timedelta(minutes=20))
    assert dalam is True  # tepat di tenggat masih dihitung
    _m, dalam = periksa_tiket_tantangan(tiket, GARAM_TES, muatan_tugas, sekarang=KINI + timedelta(minutes=20, seconds=1))
    assert dalam is False  # lewat: bukan galat, hanya False


def test_palsu_dan_tidak_cocok_ditolak():
    tugas = _tiket_tugas()
    tiket = terbitkan_tiket_tantangan(tugas, GARAM_TES, "batas_waktu", 20, sekarang=KINI)
    muatan_tugas = periksa_tiket(tugas, GARAM_TES, sekarang=KINI)
    palsu = tiket[:-1] + ("A" if tiket[-1] != "A" else "B")
    with pytest.raises(GalatTiket):
        periksa_tiket_tantangan(palsu, GARAM_TES, muatan_tugas, sekarang=KINI)
    tugas_lain = terbitkan_tiket("absensi", GARAM_TES, tier=2, benih_publik="benih-88", sekarang=KINI)
    muatan_lain = periksa_tiket(tugas_lain, GARAM_TES, sekarang=KINI)
    with pytest.raises(GalatTiket):
        periksa_tiket_tantangan(tiket, GARAM_TES, muatan_lain, sekarang=KINI)
    # Tiket tugas biasa (tanpa modifier) bukan tiket Tantangan.
    with pytest.raises(GalatTiket):
        periksa_tiket_tantangan(tugas, GARAM_TES, muatan_tugas, sekarang=KINI)


def test_batas_tidak_sah_dan_tiket_tugas_kedaluwarsa_ditolak():
    tugas = _tiket_tugas()
    with pytest.raises(GalatTiket):
        terbitkan_tiket_tantangan(tugas, GARAM_TES, "batas_waktu", 0, sekarang=KINI)
    kemarin = datetime(2026, 11, 25, 3, 0, 0, tzinfo=timezone.utc)
    lama = terbitkan_tiket("rekap_penjualan", GARAM_TES, sekarang=kemarin)
    with pytest.raises(GalatTiket):
        terbitkan_tiket_tantangan(lama, GARAM_TES, "batas_waktu", 20, sekarang=KINI)


# --- 8.9b: urai benih harian (regresi: NameError date di 8.9) ---


def test_urai_benih_harian():
    id_pemain, tanggal = urai_benih_harian("harian-2026-11-30-uji_89c-bonus_sales")
    assert id_pemain == "uji_89c"
    assert tanggal == date(2026, 11, 30)


def test_urai_benih_harian_bukan_harian_ditolak():
    with pytest.raises(ValueError):
        urai_benih_harian("benih-88")
    with pytest.raises(ValueError):
        urai_benih_harian("harian-2026-11-30-")
    with pytest.raises(ValueError):
        urai_benih_harian("")
