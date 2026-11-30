"""Tes tiket Tantangan batas waktu (8.8): terbit dari tiket tugas,
tenggat = terbit + batas menit, dalam/lewat batas, palsu ditolak,
tidak cocok dengan tugas ditolak."""

from datetime import datetime, timedelta, timezone

import pytest

from app.tiket import (
    GalatTiket,
    periksa_tiket,
    periksa_tiket_tantangan,
    terbitkan_tiket,
    terbitkan_tiket_tantangan,
)

GARAM_TES = "garam-tes-8-8"
KINI = datetime(2026, 11, 30, 10, 0, 0, tzinfo=timezone.utc)


def _tiket_tugas(sekarang=KINI):
    return terbitkan_tiket("rekap_penjualan", GARAM_TES, tier=2, benih_publik="benih-88", sekarang=sekarang)


def test_terbit_menyalin_tugas_dan_tenggat():
    tiket = terbitkan_tiket_tantangan(_tiket_tugas(), GARAM_TES, 20, sekarang=KINI)
    muatan = periksa_tiket(tiket, GARAM_TES, sekarang=KINI)
    assert muatan["jenis"] == "rekap_penjualan"
    assert muatan["tier"] == 2
    assert muatan["benih"] == "benih-88"
    assert muatan["modifier"] == "batas_waktu"
    assert muatan["tenggat"] == "2026-11-30T10:20:00Z"
    assert muatan["diterbitkan"] == "2026-11-30T10:00:00Z"


def test_dalam_batas_dan_lewat_batas():
    tugas = _tiket_tugas()
    tiket = terbitkan_tiket_tantangan(tugas, GARAM_TES, 20, sekarang=KINI)
    muatan_tugas = periksa_tiket(tugas, GARAM_TES, sekarang=KINI)
    _m, dalam = periksa_tiket_tantangan(tiket, GARAM_TES, muatan_tugas, sekarang=KINI + timedelta(minutes=19))
    assert dalam is True
    _m, dalam = periksa_tiket_tantangan(tiket, GARAM_TES, muatan_tugas, sekarang=KINI + timedelta(minutes=20))
    assert dalam is True  # tepat di tenggat masih dihitung
    _m, dalam = periksa_tiket_tantangan(tiket, GARAM_TES, muatan_tugas, sekarang=KINI + timedelta(minutes=20, seconds=1))
    assert dalam is False  # lewat: bukan galat, hanya False


def test_palsu_dan_tidak_cocok_ditolak():
    tugas = _tiket_tugas()
    tiket = terbitkan_tiket_tantangan(tugas, GARAM_TES, 20, sekarang=KINI)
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
        terbitkan_tiket_tantangan(tugas, GARAM_TES, 0, sekarang=KINI)
    kemarin = datetime(2026, 11, 25, 3, 0, 0, tzinfo=timezone.utc)
    lama = terbitkan_tiket("rekap_penjualan", GARAM_TES, sekarang=kemarin)
    with pytest.raises(GalatTiket):
        terbitkan_tiket_tantangan(lama, GARAM_TES, 20, sekarang=KINI)
